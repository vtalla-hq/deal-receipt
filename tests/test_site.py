"""Verify every model-backed <data> figure and chart text in site/index.html against model/final/deal_receipt.xlsx."""

from __future__ import annotations

import math
import re
from decimal import ROUND_HALF_UP, Decimal
from html.parser import HTMLParser
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parent.parent
SITE_HTML = ROOT / "site" / "index.html"
WORKBOOK_PATH = ROOT / "model" / "final" / "deal_receipt.xlsx"

DISPLAY_NUM_RE = re.compile(
    r"^\s*\$?\s*([+-]?\d[\d,]*(?:\.\d+)?)\s*(%|x|million|billion|M|B)?\s*$",
    re.IGNORECASE,
)
INLINE_NUM_RE = re.compile(r"\$?\d[\d,]*(?:\.\d+)?(?:\s*(?:%|x|million|billion|M|B)\b|%)?", re.IGNORECASE)
IGNORED_YEARS = {"2021", "2022", "2023", "2024", "2025"}


class _SiteParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.tags: list[dict[str, str]] = []
        self.svg_texts: list[str] = []
        self.chart_descriptions: list[str] = []
        self.untagged_chart_numbers: list[str] = []

        self._current_data: dict[str, str] | None = None
        self._data_chunks: list[str] = []
        self._svg_depth = 0
        self._svg_text_depth = 0
        self._svg_buf: list[str] = []
        self._chart_depth = 0
        self._axis_depth = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attr_map = dict(attrs)
        classes = set((attr_map.get("class") or "").split())

        if tag == "svg":
            self._svg_depth += 1
        elif self._svg_depth > 0 and tag in ("text", "tspan", "title", "desc"):
            self._svg_text_depth += 1
            self._svg_buf = []

        if "dot-chart" in classes:
            self._chart_depth += 1
            aria = attr_map.get("aria-label")
            if aria:
                self.chart_descriptions.append(aria)
        elif self._chart_depth > 0:
            self._chart_depth += 1

        if "chart-axis" in classes or "axis-unit" in classes or self._axis_depth > 0:
            self._axis_depth += 1

        if tag == "data" and "data-cell" in attr_map:
            self._current_data = {
                "value": attr_map.get("value") or "",
                "data_cell": attr_map["data-cell"] or "",
            }
            self._data_chunks = []

    def handle_data(self, data: str) -> None:
        if self._current_data is not None:
            self._data_chunks.append(data)
        if self._svg_text_depth > 0:
            self._svg_buf.append(data)
        if self._chart_depth > 0 and self._axis_depth == 0 and self._current_data is None:
            for m in INLINE_NUM_RE.finditer(data):
                tok = m.group(0).strip()
                if tok not in IGNORED_YEARS:
                    self.untagged_chart_numbers.append(tok)

    def handle_endtag(self, tag: str) -> None:
        if tag == "data" and self._current_data is not None:
            self._current_data["text"] = " ".join("".join(self._data_chunks).split())
            self.tags.append(self._current_data)
            self._current_data = None
            self._data_chunks = []

        if self._svg_text_depth > 0 and tag in ("text", "tspan", "title", "desc"):
            self._svg_text_depth -= 1
            text = " ".join("".join(self._svg_buf).split())
            if text:
                self.svg_texts.append(text)
            self._svg_buf = []
        if tag == "svg" and self._svg_depth > 0:
            self._svg_depth -= 1

        if self._axis_depth > 0:
            self._axis_depth -= 1
        if self._chart_depth > 0:
            self._chart_depth -= 1


def _parse_site() -> _SiteParser:
    parser = _SiteParser()
    parser.feed(SITE_HTML.read_text(encoding="utf-8"))
    return parser


def _is_header_row(row_vals: tuple[object, ...]) -> bool:
    """Header rows hold column names in D+ and never numeric data values."""
    tail = [v for v in row_vals[3:10] if v is not None]
    if not tail:
        return False
    return all(isinstance(v, str) for v in tail)


def _resolve_cell(wb: openpyxl.Workbook, cell_ref: str) -> tuple[object, str]:
    parts = cell_ref.split("!")
    if len(parts) not in (2, 3):
        raise AssertionError(f"Expected Sheet!row_id or Sheet!row_id!column_header, got {cell_ref!r}")
    sheet_name, row_id = parts[0], parts[1]
    col_header = parts[2] if len(parts) == 3 else None

    if sheet_name not in wb.sheetnames:
        raise AssertionError(f"Sheet {sheet_name!r} not found in {WORKBOOK_PATH.name}")
    ws = wb[sheet_name]

    rows = list(ws.iter_rows(values_only=True))
    target_idx: int | None = None
    for idx, row_vals in enumerate(rows):
        if row_vals and row_vals[0] == row_id:
            target_idx = idx
            break
    if target_idx is None:
        raise AssertionError(f"Row id {row_id!r} not found in column A of sheet {sheet_name!r}")

    if col_header is None:
        col_idx: int | None = 3  # First column of figures (column D)
    else:
        col_idx = None
        for hdr_idx in range(target_idx - 1, -1, -1):
            hdr_row = rows[hdr_idx]
            if not _is_header_row(hdr_row):
                continue
            for c_idx, val in enumerate(hdr_row):
                if val == col_header:
                    col_idx = c_idx
                    break
            if col_idx is not None:
                break

        if col_idx is None and len(rows) >= 4:
            for c_idx, val in enumerate(rows[3]):
                if val == col_header:
                    col_idx = c_idx
                    break

        if col_idx is None:
            raise AssertionError(
                f"Column header {col_header!r} not found above row {row_id!r} on sheet {sheet_name!r}"
            )

    target_row = rows[target_idx]
    val = target_row[col_idx] if col_idx < len(target_row) else None
    unit = str(target_row[2]) if len(target_row) > 2 and target_row[2] is not None else ""
    if val is None:
        raise AssertionError(f"Cell {cell_ref!r} is empty in {WORKBOOK_PATH.name}")
    return val, unit


def _check_displayed_text(wb_val: float, unit: str, displayed: str) -> None:
    match = DISPLAY_NUM_RE.match(displayed)
    assert match is not None, f"Could not parse displayed text {displayed!r}"
    num_str, suffix = match.group(1), (match.group(2) or "").lower()
    clean_num = num_str.replace(",", "")
    decimals = len(clean_num.split(".")[1]) if "." in clean_num else 0

    scaled = wb_val
    # Costs/depreciation facts are stored negative in Results/Inputs but stated positively in prose.
    if wb_val < 0 and not clean_num.startswith("-"):
        scaled = abs(wb_val)

    unit_lower = unit.lower()
    if suffix == "%":
        assert "ratio" in unit_lower or abs(scaled) <= 2.0, f"Unexpected unit {unit!r} for {displayed!r}"
        scaled = scaled * 100.0
    elif suffix in ("b", "billion") and "million" in unit_lower:
        scaled = scaled / 1000.0

    quant = Decimal(1) if decimals == 0 else Decimal(f"1e-{decimals}")
    expected_dec = Decimal(str(scaled)).quantize(quant, rounding=ROUND_HALF_UP)
    shown_dec = Decimal(clean_num)
    assert shown_dec == expected_dec, (
        f"Displayed {displayed!r} != rounded workbook value {expected_dec} "
        f"(raw={wb_val}, unit={unit!r})"
    )


def _normalize_token(tok: str) -> str:
    return re.sub(r"\s+", " ", tok.strip().lower()).lstrip("$")


@pytest.fixture(scope="module")
def workbook() -> openpyxl.Workbook:
    assert WORKBOOK_PATH.exists(), f"Workbook missing: {WORKBOOK_PATH}"
    return openpyxl.load_workbook(WORKBOOK_PATH, data_only=True)


PARSED = _parse_site()
DATA_TAGS = PARSED.tags


def test_site_has_tagged_figures() -> None:
    assert len(DATA_TAGS) > 0, "Expected tagged <data data-cell=...> elements in site/index.html"


@pytest.mark.parametrize(
    "tag",
    DATA_TAGS,
    ids=[f"{i + 1}:{t['data_cell']}={t['text']}" for i, t in enumerate(DATA_TAGS)],
)
def test_tagged_figure_matches_workbook(workbook: openpyxl.Workbook, tag: dict[str, str]) -> None:
    wb_val, unit = _resolve_cell(workbook, tag["data_cell"])
    assert isinstance(wb_val, (int, float)), (
        f"Expected numeric cell for {tag['data_cell']!r}, got {wb_val!r}"
    )
    raw_val = float(tag["value"])
    assert math.isclose(raw_val, float(wb_val), rel_tol=1e-6, abs_tol=1e-6), (
        f"Raw value {raw_val} != workbook value {wb_val} for {tag['data_cell']}"
    )
    _check_displayed_text(float(wb_val), unit, tag["text"])


def test_chart_and_svg_numbers_match_tagged_figures() -> None:
    """Every number in an SVG, chart description, or chart label must match a <data>-tagged number."""
    assert not PARSED.untagged_chart_numbers, (
        f"Found untagged numbers inside chart labels: {PARSED.untagged_chart_numbers}"
    )

    tagged_norm = {_normalize_token(t["text"]) for t in DATA_TAGS}
    # Also allow "$24.0 billion" -> "24.0 billion" and bare numeric stems like "24.0"
    tagged_stems = set(tagged_norm)
    for tok in tagged_norm:
        m = DISPLAY_NUM_RE.match(tok)
        if m:
            num_part = m.group(1)
            suffix = (m.group(2) or "").lower()
            tagged_stems.add(f"{num_part}{suffix}")
            tagged_stems.add(num_part)

    for source_label, text in [("svg", s) for s in PARSED.svg_texts] + [
        ("chart-desc", s) for s in PARSED.chart_descriptions
    ]:
        for match in INLINE_NUM_RE.finditer(text):
            raw_tok = match.group(0).strip()
            if raw_tok in IGNORED_YEARS:
                continue
            norm = _normalize_token(raw_tok)
            assert norm in tagged_stems, (
                f"Number {raw_tok!r} in {source_label} ({text!r}) does not match any <data> tag on the page"
            )
