"""Verify deck/deal_receipt.pptx and deck/memo.docx against model/final/deal_receipt.xlsx (Linux-safe, no Office)."""

from __future__ import annotations

import sys
import zipfile
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from xml.etree import ElementTree as ET

import docx
import openpyxl
import pytest
from pptx import Presentation
from pptx.util import Pt

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
import build_deck
import figures

WORKBOOK = ROOT / "model" / "final" / "deal_receipt.xlsx"
DECK_PATH = ROOT / "deck" / "deal_receipt.pptx"
MEMO_PATH = ROOT / "deck" / "memo.docx"


def _r(val: float, places: int = 0) -> Decimal:
    q = Decimal(1) if places == 0 else Decimal(f"1e-{places}")
    return Decimal(str(float(val))).quantize(q, rounding=ROUND_HALF_UP)


def _fmt_m(val: float) -> str:
    return f"${abs(_r(val, 0)):,}M"


def _fmt_m_words(val: float) -> str:
    return f"${abs(_r(val, 0)):,} million"


def _fmt_b(val: float, places: int = 1) -> str:
    return f"${abs(_r(val / 1000.0, places)):,.{places}f}B"


def _fmt_b_words(val: float, places: int = 1) -> str:
    return f"${abs(_r(val / 1000.0, places)):,.{places}f} billion"


def _fmt_pct(val: float, places: int = 1) -> str:
    return f"{abs(_r(val * 100.0, places)):.{places}f}%"


def _fmt_cad(val: float, places: int = 2) -> str:
    return f"${abs(_r(val, places)):,.{places}f}"


def _slide_text(slide) -> str:
    parts: list[str] = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            parts.append(sh.text_frame.text)
        if sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    parts.append(cell.text)
        if sh.has_chart:
            # Include custom XML data labels and chart text
            for el in sh.chart._element.iter():
                if el.tag.endswith("}t") and el.text:
                    parts.append(el.text)
    return "\n".join(parts)


def _slide_chart_values(slide) -> list[float]:
    vals: list[float] = []
    for sh in slide.shapes:
        if not sh.has_chart:
            continue
        for el in sh.chart._element.iter():
            if el.tag.endswith("}v") and el.text:
                try:
                    vals.append(float(el.text))
                except ValueError:
                    pass
    return vals


def _deck_chart_values(prs: Presentation) -> list[float]:
    return [v for s in prs.slides for v in _slide_chart_values(s)]


def _has_chart_val(vals: list[float], target: float, tol: float = 0.015) -> bool:
    return any(abs(v - target) <= tol for v in vals)


def _deck_text(prs: Presentation) -> str:
    return "\n\n".join(_slide_text(s) for s in prs.slides)


def _memo_text(doc: docx.Document) -> str:
    parts = [p.text for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return "\n".join(parts)


def _check_deck_figures(deck_text: str, chart_vals: list[float], workbook_path: Path) -> None:
    d, scenarios, sens = build_deck.load_all(workbook_path)
    expected_text = [
        _fmt_b(d["Receipt", "price_paid", "Total"], 1),
        _fmt_m(d["Receipt", "price_paid", "Total"]),
        _fmt_m(d["Receipt", "net_cash_paid", "Total"]),
        _fmt_m(d["Receipt", "share_consideration", "Total"]),
        _fmt_m(d["Receipt", "shaw_borrowings", "Total"]),
        _fmt_m(d["Receipt", "shaw_leases", "Total"]),
        _fmt_m(d["Receipt", "shaw_costs", "Total"]),
        _fmt_m(d["Receipt", "synergies", "got"]),
        _fmt_m(d["Receipt", "cost_test", "BCE"]),
        _fmt_m(d["Receipt", "cost_test", "TELUS"]),
        _fmt_m(d["Receipt", "cost_test", "Average"]),
        _fmt_m(d["Receipt", "cost_test", "No peers"]),
        _fmt_m(d["Receipt", "margin_test", "BCE"]),
        _fmt_m(d["Receipt", "margin_test", "TELUS"]),
        _fmt_m(d["Receipt", "margin_test", "Average"]),
        _fmt_pct(d["Receipt", "deal_return", "BCE"]),
        _fmt_pct(d["Receipt", "deal_return", "TELUS"]),
        _fmt_pct(d["Receipt", "deal_return", "Average"]),
        _fmt_pct(d["Receipt", "deal_return_outage", "BCE"]),
        _fmt_pct(d["Receipt", "deal_return_outage", "TELUS"]),
        _fmt_pct(d["Receipt", "deal_return_outage", "Average"]),
        _fmt_pct(d["Receipt", "deal_return_full_depreciation", "BCE"]),
        _fmt_pct(d["Receipt", "deal_return_full_depreciation", "TELUS"]),
        _fmt_pct(d["Receipt", "deal_return_full_depreciation", "Average"]),
        _fmt_pct(d["Receipt", "cost_of_capital_low", "BCE"], 0),
        _fmt_pct(d["Receipt", "cost_of_capital_high", "BCE"], 0),
        _fmt_cad(d["Forecast", "actual_eps", "FY2022"]),
        _fmt_cad(d["Forecast", "actual_eps", "FY2024"]),
        _fmt_cad(d["Forecast", "actual_eps_adjusted", "FY2022"]),
        _fmt_cad(d["Forecast", "actual_eps_adjusted", "FY2024"]),
        _fmt_cad(d["Receipt", "eps_adjusted_with_depreciation", "figure_2024"]),
        _fmt_cad(d["Forecast", "actual_cash_flow_per_share", "FY2022"]),
        _fmt_cad(d["Forecast", "actual_cash_flow_per_share", "FY2024"]),
        f"{_r(d['Receipt', 'leverage', 'got'], 1):.1f}x",
        f"{_r(d['Results', 'Rogers.debt_leverage_ratio.2023-06-30.RCI_Q223', 'Value'], 1):.1f}x",
        _fmt_pct(d["Forecast", "payout_free_cash_flow", "actual"]),
        _fmt_pct(d["Forecast", "payout_net_income", "actual"]),
        _fmt_m(abs(d["Results", "Rogers.shaw_fair_value_depreciation.FY2024.RCI_AR24", "Value"])),
        _fmt_m(d["Returns", "synergies_needed", "2019A"]),
        _fmt_m(d["Returns", "synergies_needed_multiple", "2019A"]),
        _fmt_b(d["Returns", "net_value", "2019A"], 1),
        _fmt_b(d["Returns", "net_value_multiple", "2019A"], 1),
        _fmt_b(abs(scenarios[2]["net_value"]), 1),
        _fmt_b(abs(scenarios[2]["net_value_multiple"]), 1),
        _fmt_pct(d["Forecast", "margin", "without_wireless"]),
        _fmt_pct(d["Forecast", "margin", "actual"]),
        _fmt_cad(d["Forecast", "eps", "forecast"]),
        _fmt_cad(d["Deal", "offer_price", "Value"]),
        _fmt_cad(d["DCF", "value_per_share", "2019A"]),
        _fmt_cad(sens["shaw_grid"][0][0]),
        _fmt_cad(sens["shaw_grid"][4][4]),
    ]
    missing = [tok for tok in expected_text if tok not in deck_text]
    assert not missing, f"Deck missing workbook figures: {missing}"

    # Verify live numeric series inside native charts match workbook
    expected_chart_nums = [
        ("price_paid ($B)", d["Receipt", "price_paid", "Total"] / 1000.0),
        ("revenue forecast ex-wireless ($B)", d["Forecast", "revenue", "without_wireless"] / 1000.0),
        ("revenue actual ($B)", d["Forecast", "revenue", "actual"] / 1000.0),
        ("ebitda forecast ex-wireless ($B)", d["Forecast", "ebitda", "without_wireless"] / 1000.0),
        ("ebitda actual ($B)", d["Forecast", "ebitda", "actual"] / 1000.0),
        ("finance_costs forecast ($B)", d["Forecast", "finance_costs", "forecast"] / 1000.0),
        ("finance_costs actual ($B)", d["Forecast", "finance_costs", "actual"] / 1000.0),
        ("net_income forecast ($B)", d["Forecast", "net_income", "forecast"] / 1000.0),
        ("net_income actual ($B)", d["Forecast", "net_income", "actual"] / 1000.0),
        ("deal_return Average", d["Receipt", "deal_return", "Average"]),
        ("deal_return_full_depreciation Average", d["Receipt", "deal_return_full_depreciation", "Average"]),
    ]
    missing_charts = [lbl for lbl, val in expected_chart_nums if not _has_chart_val(chart_vals, float(val))]
    assert not missing_charts, f"Deck charts missing workbook values: {missing_charts}"


def _check_memo_figures(memo_text: str, workbook_path: Path) -> None:
    d = figures.load(workbook_path)
    expected = [
        _fmt_b_words(d["Receipt", "price_paid", "Total"], 1),
        _fmt_b_words(d["Receipt", "synergies", "got"], 0),
        _fmt_m_words(d["Receipt", "cost_test", "BCE"]),
        _fmt_m_words(d["Receipt", "cost_test", "TELUS"]),
        _fmt_m_words(d["Receipt", "cost_test", "Average"]),
        _fmt_m_words(d["Receipt", "cost_test", "No peers"]),
        _fmt_m_words(d["Receipt", "margin_test", "BCE"]),
        _fmt_m_words(d["Receipt", "margin_test", "TELUS"]),
        _fmt_m_words(d["Receipt", "margin_test", "Average"]),
        _fmt_pct(d["Receipt", "deal_return", "BCE"]),
        _fmt_pct(d["Receipt", "deal_return", "TELUS"]),
        _fmt_pct(d["Receipt", "deal_return", "Average"]),
        _fmt_pct(d["Receipt", "deal_return_outage", "BCE"]),
        _fmt_pct(d["Receipt", "deal_return_outage", "TELUS"]),
        _fmt_pct(d["Receipt", "deal_return_outage", "Average"]),
        _fmt_pct(d["Receipt", "deal_return_full_depreciation", "BCE"]),
        _fmt_pct(d["Receipt", "deal_return_full_depreciation", "TELUS"]),
        _fmt_pct(d["Receipt", "deal_return_full_depreciation", "Average"]),
        _fmt_pct(d["Receipt", "cost_of_capital_low", "BCE"], 0),
        _fmt_pct(d["Receipt", "cost_of_capital_high", "BCE"], 0),
        _fmt_cad(d["Forecast", "actual_eps", "FY2022"]),
        _fmt_cad(d["Forecast", "actual_eps", "FY2024"]),
        _fmt_cad(d["Forecast", "actual_eps_adjusted", "FY2022"]),
        _fmt_cad(d["Forecast", "actual_eps_adjusted", "FY2024"]),
        _fmt_cad(d["Receipt", "eps_adjusted_with_depreciation", "figure_2024"]),
        _fmt_cad(d["Forecast", "actual_cash_flow_per_share", "FY2022"]),
        _fmt_cad(d["Forecast", "actual_cash_flow_per_share", "FY2024"]),
        f"{_r(d['Receipt', 'leverage', 'got'], 1):.1f}x",
        f"{_r(d['Results', 'Rogers.debt_leverage_ratio.2023-06-30.RCI_Q223', 'Value'], 1):.1f}x",
        _fmt_pct(d["Forecast", "payout_free_cash_flow", "actual"]),
        _fmt_pct(d["Forecast", "payout_net_income", "actual"]),
        _fmt_m_words(abs(d["Results", "Rogers.shaw_fair_value_depreciation.FY2024.RCI_AR24", "Value"])),
        _fmt_b_words(d["Forecast", "revenue", "without_wireless"], 1),
        _fmt_b_words(d["Forecast", "revenue", "actual"], 1),
        _fmt_b_words(d["Forecast", "finance_costs", "forecast"], 2),
        _fmt_b_words(d["Forecast", "finance_costs", "actual"], 2),
        _fmt_b_words(d["Forecast", "net_income", "forecast"], 2),
        _fmt_b_words(d["Forecast", "net_income", "actual"], 2),
    ]
    missing = [tok for tok in expected if tok not in memo_text]
    assert not missing, f"Memo missing workbook figures: {missing}"


def test_deck_structure_notes_sources_and_fonts() -> None:
    prs = Presentation(str(DECK_PATH))
    assert len(prs.slides) == 10, f"Expected 10 slides, found {len(prs.slides)}"

    for idx, slide in enumerate(prs.slides, start=1):
        # Title: bold text >= 22pt near top of slide, no trailing period
        titles = []
        sources = []
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            txt = sh.text_frame.text.strip()
            if not txt:
                continue
            if txt.startswith("Source:"):
                sources.append(txt)
                continue
            for p in sh.text_frame.paragraphs:
                for run in p.runs:
                    if run.font.size is not None:
                        if run.font.size >= Pt(22) and run.font.bold and sh.top < Pt(140):
                            titles.append(txt)
                        # Non-source slide body runs must be >= 12pt (slide number is 10pt at bottom-right)
                        if not txt.endswith("/ 10"):
                            assert run.font.size >= Pt(12), f"Slide {idx} has text under 12pt: {txt!r}"

        assert titles, f"Slide {idx} missing title"
        assert not titles[0].endswith("."), f"Slide {idx} title ends with period: {titles[0]!r}"
        assert sources, f"Slide {idx} missing source line"
        assert slide.has_notes_slide, f"Slide {idx} missing speaker notes"
        notes = slide.notes_slide.notes_text_frame.text.strip()
        assert len(notes) >= 200, f"Slide {idx} speaker notes too short ({len(notes)} chars)"
        assert "!" in notes, f"Slide {idx} speaker notes missing workbook Sheet!row references"


def test_deck_has_native_charts() -> None:
    prs = Presentation(str(DECK_PATH))
    chart_slides = [i + 1 for i, s in enumerate(prs.slides) if any(sh.has_chart for sh in s.shapes)]
    assert chart_slides == [4, 5, 6, 7, 8], f"Unexpected native chart slides: {chart_slides}"


def test_deck_and_memo_figures_match_workbook() -> None:
    prs = Presentation(str(DECK_PATH))
    doc = docx.Document(str(MEMO_PATH))
    _check_deck_figures(_deck_text(prs), _deck_chart_values(prs), WORKBOOK)
    _check_memo_figures(_memo_text(doc), WORKBOOK)


def test_required_wording_and_memo_constraints() -> None:
    deck_txt = _deck_text(Presentation(str(DECK_PATH)))
    doc = docx.Document(str(MEMO_PATH))
    memo_txt = _memo_text(doc)

    for label, txt in (("deck", deck_txt), ("memo", memo_txt)):
        assert "Not investment advice. Not connected to Rogers or Shaw." in txt, f"{label} missing disclaimer"
        assert "Claude Code agents did most of the work." in txt, f"{label} missing Claude Code attribution"
        assert "Rogers reported" in txt, f"{label} must use 'Rogers reported' for savings"
        assert "Canadian dollars" in txt, f"{label} must state amounts are in Canadian dollars"
        assert "met, on Rogers' own measure only" in txt, f"{label} missing exact adjusted EPS verdict"
        low = txt.lower()
        for banned in ("audit", "pre-registered", "governance", "hurdle"):
            assert banned not in low, f"{label} contains disallowed word {banned!r}"

    # Also ensure speaker notes avoid disallowed words
    prs = Presentation(str(DECK_PATH))
    all_notes = "\n".join(s.notes_slide.notes_text_frame.text for s in prs.slides).lower()
    for banned in ("audit", "pre-registered", "governance", "hurdle"):
        assert banned not in all_notes, f"Speaker notes contain disallowed word {banned!r}"

    # Memo-specific requirements
    assert len(doc.tables) == 1, f"Memo must have 1 table, found {len(doc.tables)}"
    assert len(doc.inline_shapes) <= 1, f"Memo must have at most 1 chart/picture, found {len(doc.inline_shapes)}"
    assert "https://github.com/vtalla-hq/deal-receipt" in memo_txt
    memo_lower = memo_txt.lower()
    for term in ("synergies", "adjusted profit", "cost of capital", "depreciation"):
        assert term in memo_lower, f"Memo missing required term {term!r}"


def test_no_names_in_file_properties() -> None:
    for path in (DECK_PATH, MEMO_PATH):
        with zipfile.ZipFile(path) as zf:
            core_xml = ET.fromstring(zf.read("docProps/core.xml"))
            for tag in ("creator", "lastModifiedBy"):
                els = [e for e in core_xml.iter() if e.tag.endswith(f"}}{tag}")]
                for el in els:
                    assert not (el.text or "").strip(), f"{path.name} has non-empty {tag}: {el.text!r}"


def test_changed_figure_makes_check_fail(tmp_path: Path) -> None:
    """Mutating a workbook figure causes the deck & memo workbook-match checks to fail."""
    mutated = tmp_path / "mutated_deal_receipt.xlsx"
    # Load cached values (data_only=True) so saving without Excel keeps every other figure intact
    wb = openpyxl.load_workbook(WORKBOOK, data_only=True)
    ws = wb["Receipt"]
    changed = False
    for row in ws.iter_rows():
        if row[0].value == "price_paid":
            row[3].value = 29999  # change $24.2B -> $30.0B
            changed = True
            break
    assert changed
    wb.save(mutated)

    prs = Presentation(str(DECK_PATH))
    deck_txt = _deck_text(prs)
    chart_vals = _deck_chart_values(prs)
    memo_txt = _memo_text(docx.Document(str(MEMO_PATH)))

    with pytest.raises(AssertionError, match=r"\$30\.0B"):
        _check_deck_figures(deck_txt, chart_vals, mutated)
    with pytest.raises(AssertionError, match=r"\$30\.0 billion"):
        _check_memo_figures(memo_txt, mutated)
