"""Build deck/deal_receipt.pptx from model/final/deal_receipt.xlsx via scripts/figures.py."""

from __future__ import annotations

import re
import sys
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import openpyxl
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import (
    XL_CHART_TYPE,
    XL_LABEL_POSITION,
    XL_LEGEND_POSITION,
    XL_MARKER_STYLE,
    XL_TICK_LABEL_POSITION,
)
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
import figures

WORKBOOK = ROOT / "model" / "final" / "deal_receipt.xlsx"
OUTPUT = ROOT / "deck" / "deal_receipt.pptx"

FONT = "Segoe UI"

# Palette matched to site/index.html (cool grey counter, white paper, dark ink; no Rogers/Shaw colours)
BG_COUNTER = RGBColor(0xE4, 0xE8, 0xED)
BG_PAPER = RGBColor(0xFA, 0xFB, 0xFC)
BG_PAPER_ALT = RGBColor(0xF2, 0xF5, 0xF8)
INK = RGBColor(0x17, 0x1C, 0x22)
INK_MUTED = RGBColor(0x47, 0x52, 0x61)
RULE = RGBColor(0xC6, 0xCF, 0xD9)
RULE_STRONG = RGBColor(0x8F, 0x9C, 0xAE)

SLATE_DARK = RGBColor(0x1F, 0x36, 0x54)
STEEL_BLUE = RGBColor(0x1D, 0x4B, 0x7A)
OCHRE = RGBColor(0x69, 0x42, 0x05)
RANGE_GREY = RGBColor(0x6A, 0x7B, 0x92)

MET_INK = RGBColor(0x13, 0x54, 0x2F)
MET_BG = RGBColor(0xE5, 0xF3, 0xEB)
MISS_INK = RGBColor(0x7D, 0x1B, 0x44)
MISS_BG = RGBColor(0xF8, 0xE9, 0xF0)
PART_INK = RGBColor(0x69, 0x42, 0x05)
PART_BG = RGBColor(0xFA, 0xF0, 0xD7)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def r_dec(val: float, places: int = 0) -> Decimal:
    q = Decimal(1) if places == 0 else Decimal(f"1e-{places}")
    return Decimal(str(float(val))).quantize(q, rounding=ROUND_HALF_UP)


def fmt_m(val: float, sign: bool = False) -> str:
    d = r_dec(val, 0)
    prefix = "+" if sign and d > 0 else ("-" if d < 0 else "")
    return f"{prefix}${abs(d):,}M"


def fmt_b(val: float, places: int = 1, sign: bool = False) -> str:
    d = r_dec(val / 1000.0, places)
    prefix = "+" if sign and d > 0 else ("-" if d < 0 else "")
    return f"{prefix}${abs(d):,.{places}f}B"


def fmt_pct(val: float, places: int = 1, sign: bool = False) -> str:
    d = r_dec(val * 100.0, places)
    prefix = "+" if sign and d > 0 else ("-" if d < 0 else "")
    return f"{prefix}{abs(d):.{places}f}%"


def fmt_cad(val: float, places: int = 2) -> str:
    d = r_dec(val, places)
    prefix = "-" if d < 0 else ""
    return f"{prefix}${abs(d):,.{places}f}"


def fmt_x(val: float, places: int = 1) -> str:
    return f"{r_dec(val, places):.{places}f}x"


def load_extra_tables(path: Path) -> tuple[dict[int, dict[str, object]], dict[str, object]]:
    """Read Scenarios table and Sensitivity grids directly with openpyxl (figures.py skips numeric/grid headers)."""
    wb = openpyxl.load_workbook(path, data_only=True)

    ws_sc = wb["Scenarios"]
    sc_rows = list(ws_sc.iter_rows(values_only=True))
    sc_hdr_idx = next(i for i, r in enumerate(sc_rows) if r and r[0] == "number")
    sc_cols = [str(c) for c in sc_rows[sc_hdr_idx] if c is not None]
    scenarios: dict[int, dict[str, object]] = {}
    for row in sc_rows[sc_hdr_idx + 1 :]:
        if isinstance(row[0], int):
            scenarios[row[0]] = {col: row[i] for i, col in enumerate(sc_cols)}

    ws_sn = wb["Sensitivity"]
    sn_rows = list(ws_sn.iter_rows(values_only=True))

    def _row_by_id(rid: str) -> tuple[object, ...]:
        for row in sn_rows:
            if row and row[0] == rid:
                return row
        raise KeyError(f"Sensitivity row {rid!r} not found")

    growth_hdr_idx = next(i for i, r in enumerate(sn_rows) if r and r[1] == "Across: growth after 2027")
    growth_levels = [float(v) for v in sn_rows[growth_hdr_idx][3:8]]
    wacc_levels: list[float] = []
    shaw_grid: list[list[float]] = []
    for k in range(1, 6):
        row = _row_by_id(f"shaw_value_{k}")
        wacc_levels.append(float(row[1]))
        shaw_grid.append([float(v) for v in row[3:8]])

    range_low = _row_by_id("range_low")
    range_base = _row_by_id("range_base")
    range_high = _row_by_id("range_high")
    rate_base = _row_by_id("rate_base")
    rate_rogers = _row_by_id("rate_rogers")

    sensitivity = {
        "growth_levels": growth_levels,
        "wacc_levels": wacc_levels,
        "shaw_grid": shaw_grid,
        "range_low": {
            "wacc": float(range_low[1]),
            "net_growth": float(range_low[3]),
            "net_mult": float(range_low[4]),
            "syn_growth": float(range_low[5]),
            "syn_mult": float(range_low[6]),
        },
        "range_base": {
            "wacc": float(range_base[1]),
            "net_growth": float(range_base[3]),
            "net_mult": float(range_base[4]),
            "syn_growth": float(range_base[5]),
            "syn_mult": float(range_base[6]),
        },
        "range_high": {
            "wacc": float(range_high[1]),
            "net_growth": float(range_high[3]),
            "net_mult": float(range_high[4]),
            "syn_growth": float(range_high[5]),
            "syn_mult": float(range_high[6]),
        },
        "rate_base": {
            "rate": float(rate_base[1]),
            "with_syn": float(rate_base[3]),
            "no_syn": float(rate_base[4]),
            "payout": float(rate_base[5]),
        },
        "rate_rogers": {
            "rate": float(rate_rogers[1]),
            "with_syn": float(rate_rogers[3]),
            "no_syn": float(rate_rogers[4]),
            "payout": float(rate_rogers[5]),
        },
    }
    return scenarios, sensitivity


def load_all(path: Path = WORKBOOK) -> tuple[dict, dict[int, dict[str, object]], dict[str, object]]:
    return figures.load(path), *load_extra_tables(path)


def promised_investment(path: Path = WORKBOOK) -> tuple[float, float]:
    """The investment Rogers promised and its cost at closing, both worked out in the Cover sheet's note."""
    note = openpyxl.load_workbook(path, data_only=True)["Cover"]["B49"].value
    promised, cost = re.search(r"The ([\d,]+) the release promises to invest .* cost ([\d,]+) in money", note).groups()
    return float(promised.replace(",", "")), float(cost.replace(",", ""))


def set_bg(slide, color: RGBColor) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_panel(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill: RGBColor = BG_PAPER,
    border: RGBColor | None = RULE,
    border_pt: float = 0.75,
    rounded: bool = False,
):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(kind, Inches(left), Inches(top), Inches(width), Inches(height))
    if rounded:
        shape.adjustments[0] = 0.03
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if border is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = border
        shape.line.width = Pt(border_pt)
    shape.shadow.inherit = False
    return shape


def add_box(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str = "",
    size: float = 13,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = INK,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    margin: tuple[float, float, float, float] = (0, 0, 0, 0),
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left, tf.margin_right, tf.margin_top, tf.margin_bottom = (Inches(m) for m in margin)
    if text:
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.name = FONT
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
    return tb


def add_paragraphs(
    tf,
    items: list[tuple[str, str, float, RGBColor]],
    space_after: float = 8,
    bullet: bool = False,
) -> None:
    """Append paragraphs of (bold_lead, body, pt_size, color) into an empty text_frame."""
    for idx, (lead, body, size, color) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.18
        if bullet:
            pPr = p._p.get_or_add_pPr()
            pPr.set("marL", str(int(Inches(0.22))))
            pPr.set("indent", str(-int(Inches(0.16))))
            buChar = etree.SubElement(pPr, qn("a:buChar"))
            buChar.set("char", "•")
        if lead:
            r1 = p.add_run()
            r1.text = lead
            r1.font.name = FONT
            r1.font.size = Pt(size)
            r1.font.bold = True
            r1.font.color.rgb = color
        if body:
            r2 = p.add_run()
            r2.text = body
            r2.font.name = FONT
            r2.font.size = Pt(size)
            r2.font.bold = False
            r2.font.color.rgb = color


def add_title(slide, title: str, size: float = 24) -> None:
    """Consistent top title block across content slides; no all-caps label and no underline."""
    add_box(slide, 0.55, 0.36, 12.23, 0.96, title, size=size, bold=True, color=INK)


def add_footer(slide, source: str, slide_num: int, total: int = 10) -> None:
    add_box(slide, 0.55, 7.04, 11.2, 0.34, source, size=10, color=INK_MUTED, anchor=MSO_ANCHOR.BOTTOM)
    add_box(
        slide,
        11.85,
        7.04,
        0.93,
        0.34,
        f"{slide_num} / {total}",
        size=10,
        bold=True,
        color=INK_MUTED,
        align=PP_ALIGN.RIGHT,
        anchor=MSO_ANCHOR.BOTTOM,
    )


def add_notes(slide, spoken: str, refs: str) -> None:
    ns = slide.notes_slide
    tf = ns.notes_text_frame
    tf.clear()
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = f"{spoken}\n\nFigures and workbook rows: {refs}"
    r.font.name = FONT
    r.font.size = Pt(10)


def style_cell(
    cell,
    text: str,
    size: float = 12,
    bold: bool = False,
    color: RGBColor = INK,
    bg: RGBColor | None = None,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    pad: tuple[float, float, float, float] = (0.08, 0.08, 0.05, 0.05),
) -> None:
    if bg is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left, cell.margin_right, cell.margin_top, cell.margin_bottom = (Inches(p) for p in pad)
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = 1.12
    run = p.add_run()
    run.text = text
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def set_cell_borders(cell, bottom: str | None = "C6CFD9", top: str | None = None, width_pt: float = 0.75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    w = str(int(width_pt * 12700))
    for side, col in (("lnL", None), ("lnR", None), ("lnT", top), ("lnB", bottom)):
        existing = tcPr.find(qn(f"a:{side}"))
        if existing is not None:
            tcPr.remove(existing)
        ln = etree.SubElement(tcPr, qn(f"a:{side}"))
        if col is None:
            etree.SubElement(ln, qn("a:noFill"))
        else:
            ln.set("w", w)
            sf = etree.SubElement(ln, qn("a:solidFill"))
            clr = etree.SubElement(sf, qn("a:srgbClr"))
            clr.set("val", col)


def style_chart_common(chart, show_legend: bool = True, legend_pos=XL_LEGEND_POSITION.TOP) -> None:
    chart.font.name = FONT
    chart.font.size = Pt(12)
    chart.font.color.rgb = INK
    chart.has_legend = show_legend
    if show_legend:
        chart.legend.position = legend_pos
        chart.legend.include_in_layout = False
        chart.legend.font.name = FONT
        chart.legend.font.size = Pt(12)
        chart.legend.font.color.rgb = INK


def quiet_axis(axis, font_size: float = 12, grid: bool = False, visible: bool = True) -> None:
    axis.visible = visible
    axis.tick_labels.font.name = FONT
    axis.tick_labels.font.size = Pt(font_size)
    axis.tick_labels.font.color.rgb = INK_MUTED
    axis.has_major_gridlines = grid
    if grid:
        axis.major_gridlines.format.line.color.rgb = RULE
        axis.major_gridlines.format.line.width = Pt(0.5)
    axis.format.line.color.rgb = RULE_STRONG
    axis.format.line.width = Pt(0.75)


def set_dpt_invert_false(series, point_idx: int) -> None:
    """Set <c:invertIfNegative val='0'/> inside the target <c:dPt> so PowerPoint fills negative bars."""
    for dpt in series._element.findall(qn("c:dPt")):
        idx_el = dpt.find(qn("c:idx"))
        if idx_el is not None and idx_el.get("val") == str(point_idx):
            inv = dpt.find(qn("c:invertIfNegative"))
            if inv is None:
                inv = etree.Element(qn("c:invertIfNegative"))
                dpt.insert(1, inv)
            inv.set("val", "0")


def set_xy_custom_labels(
    series,
    labels: list[tuple[int, str, str, RGBColor, bool]],
    size_pt: float = 12,
) -> None:
    """Attach explicit per-point text labels on an XY scatter series (OOXML c:dLbls with c:tx/c:rich)."""
    ser = series._element
    existing = ser.find(qn("c:dLbls"))
    if existing is not None:
        ser.remove(existing)
    dLbls = etree.SubElement(ser, qn("c:dLbls"))
    for idx, text, pos, rgb, bold in labels:
        dLbl = etree.SubElement(dLbls, qn("c:dLbl"))
        etree.SubElement(dLbl, qn("c:idx")).set("val", str(idx))
        tx = etree.SubElement(dLbl, qn("c:tx"))
        rich = etree.SubElement(tx, qn("c:rich"))
        etree.SubElement(rich, qn("a:bodyPr"))
        etree.SubElement(rich, qn("a:lstStyle"))
        p = etree.SubElement(rich, qn("a:p"))
        r = etree.SubElement(p, qn("a:r"))
        rPr = etree.SubElement(r, qn("a:rPr"))
        rPr.set("lang", "en-CA")
        rPr.set("sz", str(int(size_pt * 100)))
        rPr.set("b", "1" if bold else "0")
        sf = etree.SubElement(rPr, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr")).set("val", str(rgb))
        etree.SubElement(rPr, qn("a:latin")).set("typeface", FONT)
        t = etree.SubElement(r, qn("a:t"))
        t.text = text
        # A panel-coloured background keeps the dashed guide lines from running through the text
        fill = etree.SubElement(etree.SubElement(dLbl, qn("c:spPr")), qn("a:solidFill"))
        etree.SubElement(fill, qn("a:srgbClr")).set("val", str(BG_PAPER))
        etree.SubElement(dLbl, qn("c:dLblPos")).set("val", pos)
        etree.SubElement(dLbl, qn("c:showLegendKey")).set("val", "0")
        etree.SubElement(dLbl, qn("c:showVal")).set("val", "0")
        etree.SubElement(dLbl, qn("c:showCatName")).set("val", "0")
        etree.SubElement(dLbl, qn("c:showSerName")).set("val", "0")
        etree.SubElement(dLbl, qn("c:showPercent")).set("val", "0")
    etree.SubElement(dLbls, qn("c:showLegendKey")).set("val", "0")
    etree.SubElement(dLbls, qn("c:showVal")).set("val", "0")
    etree.SubElement(dLbls, qn("c:showCatName")).set("val", "0")
    etree.SubElement(dLbls, qn("c:showSerName")).set("val", "0")
    etree.SubElement(dLbls, qn("c:showPercent")).set("val", "0")


def clear_properties(prs: Presentation) -> None:
    cp = prs.core_properties
    cp.author = ""
    cp.last_modified_by = ""
    cp.title = "Rogers-Shaw Deal Receipt"
    cp.subject = "Post-merger review of Rogers Communications buying Shaw Communications"
    cp.comments = "Not investment advice. Not connected to Rogers or Shaw."
    cp.keywords = ""
    cp.category = ""


def build_deck(workbook_path: Path = WORKBOOK, output_path: Path = OUTPUT) -> Presentation:
    d, scenarios, sens = load_all(workbook_path)

    def f(sheet: str, row: str, col: str):
        return d[sheet, row, col]

    # Pull key figures once and assert every directional claim encoded in titles/verdicts
    syn_promised = float(f("Receipt", "synergies", "promised"))
    syn_got = float(f("Receipt", "synergies", "got"))
    syn_verdict = str(f("Receipt", "synergies", "verdict"))
    saving_verdict = str(f("Receipt", "saving_verdict", "Average"))

    cost_bce = float(f("Receipt", "cost_test", "BCE"))
    cost_telus = float(f("Receipt", "cost_test", "TELUS"))
    cost_avg = float(f("Receipt", "cost_test", "Average"))
    cost_nopeer = float(f("Receipt", "cost_test", "No peers"))
    margin_bce = float(f("Receipt", "margin_test", "BCE"))
    margin_telus = float(f("Receipt", "margin_test", "TELUS"))
    margin_avg = float(f("Receipt", "margin_test", "Average"))
    margin_outage_avg = float(f("Receipt", "margin_test_outage", "Average"))
    cable_cost_avg = float(f("Receipt", "cable_cost_test", "Average"))
    cable_cost_bce = float(f("Receipt", "cable_cost_test", "BCE"))

    sav_min = min(cost_bce, cost_telus, margin_bce, margin_telus)
    sav_max = max(cost_bce, cost_telus, margin_bce, margin_telus)

    ret_bce = float(f("Receipt", "deal_return", "BCE"))
    ret_telus = float(f("Receipt", "deal_return", "TELUS"))
    ret_avg = float(f("Receipt", "deal_return", "Average"))
    ret_out_bce = float(f("Receipt", "deal_return_outage", "BCE"))
    ret_out_telus = float(f("Receipt", "deal_return_outage", "TELUS"))
    ret_out_avg = float(f("Receipt", "deal_return_outage", "Average"))
    ret_full_bce = float(f("Receipt", "deal_return_full_depreciation", "BCE"))
    ret_full_telus = float(f("Receipt", "deal_return_full_depreciation", "TELUS"))
    ret_full_avg = float(f("Receipt", "deal_return_full_depreciation", "Average"))
    coc_low = float(f("Receipt", "cost_of_capital_low", "BCE"))
    coc_high = float(f("Receipt", "cost_of_capital_high", "BCE"))
    borrow_2024 = float(f("Receipt", "borrowing_rate_2024", "BCE"))
    model_ret_2024 = float(f("Receipt", "model_return_on_deal", "BCE"))

    net_cash = float(f("Receipt", "net_cash_paid", "Total"))
    share_consid = float(f("Receipt", "share_consideration", "Total"))
    shaw_borrow = float(f("Receipt", "shaw_borrowings", "Total"))
    shaw_leases = float(f("Receipt", "shaw_leases", "Total"))
    shaw_costs = float(f("Receipt", "shaw_costs", "Total"))
    price_paid = float(f("Receipt", "price_paid", "Total"))
    freedom_proceeds = float(f("Results", "Shaw.freedom_proceeds.2023-04-03.RCI_AR23", "Value"))
    total_consid = float(f("Results", "Shaw.consideration.2023-04-03.RCI_AR23", "Value"))
    goodwill_fc = float(f("Forecast", "goodwill", "forecast"))
    goodwill_act = float(f("Forecast", "goodwill", "actual"))

    consent_fees = abs(float(f("Results", "Rogers.consent_fees.FY2023.RCI_AR23", "Value")))
    ret_fees_bce = float(f("Receipt", "deal_return_consent_fees", "BCE"))
    ret_fees_telus = float(f("Receipt", "deal_return_consent_fees", "TELUS"))
    margin_outage = [float(f("Receipt", "margin_test_outage", peer)) for peer in ("BCE", "TELUS")]
    cable_cost_telus = float(f("Receipt", "cable_cost_test", "TELUS"))
    eps_rep_23 = float(f("Forecast", "actual_eps", "FY2023"))
    eps_alone = float(f("Receipt", "eps_adjusted", "rogers_alone"))
    costs_2021 = abs(float(f("Results", "Rogers.shaw_costs.FY2021.RCI_AR22", "Value")))
    lev_fc_24 = float(f("Forecast", "leverage", "forecast"))
    lev_act_24 = float(f("Forecast", "leverage", "actual"))
    ret_fees_avg = float(f("Receipt", "deal_return_consent_fees", "Average"))
    restructuring = abs(float(f("Results", "Rogers.restructuring.FY2024.RCI_AR24", "Value")))
    cash_payout = float(f("Results", "Rogers.dividends_paid.FY2024.RCI_AR24", "Value")) / -float(f("Results", "Rogers.free_cash_flow.FY2024.RCI_AR24", "Value"))
    roic = {year: float(f("Forecast", "actual_return_on_capital", f"FY{year}")) for year in (2022, 2023, 2024, 2025)}
    cost_diff = float(f("Forecast", "operating_costs", "difference_share"))
    capex_diff = float(f("Forecast", "capex", "difference_share"))
    invest, invest_cost = promised_investment(workbook_path)

    fair_val_dep = abs(float(f("Results", "Rogers.shaw_fair_value_depreciation.FY2024.RCI_AR24", "Value")))
    shaw_dep_old = float(f("Receipt", "shaw_depreciation", "Average"))

    # Promises & Forecast
    eps_rep_22 = float(f("Forecast", "actual_eps", "FY2022"))
    eps_rep_24 = float(f("Forecast", "actual_eps", "FY2024"))
    eps_adj_22 = float(f("Forecast", "actual_eps_adjusted", "FY2022"))
    eps_adj_24 = float(f("Forecast", "actual_eps_adjusted", "FY2024"))
    eps_adj_dep_24 = float(f("Receipt", "eps_adjusted_with_depreciation", "figure_2024"))
    cfps_22 = float(f("Forecast", "actual_cash_flow_per_share", "FY2022"))
    cfps_24 = float(f("Forecast", "actual_cash_flow_per_share", "FY2024"))
    cfps_chg = float(f("Receipt", "cash_flow_per_share", "got"))
    lev_prom = float(f("Receipt", "leverage", "promised"))
    lev_got = float(f("Receipt", "leverage", "got"))
    lev_3mo = float(f("Results", "Rogers.debt_leverage_ratio.2023-06-30.RCI_Q223", "Value"))
    payout_prom = float(f("Receipt", "payout", "promised"))
    payout_fcf = float(f("Forecast", "payout_free_cash_flow", "actual"))
    payout_ni = float(f("Forecast", "payout_net_income", "actual"))
    rating_got = int(f("Receipt", "rating", "got"))
    closing_got = str(f("Receipt", "closing", "got"))

    v_eps_rep = str(f("Receipt", "eps_reported", "verdict"))
    v_eps_adj = str(f("Receipt", "eps_adjusted", "verdict"))
    v_cfps = str(f("Receipt", "cash_flow_per_share", "verdict"))
    v_lev = str(f("Receipt", "leverage", "verdict"))
    v_payout = str(f("Receipt", "payout", "verdict"))
    v_rating = str(f("Receipt", "rating", "verdict"))
    v_closing = str(f("Receipt", "closing", "verdict"))

    # Returns & Scenarios
    nv_full_g = float(f("Returns", "net_value", "2019A"))
    nv_full_m = float(f("Returns", "net_value_multiple", "2019A"))
    nv_half_g = float(scenarios[3]["net_value"])
    nv_half_m = float(scenarios[3]["net_value_multiple"])
    nv_none_g = float(scenarios[2]["net_value"])
    nv_none_m = float(scenarios[2]["net_value_multiple"])
    nv_bad_g = float(scenarios[7]["net_value"])
    nv_bad_m = float(scenarios[7]["net_value_multiple"])
    syn_need_g = float(f("Returns", "synergies_needed", "2019A"))
    syn_need_m = float(f("Returns", "synergies_needed_multiple", "2019A"))
    shaw_val_g = float(f("Returns", "shaw_value", "2019A"))
    shaw_val_m = float(f("Returns", "shaw_value_multiple", "2019A"))
    val_syn = float(f("Returns", "value_synergies", "2019A"))
    ev_paid_close = abs(float(f("Returns", "less_ev_paid", "2019A")))
    deal_fees = abs(float(f("Returns", "less_fees", "2019A")))

    # Forecast vs Actual (2024)
    rev_fc = float(f("Forecast", "revenue", "without_wireless"))
    rev_act = float(f("Forecast", "revenue", "actual"))
    rev_diff = float(f("Forecast", "revenue", "difference_share"))
    ebitda_fc = float(f("Forecast", "ebitda", "without_wireless"))
    ebitda_act = float(f("Forecast", "ebitda", "actual"))
    ebitda_diff = float(f("Forecast", "ebitda", "difference_share"))
    margin_fc = float(f("Forecast", "margin", "without_wireless"))
    margin_act = float(f("Forecast", "margin", "actual"))
    fin_fc = float(f("Forecast", "finance_costs", "forecast"))
    fin_act = float(f("Forecast", "finance_costs", "actual"))
    fin_diff_m = float(f("Forecast", "finance_costs", "difference"))
    fin_diff = float(f("Forecast", "finance_costs", "difference_share"))
    ni_fc = float(f("Forecast", "net_income", "forecast"))
    ni_act = float(f("Forecast", "net_income", "actual"))
    ni_diff_m = abs(float(f("Forecast", "net_income", "difference")))
    ni_diff = float(f("Forecast", "net_income", "difference_share"))
    eps_fc = float(f("Forecast", "eps", "forecast"))
    eps_act = float(f("Forecast", "eps", "actual"))
    eps_diff = float(f("Forecast", "eps", "difference_share"))
    eps_adj_fc = float(f("Forecast", "eps_adjusted", "forecast"))
    eps_adj_diff = float(f("Forecast", "eps_adjusted", "difference_share"))

    # Peers
    peer_cost_bce = float(f("Peers", "cost_growth", "BCE"))
    peer_cost_telus = float(f("Peers", "cost_growth", "TELUS"))
    peer_eb_bce = float(f("Peers", "ebitda_growth", "BCE"))
    peer_eb_telus = float(f("Peers", "ebitda_growth", "TELUS"))

    # Sensitivity & DCF
    offer_price = float(f("Deal", "offer_price", "Value"))
    dcf_base = float(f("DCF", "value_per_share", "2019A"))
    dcf_mult = float(f("DCF", "value_per_share_multiple", "2019A"))
    wacc_base = float(f("DCF", "wacc", "2019A"))
    model_debt_rate = float(sens["rate_base"]["rate"])

    # --- Assertions guarding every claim encoded in titles and verdicts ---
    assert saving_verdict == "partly visible", f"Expected partly visible savings, got {saving_verdict}"
    assert coc_low <= ret_avg <= coc_high, f"Planned return {ret_avg:.3%} no longer inside {coc_low:.1%}-{coc_high:.1%}"
    assert ret_out_avg < coc_low, f"Outage-adjusted return {ret_out_avg:.3%} is not below {coc_low:.1%}"
    assert ret_full_avg < coc_low, f"Full-depreciation return {ret_full_avg:.3%} is not below {coc_low:.1%}"
    assert ret_full_bce < coc_low and ret_full_telus < coc_low, "Full-depreciation return not below cost of capital for both peers"
    assert abs((net_cash + share_consid + shaw_borrow + shaw_leases + shaw_costs) - price_paid) < 1.0, "Price parts do not sum"
    assert nv_full_g > 0 and nv_full_m > 0, "Full-synergy net value must be positive"
    assert nv_none_g < 0 and nv_none_m < 0, "Zero-synergy net value must be negative"
    assert 0 < syn_need_m < syn_need_g < syn_promised, "Break-even synergies order changed"
    assert 0 < cost_avg < syn_promised and 0 < margin_avg < syn_promised, "Savings tests not partly visible"
    assert cost_bce < 200 and cost_telus > syn_promised, "Peer spread claim on cost test no longer holds"
    assert abs(rev_diff) < 0.05 and abs(ebitda_diff) < 0.05, "Operating results no longer close to forecast"
    assert fin_act > fin_fc and ni_act < ni_fc and eps_act < eps_fc, "Financing/net income gap no longer holds"
    assert dcf_base < offer_price and dcf_mult < offer_price, "Standalone DCF not below offer price"
    # The workbook calls a value meaningless when the two rates are under 3 points apart
    usable = [v for w, row in zip(sens["wacc_levels"], sens["shaw_grid"]) for g, v in zip(sens["growth_levels"], row) if w - g >= 0.03]
    above_offer = sum(v >= offer_price for v in usable)
    assert 0 < above_offer < len(usable) / 2, f"Expected a minority of cases above the offer, got {above_offer}/{len(usable)}"
    assert nv_half_g > 0 and nv_half_m > 0 and nv_half_m < invest_cost, "Half-savings claims on slides 5 and 10 no longer hold"
    assert cash_payout < payout_prom, "Cash dividends no longer pass the payout test"

    met_count = sum(1 for v in (v_cfps, v_lev, v_rating) if v == "met")
    miss_count = sum(1 for v in (v_payout, v_closing) if v == "not met")
    assert met_count == 3 and miss_count == 2 and v_eps_rep == "not met" and v_eps_adj == "met, on Rogers' own measure only", (
        f"Promise verdicts changed: met={met_count}, miss={miss_count}, eps_rep={v_eps_rep!r}, eps_adj={v_eps_adj!r}"
    )
    assert "confirm" in syn_verdict, "Synergy verdict changed"

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    clear_properties(prs)
    blank = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1: THE ANSWER (Clean receipt paper + dark readout, no redundant table)
    # =========================================================================
    s1 = prs.slides.add_slide(blank)
    set_bg(s1, BG_COUNTER)

    add_panel(s1, 0.55, 0.45, 7.95, 6.40, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(
        s1,
        0.90,
        0.72,
        7.25,
        0.30,
        "Rogers–Shaw deal receipt  ·  Announced March 15, 2021  ·  Closed April 3, 2023",
        size=13,
        bold=True,
        color=INK_MUTED,
    )
    t1 = (
        f"Rogers reported {fmt_b(syn_got)} a year in savings, yet the {fmt_b(price_paid)} price "
        "has not clearly been earned back"
    )
    add_box(s1, 0.90, 1.16, 7.25, 1.00, t1, size=23, bold=True, color=INK)

    lead_box = add_box(s1, 0.90, 2.34, 7.25, 3.40)
    add_paragraphs(
        lead_box.text_frame,
        [
            (
                "Savings: ",
                (
                    f"Rogers promised more than {fmt_b(syn_promised)} a year and reported {fmt_b(syn_got)}. Compared with two rivals, BCE and TELUS, "
                    f"our tests find {fmt_m(cost_avg)} on costs (from {fmt_m(cost_bce)} to {fmt_m(cost_telus)}) and {fmt_m(margin_avg)} on margin "
                    f"(from {fmt_m(margin_bce)} to {fmt_m(margin_telus)}). Verdict: {saving_verdict}."
                ),
                14.5,
                INK,
            ),
            (
                "Return on the price paid: ",
                (
                    f"Rogers paid {fmt_b(price_paid)}, after selling Freedom Mobile (most of Shaw's wireless business). "
                    f"We estimate the deal earned {fmt_pct(ret_avg)} in 2024 ({fmt_pct(ret_telus)} to {fmt_pct(ret_bce)}, depending on the rival), only just inside "
                    f"the {fmt_pct(coc_low, 0)} to {fmt_pct(coc_high, 0)} a year that Shaw's bank CIBC estimated investors wanted in 2021. After all the depreciation Rogers "
                    f"books on what it bought, it earned {fmt_pct(ret_full_avg)} ({fmt_pct(ret_full_telus)} to {fmt_pct(ret_full_bce)})."
                ),
                14.5,
                INK,
            ),
        ],
        space_after=16,
    )

    add_box(
        s1,
        0.90,
        6.14,
        7.25,
        0.52,
        "All amounts in Canadian dollars (CAD). Not investment advice. Not connected to Rogers or Shaw. "
        "Claude Code agents did most of the work.",
        size=12,
        color=INK_MUTED,
    )

    # Right: Dark slate executive readout column
    add_panel(s1, 8.78, 0.45, 4.00, 6.40, fill=SLATE_DARK, border=None)
    add_box(s1, 9.08, 0.72, 3.40, 0.32, f"2024 return on the price, against a {fmt_pct(coc_low, 0)} to {fmt_pct(coc_high, 0)} cost of capital", size=13, bold=True, color=RULE)
    add_box(s1, 9.08, 1.20, 3.40, 0.88, fmt_pct(ret_avg), size=48, bold=True, color=WHITE)
    add_box(
        s1,
        9.08,
        2.08,
        3.40,
        0.92,
        f"Our main measure ({fmt_pct(ret_telus)} TELUS to {fmt_pct(ret_bce)} BCE)\n"
        f"Without 2022 outage credits: {fmt_pct(ret_out_avg)} ({fmt_pct(ret_out_telus)} to {fmt_pct(ret_out_bce)})",
        size=13,
        color=BG_COUNTER,
    )

    add_box(s1, 9.08, 3.16, 3.40, 0.88, fmt_pct(ret_full_avg), size=48, bold=True, color=PART_BG)
    add_box(
        s1,
        9.08,
        4.04,
        3.40,
        0.82,
        f"All depreciation booked (+{fmt_m(fair_val_dep)})\nPeer range: {fmt_pct(ret_full_telus)} TELUS to {fmt_pct(ret_full_bce)} BCE",
        size=13,
        color=BG_COUNTER,
    )

    add_panel(s1, 9.08, 5.40, 3.40, 1.10, fill=BG_PAPER, border=None, rounded=True)
    add_box(
        s1,
        9.26,
        5.50,
        3.04,
        0.30,
        "Seven promises checked",
        size=13,
        bold=True,
        color=PART_INK,
    )
    add_box(
        s1,
        9.26,
        5.82,
        3.04,
        0.60,
        f"{met_count} met, {miss_count} not met, 1 split between two measures, 1 the filings can't confirm.",
        size=12,
        color=INK,
    )

    add_footer(
        s1,
        "Source: Deal Receipt workbook (Receipt!synergies, cost_test, margin_test, price_paid, deal_return, deal_return_outage, deal_return_full_depreciation); Rogers 2024 AR.",
        1,
    )
    add_notes(
        s1,
        f"This presentation checks the results of Rogers Communications buying Shaw Communications, built for a deal committee deciding what to demand before the next large merger. "
        f"All figures are in Canadian dollars. Rogers reported reaching its {fmt_b(syn_got)} yearly savings target by early 2024. "
        f"In the 2024 accounts, measured against BCE and TELUS, implied savings range from {fmt_m(sav_min)} to {fmt_m(sav_max)} depending on the rival and test, averaging {fmt_m(cost_avg)} on costs and {fmt_m(margin_avg)} on margin. "
        f"On the {fmt_b(price_paid)} net price paid, the deal earned {fmt_pct(ret_avg)} in 2024 on our main measure ({fmt_pct(ret_telus)} to {fmt_pct(ret_bce)}), only just inside the {fmt_pct(coc_low, 0)} to {fmt_pct(coc_high, 0)} cost of capital, and {fmt_pct(ret_out_avg)} ({fmt_pct(ret_out_telus)} to {fmt_pct(ret_out_bce)}) without Rogers' July 2022 outage credits. "
        f"Counting all depreciation Rogers books on Shaw's assets lowers the return to {fmt_pct(ret_full_avg)} ({fmt_pct(ret_full_telus)} to {fmt_pct(ret_full_bce)}), below the cost of capital under both rivals. So the price has not clearly been earned back.",
        "Receipt!synergies, Receipt!cost_test, Receipt!margin_test, Receipt!price_paid, Receipt!deal_return, "
        "Receipt!deal_return_outage, Receipt!deal_return_full_depreciation, Receipt!cost_of_capital_low, Receipt!cost_of_capital_high, "
        "Results!Rogers.shaw_fair_value_depreciation.FY2024.RCI_AR24.",
    )

    # =========================================================================
    # SLIDE 2: SEVEN PROMISES, CHECKED
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    set_bg(s2, BG_COUNTER)
    t2 = (
        f"Seven promises checked: {met_count} met, {miss_count} not met, "
        "earnings per share split, and savings unconfirmed in filings"
    )
    add_title(s2, t2)

    add_panel(s2, 0.55, 1.48, 12.23, 5.38, fill=BG_PAPER, border=RULE, border_pt=1.0)

    tbl = s2.shapes.add_table(8, 3, Inches(0.75), Inches(1.62), Inches(11.83), Inches(5.08)).table
    tbl.columns[0].width = Inches(3.15)
    tbl.columns[1].width = Inches(5.53)
    tbl.columns[2].width = Inches(3.15)

    headers = ["Promised (March 15, 2021)", "What happened (CAD)", "Verdict"]
    for c_i, h in enumerate(headers):
        style_cell(
            tbl.cell(0, c_i),
            h,
            size=12,
            bold=True,
            color=INK_MUTED,
            bg=BG_PAPER,
            align=PP_ALIGN.RIGHT if c_i == 2 else PP_ALIGN.LEFT,
            pad=(0.08, 0.08, 0.04, 0.06),
        )
        set_cell_borders(tbl.cell(0, c_i), bottom="171C22", width_pt=1.25)

    promise_rows = [
        (
            f"Savings above {fmt_b(syn_promised, 0)} a year within two years",
            f"Rogers reported {fmt_b(syn_got, 0)} a year by early 2024 (Q1 2024 release). The promise was more than that.",
            "◐ Company says met, filings can't confirm",
            PART_INK,
            PART_BG,
        ),
        (
            "Much higher earnings per share from the first year (2022 vs. 2024)",
            (
                f"Reported: {fmt_cad(eps_rep_22)} to {fmt_cad(eps_rep_24)}. Adjusted by Rogers (leaves out one-offs and "
                f"{fmt_m(fair_val_dep)} of Shaw asset depreciation): {fmt_cad(eps_adj_22)} to {fmt_cad(eps_adj_24)}. "
                f"With that depreciation counted (added later), {fmt_cad(eps_adj_dep_24)} wouldn't pass: we forecast {fmt_cad(eps_alone)} for Rogers alone. "
                f"Interest on money borrowed early for Shaw had already cut 2022 by about $0.31. Reported 2023, the year it closed: {fmt_cad(eps_rep_23)}."
            ),
            f"✕ Reported: not met\n◐ Adjusted: {v_eps_adj}",
            INK,
            BG_PAPER_ALT,
        ),
        (
            "Much higher cash flow per share from the first year",
            f"{fmt_cad(cfps_22)} to {fmt_cad(cfps_24)} ({fmt_pct(cfps_chg, 1, sign=True)}). Rogers gave no number for either promise, so met means above both 2022 and our forecast for Rogers alone.",
            "✓ Met",
            MET_INK,
            MET_BG,
        ),
        (
            f"Debt just over {fmt_x(lev_prom, 0)} yearly operating profit before depreciation, at closing",
            f"{fmt_x(lev_got)} in June 2023, counting 12 months of Shaw. Rogers also printed {fmt_x(lev_3mo)}, counting 3 months, which wouldn't pass.",
            "✓ Met",
            MET_INK,
            MET_BG,
        ),
        (
            f"Dividends below {fmt_pct(payout_prom, 0)} within 24 months",
            f"{fmt_pct(payout_fcf)} of free cash flow and {fmt_pct(payout_ni)} of net income. Rogers didn't say 30% of what, so we needed both below it. Cash dividends alone were {fmt_pct(cash_payout, 0)} of free cash flow.",
            "✕ Not met",
            MISS_INK,
            MISS_BG,
        ),
        (
            "Investment-grade credit rating kept",
            f"Kept across all {rating_got} agencies (S&P, Moody's, Fitch, DBRS Morningstar).",
            "✓ Met",
            MET_INK,
            MET_BG,
        ),
        (
            "Closing in the first half of 2022",
            f"Closed {closing_got}, nine months after the promised window.",
            "✕ Not met",
            MISS_INK,
            MISS_BG,
        ),
    ]

    row_heights = [0.34, 0.52, 1.36, 0.60, 0.60, 0.72, 0.45, 0.45]
    for idx, h in enumerate(row_heights):
        tbl.rows[idx].height = Inches(h)

    for r_i, (prom, got, verd, v_ink, v_bg) in enumerate(promise_rows, start=1):
        b_col = "171C22" if r_i == len(promise_rows) else "C6CFD9"
        style_cell(tbl.cell(r_i, 0), prom, size=12, bold=True, color=INK, bg=BG_PAPER)
        style_cell(tbl.cell(r_i, 1), got, size=12, bold=False, color=INK, bg=BG_PAPER)
        style_cell(tbl.cell(r_i, 2), verd, size=12, bold=True, color=v_ink, bg=v_bg, align=PP_ALIGN.RIGHT)
        for c_i in range(3):
            set_cell_borders(tbl.cell(r_i, c_i), bottom=b_col, width_pt=(1.25 if r_i == len(promise_rows) else 0.75))

    add_footer(
        s2,
        "Source: Deal Receipt workbook (Receipt!synergies, eps_reported, eps_adjusted, eps_adjusted_with_depreciation, cash_flow_per_share, leverage, payout, rating, closing; Forecast).",
        2,
    )
    add_notes(
        s2,
        f"Here is the receipt across all seven commitments from Rogers' March 15, 2021 announcement release. "
        f"Three were met: operating cash flow per share rose from {fmt_cad(cfps_22)} to {fmt_cad(cfps_24)}; "
        f"leverage at June 2023 was {fmt_x(lev_got)} counting 12 months of Shaw, alongside {fmt_x(lev_3mo)} printed on three months since closing; "
        f"and Rogers kept investment-grade ratings at all {rating_got} agencies. "
        f"Two were missed: the deal closed on {closing_got}, nine months after the promised window, and 2024 dividend payout was {fmt_pct(payout_fcf)} of free cash flow and {fmt_pct(payout_ni)} of net income. "
        f"Those printed payout ratios count dividends paid in shares; cash dividends alone were {fmt_pct(cash_payout, 0)} of free cash flow, which would pass on that measure. "
        f"Earnings per share split: reported EPS fell from {fmt_cad(eps_rep_22)} to {fmt_cad(eps_rep_24)}, while Rogers' adjusted EPS rose from {fmt_cad(eps_adj_22)} to {fmt_cad(eps_adj_24)} — met, on Rogers' own measure only, because it leaves out {fmt_m(fair_val_dep)} of Shaw asset depreciation. Putting that back yields about {fmt_cad(eps_adj_dep_24)}. "
        f"Finally, Rogers reported {fmt_b(syn_got, 0)} of savings, which filings alone cannot confirm.",
        "Receipt!synergies, Receipt!eps_reported, Receipt!eps_adjusted, Receipt!eps_adjusted_with_depreciation, "
        "Receipt!cash_flow_per_share, Receipt!leverage, Receipt!payout, Receipt!rating, Receipt!closing; "
        "Forecast!actual_eps, Forecast!actual_eps_adjusted, Forecast!actual_cash_flow_per_share, "
        "Forecast!payout_free_cash_flow, Forecast!payout_net_income; "
        "Results!Rogers.shaw_fair_value_depreciation.FY2024.RCI_AR24, Results!Rogers.debt_leverage_ratio.2023-06-30.RCI_Q223.",
    )

    # =========================================================================
    # SLIDE 3: HOW IT WAS JUDGED (Leaner, accurate timeline + prior knowledge + amendments)
    # =========================================================================
    s3 = prs.slides.add_slide(blank)
    set_bg(s3, BG_COUNTER)
    t3 = "We set the rules before opening the later reports, but not blind"
    add_title(s3, t3)

    # Top: Horizontal 4-step timeline inside paper frame
    add_panel(s3, 0.55, 1.48, 12.23, 2.22, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(s3, 0.80, 1.62, 11.73, 0.28, "Timeline of the deal and this review", size=13, bold=True, color=INK_MUTED)

    line = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.28), Inches(2.14), Inches(8.85), Inches(0.03))
    line.fill.solid()
    line.fill.fore_color.rgb = RULE_STRONG
    line.line.fill.background()
    line.shadow.inherit = False

    milestones = [
        ("March 15, 2021", "Deal announced", "The model uses documents published by then, plus the bank opinions in Shaw's April 2021 circular.", SLATE_DARK),
        ("April 3, 2023", "Deal closed", "Freedom Mobile sold; ~501,000 Shaw Mobile customers stayed.", STEEL_BLUE),
        ("Dec 27, 2026", "Judging rules saved", "Committed before we opened any later report.", STEEL_BLUE),
        ("Dec 28, 2026", "Model frozen, then tested", "2021-basis model frozen; 2023–25 reports opened and changes logged.", PART_INK),
    ]
    for i, (dt, head, desc, dot_col) in enumerate(milestones):
        cx = 1.15 + i * 2.95
        dot = s3.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx), Inches(2.02), Inches(0.26), Inches(0.26))
        dot.fill.solid()
        dot.fill.fore_color.rgb = dot_col
        dot.line.color.rgb = BG_PAPER
        dot.line.width = Pt(2.0)
        dot.shadow.inherit = False
        add_box(s3, cx - 0.35, 2.36, 2.78, 0.26, dt, size=12, bold=True, color=dot_col)
        add_box(s3, cx - 0.35, 2.62, 2.78, 0.28, head, size=13, bold=True, color=INK)
        add_box(s3, cx - 0.35, 2.92, 2.78, 0.66, desc, size=12, color=INK_MUTED)

    # Bottom: Two lean blocks for a deal committee
    add_panel(s3, 0.55, 3.92, 6.20, 2.94, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(s3, 0.80, 4.08, 5.70, 0.32, "What we already knew when writing the rules", size=14.5, bold=True, color=INK)
    left_b = add_box(s3, 0.80, 4.46, 5.70, 2.28)
    add_paragraphs(
        left_b.text_frame,
        [
            (
                "From the news and the brief: ",
                "The deal had closed, Rogers had reported $1B of savings, Freedom Mobile was sold, and debt was 4.7x adjusted EBITDA in early 2024.",
                12.5,
                INK,
            ),
            (
                "From search results: ",
                "Later debt headlines, BCE's EBITDA and TELUS's revenue for 2022 and 2023, and the Cogeco, MLSE and Blackstone deals. None was used in the model's assumptions.",
                12.5,
                INK,
            ),
        ],
        space_after=10,
        bullet=True,
    )

    add_panel(s3, 6.98, 3.92, 5.80, 2.94, fill=BG_PAPER_ALT, border=RULE, border_pt=1.0)
    add_box(s3, 7.23, 4.08, 5.30, 0.32, "Changes logged after opening the reports", size=14.5, bold=True, color=INK)
    right_b = add_box(s3, 7.23, 4.46, 5.30, 2.28)
    add_paragraphs(
        right_b.text_frame,
        [
            (
                "Four open choices filled in later: ",
                f'"Just over 5x" means below 5.5x. Debt uses {fmt_x(lev_got)}; {fmt_x(lev_3mo)} wouldn\'t pass. Earnings must beat 2022 and Rogers alone. Dividends must pass on both measures.',
                12.5,
                INK,
            ),
            (
                "Price correction & extra views: ",
                f"Added {fmt_m(costs_2021)} of 2021 deal costs (now {fmt_m(shaw_costs)} in all), which took the return from 5.3% to {fmt_pct(ret_avg)}. Extra views, not used for verdicts: all depreciation, no outage credits, cable only.",
                12.5,
                INK,
            ),
        ],
        space_after=10,
        bullet=True,
    )

    add_footer(
        s3,
        "Source: docs/RECEIPT_PLAN.md (with Dec 27–28, 2026 amendments); Receipt!shaw_costs, deal_return_outage.",
        3,
    )
    add_notes(
        s3,
        f"Here is how the deal was judged. We did not build the model in 2021; we built it in December 2026 using only documents published by March 15, 2021, and the bank opinions in Shaw's April 2021 circular. "
        f"On December 27, 2026, we saved the judging rules in RECEIPT_PLAN.md before opening any later annual reports. On December 28, we froze the model and then opened the 2023 to 2025 filings. "
        f"The top of the plan lists what was already known from the brief and search snippets — the closing date, Rogers' reported $1 billion of synergies, Freedom Mobile's sale, Q1 2024 leverage of 4.7x, and later Cogeco, MLSE, and Blackstone deals — and confirms none was used in the model's assumptions. "
        f"For the no-merger yardstick, we used equal-weighted telecom segments of BCE and TELUS chained year by year: from 2022 to 2024, costs moved {fmt_pct(peer_cost_bce, 1, sign=True)} at BCE and {fmt_pct(peer_cost_telus, 1, sign=True)} at TELUS, while EBITDA grew {fmt_pct(peer_eb_bce, 1, sign=True)} and {fmt_pct(peer_eb_telus, 1, sign=True)}. "
        f"All post-opening changes are logged openly: four choices the plan had left open were made after opening the filings: below 5.5x for debt, the {fmt_x(lev_got)} ratio and not the {fmt_x(lev_3mo)}, beating both 2022 and Rogers alone for earnings per share, and both dividend ratios below 30%. The debt choice decides a verdict, because {fmt_x(lev_3mo)} would not pass. In addition, 2021 deal costs were added to the price and extra views such as full-depreciation and outage-adjusted returns were added.",
        "Peers!cost_growth, Peers!ebitda_growth, Receipt!shaw_costs, Receipt!deal_return_outage, "
        "Results!Rogers.shaw_fair_value_depreciation.FY2024.RCI_AR24.",
    )

    # =========================================================================
    # SLIDE 4: WHAT ROGERS PAID ($24.2B buildup)
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    set_bg(s4, BG_COUNTER)
    t4 = f"Rogers paid {fmt_b(price_paid)} for Shaw, after the cash it got for selling Freedom Mobile"
    add_title(s4, t4)

    # Left: Native horizontal bar chart showing exact parts + Total Paid
    add_panel(s4, 0.55, 1.48, 7.65, 5.38, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(s4, 0.80, 1.64, 7.15, 0.28, "Net price buildup (CAD billions)", size=13, bold=True, color=INK_MUTED)

    cd4 = CategoryChartData()
    cd4.categories = [
        "Total net price paid",
        "Deal & integration costs",
        "Shaw leases assumed",
        "Shaw borrowings assumed",
        "Rogers shares to Shaw family",
        "Net cash paid (less Freedom)",
    ]
    vals4 = [
        price_paid / 1000.0,
        shaw_costs / 1000.0,
        shaw_leases / 1000.0,
        shaw_borrow / 1000.0,
        share_consid / 1000.0,
        net_cash / 1000.0,
    ]
    cd4.add_series("CAD billions", vals4)
    ch4 = s4.shapes.add_chart(
        XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.72), Inches(1.98), Inches(7.32), Inches(4.74), cd4
    ).chart
    ch4.has_title = False
    style_chart_common(ch4, show_legend=False)
    ch4.plots[0].gap_width = 75

    ser4 = ch4.series[0]
    ser4.format.fill.solid()
    ser4.format.fill.fore_color.rgb = STEEL_BLUE
    ser4.points[0].format.fill.solid()
    ser4.points[0].format.fill.fore_color.rgb = SLATE_DARK
    ser4.points[1].format.fill.solid()
    ser4.points[1].format.fill.fore_color.rgb = OCHRE

    ser4.has_data_labels = True
    dl4 = ser4.data_labels
    dl4.show_value = True
    dl4.position = XL_LABEL_POSITION.OUTSIDE_END
    dl4.number_format = "$#,##0.00\"B\""
    dl4.font.name = FONT
    dl4.font.size = Pt(12)
    dl4.font.bold = True
    dl4.font.color.rgb = INK

    quiet_axis(ch4.category_axis, font_size=12, grid=False)
    quiet_axis(ch4.value_axis, font_size=12, grid=True)
    ch4.value_axis.minimum_scale = 0.0
    ch4.value_axis.maximum_scale = 28.0
    ch4.value_axis.major_unit = 5.0
    ch4.value_axis.tick_labels.number_format = "$#,##0\"B\""

    # Right: Receipt-style exact CAD millions ledger + purchase note memo
    add_panel(s4, 8.45, 1.48, 4.33, 5.38, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(s4, 8.70, 1.64, 3.83, 0.28, "Price receipt (CAD millions)", size=13, bold=True, color=INK_MUTED)

    t4_tbl = s4.shapes.add_table(6, 2, Inches(8.70), Inches(1.98), Inches(3.83), Inches(2.44)).table
    t4_tbl.columns[0].width = Inches(2.65)
    t4_tbl.columns[1].width = Inches(1.18)
    ledger_rows = [
        ("Net cash paid (less Freedom)", fmt_m(net_cash)),
        ("Shares to Shaw family", fmt_m(share_consid)),
        ("Shaw borrowings taken on", fmt_m(shaw_borrow)),
        ("Shaw leases taken on", fmt_m(shaw_leases)),
        ("Deal & integration costs", fmt_m(shaw_costs)),
        ("Total paid", fmt_m(price_paid)),
    ]
    for r_i, (lbl, val) in enumerate(ledger_rows):
        is_tot = r_i == 5
        style_cell(t4_tbl.cell(r_i, 0), lbl, size=12, bold=is_tot, color=INK, bg=(BG_PAPER_ALT if is_tot else BG_PAPER), pad=(0.06, 0.04, 0.03, 0.03))
        style_cell(t4_tbl.cell(r_i, 1), val, size=12, bold=is_tot, color=INK, bg=(BG_PAPER_ALT if is_tot else BG_PAPER), align=PP_ALIGN.RIGHT, pad=(0.04, 0.06, 0.03, 0.03))
        set_cell_borders(t4_tbl.cell(r_i, 0), bottom=("171C22" if is_tot else "C6CFD9"), top=("171C22" if is_tot else None), width_pt=(1.25 if is_tot else 0.75))
        set_cell_borders(t4_tbl.cell(r_i, 1), bottom=("171C22" if is_tot else "C6CFD9"), top=("171C22" if is_tot else None), width_pt=(1.25 if is_tot else 0.75))

    memo4 = add_box(s4, 8.70, 4.58, 3.83, 2.12)
    add_paragraphs(
        memo4.text_frame,
        [
            (
                "What's in it: ",
                f"Rogers paid {fmt_m(total_consid)} for Shaw's shares, in cash and Rogers shares, before selling Freedom Mobile for $2.85B including debt ({fmt_m(freedom_proceeds)} cash). About 501,000 Shaw Mobile customers stayed.",
                12,
                INK,
            ),
            (
                "What's left out: ",
                f"{fmt_m(consent_fees)} of fees to keep the Shaw financing when closing slipped. With them the 2024 return is {fmt_pct(ret_fees_avg)} ({fmt_pct(ret_fees_telus)} to {fmt_pct(ret_fees_bce)}, added later).",
                12,
                INK,
            ),
        ],
        space_after=6,
    )

    add_footer(
        s4,
        "Source: Deal Receipt workbook (Receipt!net_cash_paid, share_consideration, shaw_borrowings, shaw_leases, shaw_costs, price_paid; deal_return_consent_fees; Results!Shaw.freedom_proceeds, consideration, Rogers.consent_fees).",
        4,
    )
    add_notes(
        s4,
        f"To check whether the merger earned back its price, we first build the net purchase price from Rogers' filings. "
        f"Rogers paid {fmt_m(price_paid)} — {fmt_b(price_paid)} Canadian — net for Shaw after selling Freedom Mobile. "
        f"Net cash paid for Shaw's shares was {fmt_m(net_cash)}, which deducts the {fmt_m(freedom_proceeds)} cash Rogers received from selling Freedom Mobile to Quebecor. "
        f"Freedom Mobile was most of Shaw's wireless business, sold for $2.85 billion including debt; about 501,000 Shaw Mobile customers stayed with Rogers. "
        f"Adding {fmt_m(share_consid)} of Rogers shares issued to the Shaw family, {fmt_m(shaw_borrow)} of assumed borrowings, {fmt_m(shaw_leases)} of assumed leases, "
        f"and {fmt_m(shaw_costs)} of reported acquisition and integration costs ({f('Receipt', 'shaw_costs', 'label')}) gives {fmt_m(price_paid)}. "
        f"At closing, Rogers booked {fmt_m(goodwill_act)} of goodwill against our model's {fmt_m(goodwill_fc)} estimate.",
        "Receipt!net_cash_paid, Receipt!share_consideration, Receipt!shaw_borrowings, Receipt!shaw_leases, "
        "Receipt!shaw_costs, Receipt!price_paid, Results!Shaw.freedom_proceeds.2023-04-03.RCI_AR23, "
        "Results!Shaw.consideration.2023-04-03.RCI_AR23, Forecast!goodwill.",
    )

    # =========================================================================
    # SLIDE 5: ON ANNOUNCEMENT DAY, EVERYTHING HUNG ON THE SAVINGS
    # =========================================================================
    s5 = prs.slides.add_slide(blank)
    set_bg(s5, BG_COUNTER)
    t5 = (
        f"In our model, the deal lost value without synergies and needed "
        f"{fmt_m(syn_need_m)} to {fmt_m(syn_need_g)} a year to break even"
    )
    add_title(s5, t5)

    # Left: Native clustered column chart of Net Value to Rogers ($B) by scenario & method
    add_panel(s5, 0.55, 1.48, 7.75, 5.38, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(
        s5,
        0.80,
        1.64,
        7.25,
        0.28,
        "Net value to Rogers (CAD billions, our model from 2021 documents)",
        size=13,
        bold=True,
        color=INK_MUTED,
    )

    cd5 = CategoryChartData()
    cd5.categories = [
        f"Full savings\n({fmt_b(syn_promised)}/yr)",
        f"Half savings\n({fmt_m(syn_promised / 2)}/yr)",
        "No savings\n($0/yr)",
    ]
    cd5.add_series("Growth method (DCF)", [nv_full_g / 1000.0, nv_half_g / 1000.0, nv_none_g / 1000.0])
    cd5.add_series("Exit multiple method", [nv_full_m / 1000.0, nv_half_m / 1000.0, nv_none_m / 1000.0])

    ch5 = s5.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.72), Inches(1.98), Inches(7.42), Inches(4.74), cd5
    ).chart
    style_chart_common(ch5, show_legend=True, legend_pos=XL_LEGEND_POSITION.TOP)
    ch5.plots[0].gap_width = 95
    ch5.plots[0].overlap = -15

    colors5 = [SLATE_DARK, STEEL_BLUE]
    for s_idx, ser in enumerate(ch5.series):
        ser.invert_if_negative = False
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = colors5[s_idx]
        # Solid fill on negative no-savings bars: set invertIfNegative=0 inside the <c:dPt> element itself
        ser.points[2].format.fill.solid()
        ser.points[2].format.fill.fore_color.rgb = colors5[s_idx]
        set_dpt_invert_false(ser, 2)
        ser.has_data_labels = True
        dl = ser.data_labels
        dl.show_value = True
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        dl.number_format = "+$#,##0.0\"B\";-$#,##0.0\"B\";$0.0\"B\""
        dl.font.name = FONT
        dl.font.size = Pt(12)
        dl.font.bold = True
        dl.font.color.rgb = INK

    quiet_axis(ch5.category_axis, font_size=12, grid=False)
    ch5.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    quiet_axis(ch5.value_axis, font_size=12, grid=True)
    ch5.value_axis.minimum_scale = -6.0
    ch5.value_axis.maximum_scale = 12.5
    ch5.value_axis.major_unit = 3.0
    ch5.value_axis.tick_labels.number_format = "+$#,##0\"B\";-$#,##0\"B\";$0\"B\""

    # Right: Break-even savings & deal math panel
    add_panel(s5, 8.55, 1.48, 4.23, 5.38, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(s5, 8.80, 1.64, 3.73, 0.28, "Savings needed to break even", size=13, bold=True, color=INK_MUTED)

    add_panel(s5, 8.80, 2.02, 3.73, 1.32, fill=PART_BG, border=None, rounded=True)
    add_box(
        s5,
        8.98,
        2.12,
        3.37,
        0.54,
        f"{fmt_m(syn_need_g)}/yr   |   {fmt_m(syn_need_m)}/yr",
        size=20,
        bold=True,
        color=PART_INK,
    )
    add_box(
        s5,
        8.98,
        2.68,
        3.37,
        0.58,
        f"Growth and multiple method, at a {fmt_pct(wacc_base)} WACC. At {fmt_pct(coc_high)}: {fmt_m(sens['range_high']['syn_growth'])} and {fmt_m(sens['range_high']['syn_mult'])}.",
        size=12,
        color=INK,
    )

    m5 = add_box(s5, 8.80, 3.54, 3.73, 3.16)
    add_paragraphs(
        m5.text_frame,
        [
            (
                "Standalone shortfall: ",
                f"Shaw alone was worth {fmt_b(shaw_val_g)} (growth) or {fmt_b(shaw_val_m)} (multiple) against {fmt_b(ev_paid_close + deal_fees)} in enterprise value and fees.",
                12.5,
                INK,
            ),
            (
                "It hung on the savings: ",
                f"With none, Rogers would lose {fmt_b(abs(nv_none_m))} to {fmt_b(abs(nv_none_g))}. With all of them, it would gain {fmt_b(nv_full_g)} to {fmt_b(nv_full_m)}.",
                12.5,
                MISS_INK,
            ),
            (
                "Not in these values: ",
                f"The {fmt_b(invest)} Rogers promised to invest. If all of it were new, each bar would be up to {fmt_b(invest_cost)} lower, and half the savings wouldn't be enough.",
                12.5,
                INK,
            ),
        ],
        space_after=10,
    )

    add_footer(
        s5,
        "Source: Deal Receipt workbook (Returns!net_value, net_value_multiple, synergies_needed, synergies_needed_multiple, shaw_value, value_synergies; Scenarios!1,2,3,7; Sensitivity!range_high; Cover).",
        5,
    )
    add_notes(
        s5,
        f"Using 2021 documents alone, the deal's value depended entirely on synergies. "
        f"Shaw as a standalone business was worth {fmt_b(shaw_val_g)} on the perpetual-growth DCF method, or {fmt_b(shaw_val_m)} on the exit-multiple method, "
        f"compared with {fmt_b(ev_paid_close)} of enterprise value paid at closing plus {fmt_m(deal_fees)} of fees. "
        f"Without synergies, the deal would lose {fmt_b(abs(nv_none_g))} of value for Rogers on the growth method and {fmt_b(abs(nv_none_m))} on the multiple method. "
        f"With the full {fmt_b(syn_promised)} a year of synergies — worth {fmt_b(val_syn)} in present value net of integration costs — net value reached {fmt_b(nv_full_g)} to {fmt_b(nv_full_m)}. "
        f"To break even at our {fmt_pct(wacc_base)} base cost of capital, Rogers needed {fmt_m(syn_need_g)} a year on the growth method or {fmt_m(syn_need_m)} on the multiple method — "
        f"rising to {fmt_m(sens['range_high']['syn_growth'])} and {fmt_m(sens['range_high']['syn_mult'])} a year at a {fmt_pct(coc_high, 0)} cost of capital. "
        f"The values leave out the {fmt_b(invest)} the release promised to invest: if all of it were new, it would cost up to {fmt_b(invest_cost)} at closing, before any tax saving. If several things went wrong at once, net value would be {fmt_b(nv_bad_g, sign=True)} on the growth method or {fmt_b(nv_bad_m, sign=True)} on the multiple method. The Shaw family owns 4.5% of the merged company, so that part of the value is theirs.",
        "Returns!net_value, Returns!net_value_multiple, Returns!synergies_needed, Returns!synergies_needed_multiple, "
        "Returns!shaw_value, Returns!shaw_value_multiple, Returns!value_synergies, Returns!value_integration, "
        "Returns!less_ev_paid, Returns!less_fees, Scenarios!1, Scenarios!2, Scenarios!3, Sensitivity!range_high.",
    )

    # =========================================================================
    # SLIDE 6: DID THE SAVING SHOW UP? (Native XY Dot-and-Range Chart)
    # =========================================================================
    s6 = prs.slides.add_slide(blank)
    set_bg(s6, BG_COUNTER)
    t6 = (
        f"On average our tests find only part of the {fmt_b(syn_got)} Rogers reported, "
        f"and against BCE alone just {fmt_m(cost_bce)} on costs"
    )
    add_title(s6, t6)

    add_panel(s6, 0.55, 1.48, 7.85, 5.38, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(s6, 0.80, 1.64, 7.35, 0.28, f"2024 implied savings vs. the {fmt_m(syn_got)} Rogers reported (CAD millions)", size=13, bold=True, color=INK_MUTED)

    row_labels_6 = [
        ("Cost test", "costs vs. peers", 3.24),
        ("Margin test", "margin vs. peers", 4.28),
        ("No yardstick", "2022 costs flat", 5.33),
    ]
    for name, sub, ry in row_labels_6:
        add_box(s6, 0.72, ry, 1.52, 0.28, name, size=13, bold=True, color=INK, align=PP_ALIGN.RIGHT)
        add_box(s6, 0.72, ry + 0.26, 1.52, 0.26, sub, size=12, color=INK_MUTED, align=PP_ALIGN.RIGHT)

    xy6 = XyChartData()
    s_rng_c = xy6.add_series("Peer range")
    s_rng_c.add_data_point(cost_bce, 3.0)
    s_rng_c.add_data_point(cost_telus, 3.0)
    s_rng_m = xy6.add_series("Margin range")
    s_rng_m.add_data_point(margin_bce, 2.0)
    s_rng_m.add_data_point(margin_telus, 2.0)
    s_ref6 = xy6.add_series(f"Rogers reported ({fmt_m(syn_got)})")
    s_ref6.add_data_point(syn_got, 0.45)
    s_ref6.add_data_point(syn_got, 3.45)
    s_bce6 = xy6.add_series("BCE")
    s_bce6.add_data_point(cost_bce, 3.0)
    s_bce6.add_data_point(margin_bce, 2.0)
    s_avg6 = xy6.add_series("Peer average")
    s_avg6.add_data_point(cost_avg, 3.0)
    s_avg6.add_data_point(margin_avg, 2.0)
    s_tel6 = xy6.add_series("TELUS")
    s_tel6.add_data_point(cost_telus, 3.0)
    s_tel6.add_data_point(margin_telus, 2.0)
    s_np6 = xy6.add_series("No yardstick")
    s_np6.add_data_point(cost_nopeer, 1.0)

    ch6 = s6.shapes.add_chart(
        XL_CHART_TYPE.XY_SCATTER_LINES, Inches(2.30), Inches(1.96), Inches(5.96), Inches(4.74), xy6
    ).chart
    style_chart_common(ch6, show_legend=True, legend_pos=XL_LEGEND_POSITION.TOP)

    for idx in (0, 1):
        ser = ch6.series[idx]
        ser.format.line.color.rgb = RANGE_GREY
        ser.format.line.width = Pt(3.5)
        ser.marker.style = XL_MARKER_STYLE.NONE

    ser_ref = ch6.series[2]
    ser_ref.format.line.color.rgb = PART_INK
    ser_ref.format.line.width = Pt(2.0)
    ser_ref.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    ser_ref.marker.style = XL_MARKER_STYLE.NONE

    ser_bce = ch6.series[3]
    ser_bce.format.line.fill.background()
    ser_bce.marker.style = XL_MARKER_STYLE.CIRCLE
    ser_bce.marker.size = 11
    ser_bce.marker.format.fill.solid()
    ser_bce.marker.format.fill.fore_color.rgb = BG_PAPER
    ser_bce.marker.format.line.color.rgb = STEEL_BLUE
    ser_bce.marker.format.line.width = Pt(2.25)

    ser_avg = ch6.series[4]
    ser_avg.format.line.fill.background()
    ser_avg.marker.style = XL_MARKER_STYLE.DIAMOND
    ser_avg.marker.size = 12
    ser_avg.marker.format.fill.solid()
    ser_avg.marker.format.fill.fore_color.rgb = SLATE_DARK
    ser_avg.marker.format.line.color.rgb = SLATE_DARK

    ser_tel = ch6.series[5]
    ser_tel.format.line.fill.background()
    ser_tel.marker.style = XL_MARKER_STYLE.SQUARE
    ser_tel.marker.size = 10
    ser_tel.marker.format.fill.solid()
    ser_tel.marker.format.fill.fore_color.rgb = OCHRE
    ser_tel.marker.format.line.color.rgb = OCHRE

    ser_np = ch6.series[6]
    ser_np.format.line.fill.background()
    ser_np.marker.style = XL_MARKER_STYLE.TRIANGLE
    ser_np.marker.size = 11
    ser_np.marker.format.fill.solid()
    ser_np.marker.format.fill.fore_color.rgb = INK_MUTED
    ser_np.marker.format.line.color.rgb = INK_MUTED

    set_xy_custom_labels(ser_bce, [(0, f"BCE {fmt_m(cost_bce)}", "b", STEEL_BLUE, True), (1, f"BCE {fmt_m(margin_bce)}", "l", STEEL_BLUE, True)], size_pt=12)
    set_xy_custom_labels(ser_avg, [(0, f"{fmt_m(cost_avg)} avg", "t", INK, True), (1, f"{fmt_m(margin_avg)} avg", "t", INK, True)], size_pt=12)
    set_xy_custom_labels(ser_tel, [(0, f"TELUS {fmt_m(cost_telus)}", "b", OCHRE, True), (1, f"TELUS {fmt_m(margin_telus)}", "r", OCHRE, True)], size_pt=12)
    set_xy_custom_labels(ser_np, [(0, f"{fmt_m(cost_nopeer)}", "r", INK, True)], size_pt=12)
    set_xy_custom_labels(ser_ref, [(1, f"Reported {fmt_m(syn_got)}", "r", PART_INK, True)], size_pt=12)

    legend_el = ch6.legend._element
    for hide_idx in (0, 1, 2):
        le = etree.SubElement(legend_el, qn("c:legendEntry"))
        etree.SubElement(le, qn("c:idx")).set("val", str(hide_idx))
        etree.SubElement(le, qn("c:delete")).set("val", "1")

    quiet_axis(ch6.category_axis, font_size=12, grid=True)
    ch6.category_axis.minimum_scale = 0.0
    ch6.category_axis.maximum_scale = 1480.0
    ch6.category_axis.major_unit = 250.0
    ch6.category_axis.tick_labels.number_format = "$#,##0\"M\""
    quiet_axis(ch6.value_axis, font_size=12, grid=False, visible=False)
    ch6.value_axis.minimum_scale = 0.35
    ch6.value_axis.maximum_scale = 3.95
    ch6.value_axis.major_unit = 1.0

    # Right: Plain-English interpretation & BCE warning
    add_panel(s6, 8.65, 1.48, 4.13, 5.38, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_panel(s6, 8.90, 1.70, 3.63, 0.70, fill=PART_BG, border=None, rounded=True)
    add_box(s6, 9.06, 1.82, 3.31, 0.46, f"◐  Verdict: {saving_verdict}", size=16, bold=True, color=PART_INK)

    b6 = add_box(s6, 8.90, 2.58, 3.63, 4.12)
    add_paragraphs(
        b6.text_frame,
        [
            (
                f"BCE alone gives just {fmt_m(cost_bce)} on costs: ",
                (
                    f"The cost test spans {fmt_m(cost_bce)} (BCE) to {fmt_m(cost_telus)} (TELUS). "
                    f"TELUS's costs grew {fmt_pct(peer_cost_telus)}, partly because it bought LifeWorks in September 2022, while BCE's fell {fmt_pct(abs(peer_cost_bce))}."
                ),
                12.5,
                INK,
            ),
            (
                "Margin test is tighter: ",
                f"Both peers cluster near half the claim: {fmt_m(margin_bce)} (BCE) to {fmt_m(margin_telus)} (TELUS), avg {fmt_m(margin_avg)}. Without the 2022 outage credits (added later), {fmt_m(margin_outage_avg)} ({fmt_m(margin_outage[0])} to {fmt_m(margin_outage[1])}).",
                12.5,
                INK,
            ),
            (
                f"No-peer check gives {fmt_m(cost_nopeer)}: ",
                f"Holding 2022 combined costs flat ({fmt_m(f('Receipt', 'combined_costs_2022', 'Average'))} vs. {fmt_m(f('Receipt', 'actual_costs', 'Average'))}) leaves {fmt_m(cost_nopeer)}.",
                12.5,
                INK,
            ),
            (
                "Extra cable-only view: ",
                f"Cable costs show {fmt_m(cable_cost_avg)} avg ({fmt_m(cable_cost_bce)} BCE, {fmt_m(cable_cost_telus)} TELUS); added later, not used for the verdict.",
                12,
                INK_MUTED,
            ),
        ],
        space_after=9,
    )

    add_footer(
        s6,
        "Source: Deal Receipt workbook (Receipt!cost_test, margin_test, saving_verdict, combined_costs_2022, actual_costs, cable_cost_test, margin_test_outage; Peers!cost_growth).",
        6,
    )
    add_notes(
        s6,
        f"Annual reports do not have a line called synergies, so we tested 2024 accounts three ways against the {fmt_m(syn_got)} Rogers reported. "
        f"Both peer-adjusted averages landed above zero but below {fmt_m(syn_promised)}: {fmt_m(cost_avg)} on costs and {fmt_m(margin_avg)} on margin, giving a verdict of partly visible. "
        f"On the cost test, the two peers disagree sharply. TELUS's costs grew {fmt_pct(peer_cost_telus)}, partly because it bought LifeWorks in September 2022, pushing the TELUS comparison to {fmt_m(cost_telus)}. "
        f"Against BCE alone, whose costs edged down {fmt_pct(abs(peer_cost_bce))}, the cost test gives just {fmt_m(cost_bce)}. "
        f"Holding 2022 combined costs flat with no peer gives {fmt_m(cost_nopeer)}. "
        f"The margin test is tighter across peers: {fmt_m(margin_bce)} to {fmt_m(margin_telus)}, or {fmt_m(margin_outage_avg)} after adjusting for Rogers' July 2022 outage credits. "
        f"Behind the margin test, adjusted EBITDA moved {fmt_pct(peer_eb_bce, 1, sign=True)} at BCE and {fmt_pct(peer_eb_telus, 1, sign=True)} at TELUS from 2022 to 2024.",
        "Receipt!cost_test, Receipt!margin_test, Receipt!synergies, Receipt!saving_verdict, "
        "Receipt!combined_costs_2022, Receipt!actual_costs, Receipt!margin_test_outage, "
        "Receipt!cable_cost_test, Peers!cost_growth.",
    )

    # =========================================================================
    # SLIDE 7: WAS THE PRICE EARNED BACK? (Planned 5.2%, Outage 4.7%, Full 2.4% vs 5%–6%)
    # =========================================================================
    s7 = prs.slides.add_slide(blank)
    set_bg(s7, BG_COUNTER)
    t7 = (
        f"We estimate the deal earned {fmt_pct(ret_avg)} on its price ({fmt_pct(ret_telus)} to {fmt_pct(ret_bce)}), "
        f"or {fmt_pct(ret_full_avg)} ({fmt_pct(ret_full_telus)} to {fmt_pct(ret_full_bce)}) after all depreciation"
    )
    add_title(s7, t7)

    add_panel(s7, 0.55, 1.48, 7.85, 5.38, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(
        s7,
        0.80,
        1.64,
        7.35,
        0.28,
        f"2024 after-tax return on {fmt_b(price_paid)} price vs. {fmt_pct(coc_low, 0)} to {fmt_pct(coc_high, 0)} cost of capital",
        size=13,
        bold=True,
        color=INK_MUTED,
    )

    row_labels_7 = [
        ("Main measure", "Shaw's old\ndepreciation", 3.14),
        ("No 2022 outage", "adds back July\n2022 credits", 4.02),
        ("All depreciation", "full wear & tear\nRogers books", 4.90),
    ]
    for name, sub, ry in row_labels_7:
        add_box(s7, 0.66, ry, 1.58, 0.26, name, size=12.5, bold=True, color=INK, align=PP_ALIGN.RIGHT)
        add_box(s7, 0.66, ry + 0.25, 1.58, 0.44, sub, size=12, color=INK_MUTED, align=PP_ALIGN.RIGHT)

    xy7 = XyChartData()
    # Series 0, 1, 2: Range bars for Planned (y=3), Outage-adj (y=2), Full dep (y=1)
    r7_p = xy7.add_series("Planned range")
    r7_p.add_data_point(ret_telus, 3.0)
    r7_p.add_data_point(ret_bce, 3.0)
    r7_o = xy7.add_series("Outage range")
    r7_o.add_data_point(ret_out_telus, 2.0)
    r7_o.add_data_point(ret_out_bce, 2.0)
    r7_f = xy7.add_series("Full range")
    r7_f.add_data_point(ret_full_telus, 1.0)
    r7_f.add_data_point(ret_full_bce, 1.0)
    # Series 3, 4: 5% and 6% cost of capital vertical dashed lines
    r7_lo = xy7.add_series("Cost of capital low")
    r7_lo.add_data_point(coc_low, 0.45)
    r7_lo.add_data_point(coc_low, 3.52)
    r7_hi = xy7.add_series("Cost of capital high")
    r7_hi.add_data_point(coc_high, 0.45)
    r7_hi.add_data_point(coc_high, 3.52)
    # Series 5: Label anchor cleanly centered above the 5%–6% band (well separated from 5.2% avg)
    r7_lbl = xy7.add_series("Cost of capital label")
    r7_lbl.add_data_point((coc_low + coc_high) / 2.0, 3.56)
    # Series 6, 7, 8: TELUS, Average, BCE markers
    s_tel7 = xy7.add_series("TELUS")
    s_tel7.add_data_point(ret_telus, 3.0)
    s_tel7.add_data_point(ret_out_telus, 2.0)
    s_tel7.add_data_point(ret_full_telus, 1.0)
    s_avg7 = xy7.add_series("Peer average")
    s_avg7.add_data_point(ret_avg, 3.0)
    s_avg7.add_data_point(ret_out_avg, 2.0)
    s_avg7.add_data_point(ret_full_avg, 1.0)
    s_bce7 = xy7.add_series("BCE")
    s_bce7.add_data_point(ret_bce, 3.0)
    s_bce7.add_data_point(ret_out_bce, 2.0)
    s_bce7.add_data_point(ret_full_bce, 1.0)

    ch7 = s7.shapes.add_chart(
        XL_CHART_TYPE.XY_SCATTER_LINES, Inches(2.30), Inches(1.96), Inches(5.96), Inches(4.28), xy7
    ).chart
    style_chart_common(ch7, show_legend=True, legend_pos=XL_LEGEND_POSITION.TOP)

    for idx in (0, 1, 2):
        ser = ch7.series[idx]
        ser.format.line.color.rgb = RANGE_GREY
        ser.format.line.width = Pt(3.5)
        ser.marker.style = XL_MARKER_STYLE.NONE

    for idx in (3, 4):
        ser = ch7.series[idx]
        ser.format.line.color.rgb = PART_INK
        ser.format.line.width = Pt(1.75)
        ser.format.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        ser.marker.style = XL_MARKER_STYLE.NONE

    ser_lbl7 = ch7.series[5]
    ser_lbl7.format.line.fill.background()
    ser_lbl7.marker.style = XL_MARKER_STYLE.NONE

    ser_tel7 = ch7.series[6]
    ser_tel7.format.line.fill.background()
    ser_tel7.marker.style = XL_MARKER_STYLE.SQUARE
    ser_tel7.marker.size = 10
    ser_tel7.marker.format.fill.solid()
    ser_tel7.marker.format.fill.fore_color.rgb = OCHRE
    ser_tel7.marker.format.line.color.rgb = OCHRE

    ser_avg7 = ch7.series[7]
    ser_avg7.format.line.fill.background()
    ser_avg7.marker.style = XL_MARKER_STYLE.DIAMOND
    ser_avg7.marker.size = 12
    ser_avg7.marker.format.fill.solid()
    ser_avg7.marker.format.fill.fore_color.rgb = SLATE_DARK
    ser_avg7.marker.format.line.color.rgb = SLATE_DARK

    ser_bce7 = ch7.series[8]
    ser_bce7.format.line.fill.background()
    ser_bce7.marker.style = XL_MARKER_STYLE.CIRCLE
    ser_bce7.marker.size = 11
    ser_bce7.marker.format.fill.solid()
    ser_bce7.marker.format.fill.fore_color.rgb = BG_PAPER
    ser_bce7.marker.format.line.color.rgb = STEEL_BLUE
    ser_bce7.marker.format.line.width = Pt(2.25)

    set_xy_custom_labels(
        ser_tel7,
        [
            (0, f"TELUS {fmt_pct(ret_telus)}", "l", OCHRE, True),
            (1, f"TELUS {fmt_pct(ret_out_telus)}", "l", OCHRE, True),
            (2, f"TELUS {fmt_pct(ret_full_telus)}", "b", OCHRE, True),
        ],
        size_pt=12,
    )
    set_xy_custom_labels(
        ser_avg7,
        [
            (0, f"{fmt_pct(ret_avg)} avg", "t", INK, True),
            (1, f"{fmt_pct(ret_out_avg)} avg", "t", INK, True),
            (2, f"{fmt_pct(ret_full_avg)} avg", "t", INK, True),
        ],
        size_pt=12,
    )
    set_xy_custom_labels(
        ser_bce7,
        [
            (0, f"BCE {fmt_pct(ret_bce)}", "r", STEEL_BLUE, True),
            (1, f"BCE {fmt_pct(ret_out_bce)}", "b", STEEL_BLUE, True),
            (2, f"BCE {fmt_pct(ret_full_bce)}", "b", STEEL_BLUE, True),
        ],
        size_pt=12,
    )
    set_xy_custom_labels(
        ser_lbl7,
        [(0, f"{fmt_pct(coc_low, 0)}–{fmt_pct(coc_high, 0)} cost of capital", "t", PART_INK, True)],
        size_pt=12,
    )

    legend_el7 = ch7.legend._element
    for hide_idx in (0, 1, 2, 3, 4, 5):
        le = etree.SubElement(legend_el7, qn("c:legendEntry"))
        etree.SubElement(le, qn("c:idx")).set("val", str(hide_idx))
        etree.SubElement(le, qn("c:delete")).set("val", "1")

    quiet_axis(ch7.category_axis, font_size=12, grid=True)
    ch7.category_axis.minimum_scale = 0.0
    ch7.category_axis.maximum_scale = 0.080
    ch7.category_axis.major_unit = 0.01
    ch7.category_axis.tick_labels.number_format = "0%"
    quiet_axis(ch7.value_axis, font_size=12, grid=False, visible=False)
    ch7.value_axis.minimum_scale = 0.35
    ch7.value_axis.maximum_scale = 4.15
    ch7.value_axis.major_unit = 1.0

    add_box(
        s7, 0.80, 6.30, 7.35, 0.46,
        f"Rogers' return on all its capital: {fmt_pct(roic[2022])} in 2022, {fmt_pct(roic[2023])} in 2023, {fmt_pct(roic[2024])} in 2024 and {fmt_pct(roic[2025])} in 2025. "
        "The deal isn't the only reason it moved: Rogers took in MLSE in 2025.",
        size=12, color=INK_MUTED,
    )

    # Right: Paired return readout (planned + outage-adjusted together with full depreciation)
    add_panel(s7, 8.65, 1.48, 4.13, 2.66, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(s7, 8.90, 1.62, 3.63, 0.28, "Main measure (old depreciation)", size=13, bold=True, color=INK_MUTED)
    add_box(s7, 8.90, 1.94, 3.63, 0.54, f"{fmt_pct(ret_avg)}  ({fmt_pct(ret_out_avg)} ex-outage)", size=22, bold=True, color=INK)
    add_box(
        s7,
        8.90,
        2.54,
        3.63,
        1.48,
        f"{fmt_pct(ret_telus)} (TELUS) to {fmt_pct(ret_bce)} (BCE). Only just inside the {fmt_pct(coc_low, 0)}–{fmt_pct(coc_high, 0)} Shaw's bank CIBC estimated in 2021. "
        f"Without the July 2022 outage credits, {fmt_pct(ret_out_avg)} ({fmt_pct(ret_out_telus)} to {fmt_pct(ret_out_bce)}). "
        f"Our 2021-basis model gave {fmt_pct(model_ret_2024)}, with all of Shaw's wireless business.",
        size=12,
        color=INK,
    )

    add_panel(s7, 8.65, 4.30, 4.13, 2.56, fill=MISS_BG, border=RULE, border_pt=1.0)
    add_box(s7, 8.90, 4.44, 3.63, 0.28, "All depreciation booked on Shaw", size=13, bold=True, color=MISS_INK)
    add_box(s7, 8.90, 4.70, 3.63, 0.54, f"{fmt_pct(ret_full_avg)} in 2024", size=28, bold=True, color=MISS_INK)
    add_box(
        s7,
        8.90,
        5.24,
        3.63,
        1.56,
        f"{fmt_pct(ret_full_telus)} (TELUS) to {fmt_pct(ret_full_bce)} (BCE), below the cost of capital with both. Takes off {fmt_m(fair_val_dep)} more depreciation and amortization. "
        f"We added this view and the {fmt_pct(ret_out_avg)} one after seeing the results, so neither is used for a verdict.",
        size=12,
        color=INK,
    )

    add_footer(
        s7,
        "Source: Deal Receipt workbook (Receipt!deal_return, deal_return_outage, deal_return_full_depreciation, extra_profit, shaw_depreciation, cost_of_capital_low/high, model_return_on_deal; Forecast!actual_return_on_capital).",
        7,
    )
    add_notes(
        s7,
        f"Was the {fmt_b(price_paid)} price earned back? We always show both depreciation views together, plus the outage adjustment. "
        f"On our main measure, using Shaw's historical depreciation of {fmt_m(shaw_dep_old)}, the deal earned {fmt_pct(ret_avg)} in 2024, ranging from {fmt_pct(ret_telus)} with TELUS to {fmt_pct(ret_bce)} with BCE. "
        f"That average sits only just inside the {fmt_pct(coc_low, 0)} to {fmt_pct(coc_high, 0)} cost of capital. Once Rogers' July 2022 outage credits are added back to the 2022 base, that return falls to {fmt_pct(ret_out_avg)}, below 5%. "
        f"Counting all depreciation Rogers books on Shaw's assets — adding {fmt_m(fair_val_dep)} — cuts the 2024 return to {fmt_pct(ret_full_avg)}, ranging from {fmt_pct(ret_full_telus)} with TELUS to {fmt_pct(ret_full_bce)} with BCE. "
        f"That sits below the {fmt_pct(coc_low, 0)} to {fmt_pct(coc_high, 0)} cost of capital under both peers. "
        f"Rogers' after-tax return on all its capital went from {fmt_pct(roic[2022])} in 2022 to {fmt_pct(roic[2024])} in 2024 and {fmt_pct(roic[2025])} in 2025. The deal isn't the only reason it moved: Rogers took in MLSE in 2025.",
        "Forecast!actual_return_on_capital, Receipt!deal_return, Receipt!deal_return_outage, Receipt!deal_return_full_depreciation, Receipt!extra_profit, "
        "Receipt!shaw_depreciation, Receipt!price, Receipt!cost_of_capital_low, Receipt!cost_of_capital_high, "
        "Receipt!borrowing_rate_2024, Receipt!model_return_on_deal, Results!Rogers.shaw_fair_value_depreciation.FY2024.RCI_AR24.",
    )

    # =========================================================================
    # SLIDE 8: BUSINESS CLOSE TO FORECAST; FINANCING DIDN'T (No unsupported blame)
    # =========================================================================
    s8 = prs.slides.add_slide(blank)
    set_bg(s8, BG_COUNTER)
    t8 = (
        f"Adjusted EBITDA was {fmt_pct(abs(ebitda_diff))} below our forecast, and net income {fmt_pct(abs(ni_diff), 0)} below"
    )
    add_title(s8, t8)

    # Left panel: Operations (without Shaw wireless)
    add_panel(s8, 0.55, 1.48, 5.95, 4.38, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(s8, 0.78, 1.62, 5.50, 0.28, "Operations (forecast ex-wireless vs. 2024 actual, CAD)", size=13, bold=True, color=INK_MUTED)

    cd8_l = CategoryChartData()
    cd8_l.categories = [f"Revenue\n({fmt_pct(rev_diff, 1, sign=True)})", f"Adjusted EBITDA\n({fmt_pct(ebitda_diff, 1, sign=True)})"]
    cd8_l.add_series("Forecast (ex-wireless)", [rev_fc / 1000.0, ebitda_fc / 1000.0])
    cd8_l.add_series("2024 actual", [rev_act / 1000.0, ebitda_act / 1000.0])

    ch8_l = s8.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.72), Inches(1.96), Inches(5.60), Inches(3.20), cd8_l
    ).chart
    style_chart_common(ch8_l, show_legend=True, legend_pos=XL_LEGEND_POSITION.TOP)
    ch8_l.plots[0].gap_width = 90
    for idx, col in enumerate((RULE_STRONG, SLATE_DARK)):
        ser = ch8_l.series[idx]
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = col
        ser.has_data_labels = True
        ser.data_labels.show_value = True
        ser.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
        ser.data_labels.number_format = "$#,##0.00\"B\""
        ser.data_labels.font.name = FONT
        ser.data_labels.font.size = Pt(12)
        ser.data_labels.font.bold = True
        ser.data_labels.font.color.rgb = INK
    quiet_axis(ch8_l.category_axis, font_size=12, grid=False)
    quiet_axis(ch8_l.value_axis, font_size=12, grid=True)
    ch8_l.value_axis.minimum_scale = 0.0
    ch8_l.value_axis.maximum_scale = 25.0
    ch8_l.value_axis.major_unit = 5.0
    ch8_l.value_axis.tick_labels.number_format = "$#,##0\"B\""

    add_panel(s8, 0.78, 5.24, 5.48, 0.48, fill=BG_PAPER_ALT, border=None, rounded=True)
    add_box(
        s8,
        0.92,
        5.24,
        5.20,
        0.48,
        f"EBITDA margin: {fmt_pct(margin_fc)} expected → {fmt_pct(margin_act)} actual ({(margin_act - margin_fc) * 100:+.1f} pp)",
        size=12,
        bold=True,
        color=INK,
        anchor=MSO_ANCHOR.MIDDLE,
    )

    # Right panel: Financing & bottom line
    add_panel(s8, 6.83, 1.48, 5.95, 4.38, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(s8, 7.06, 1.62, 5.50, 0.28, "Financing and bottom line (forecast vs. 2024 actual, CAD)", size=13, bold=True, color=INK_MUTED)

    cd8_r = CategoryChartData()
    cd8_r.categories = [f"Finance costs\n(+{fmt_m(fin_diff_m)})", f"Net income\n(-{fmt_m(ni_diff_m)})"]
    cd8_r.add_series("Forecast", [fin_fc / 1000.0, ni_fc / 1000.0])
    cd8_r.add_series("2024 actual", [fin_act / 1000.0, ni_act / 1000.0])

    ch8_r = s8.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(7.00), Inches(1.96), Inches(5.60), Inches(3.20), cd8_r
    ).chart
    style_chart_common(ch8_r, show_legend=True, legend_pos=XL_LEGEND_POSITION.TOP)
    ch8_r.plots[0].gap_width = 90
    for idx, col in enumerate((RULE_STRONG, MISS_INK)):
        ser = ch8_r.series[idx]
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = col
        ser.has_data_labels = True
        ser.data_labels.show_value = True
        ser.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
        ser.data_labels.number_format = "$#,##0.00\"B\""
        ser.data_labels.font.name = FONT
        ser.data_labels.font.size = Pt(12)
        ser.data_labels.font.bold = True
        ser.data_labels.font.color.rgb = INK
    quiet_axis(ch8_r.category_axis, font_size=12, grid=False)
    quiet_axis(ch8_r.value_axis, font_size=12, grid=True)
    ch8_r.value_axis.minimum_scale = 0.0
    ch8_r.value_axis.maximum_scale = 4.0
    ch8_r.value_axis.major_unit = 1.0
    ch8_r.value_axis.tick_labels.number_format = "$#,##0\"B\""

    add_panel(s8, 7.06, 5.24, 5.48, 0.48, fill=MISS_BG, border=None, rounded=True)
    add_box(
        s8,
        7.18,
        5.24,
        5.24,
        0.48,
        f"EPS: Rep. {fmt_cad(eps_fc)} → {fmt_cad(eps_act)} ({fmt_pct(eps_diff, 0)})  |  Adj. {fmt_cad(eps_adj_fc)} → {fmt_cad(eps_adj_24)} ({fmt_pct(eps_adj_diff, 0)})",
        size=12,
        bold=True,
        color=MISS_INK,
        anchor=MSO_ANCHOR.MIDDLE,
    )

    # Bottom timing & rate note (strictly factual, no unsupported causal claims)
    add_panel(s8, 0.55, 5.98, 12.23, 0.92, fill=BG_PAPER_ALT, border=RULE, border_pt=1.0)
    tn8 = add_box(s8, 0.78, 6.07, 11.77, 0.74)
    add_paragraphs(
        tn8.text_frame,
        [
            (
                "What differs: ",
                (
                    f"Our forecast assumed a closing at the start of 2022, not {closing_got}, and deal debt at {fmt_pct(model_debt_rate)} (Rogers paid {fmt_pct(borrow_2024, 2)} on average in 2024). "
                    "Its finance costs, net income and debt ratio still include Shaw's wireless business. "
                    f"Actual net income is after {fmt_m(restructuring)} of restructuring and other costs; the forecast has none. Operating costs were {fmt_pct(cost_diff)} over, capital spending {fmt_pct(capex_diff, 0)} over. Debt was {fmt_x(lev_act_24)} adjusted EBITDA, against {fmt_x(lev_fc_24)}."
                ),
                12,
                INK,
            )
        ],
        space_after=0,
    )

    add_footer(
        s8,
        "Source: Deal Receipt workbook (Forecast!revenue, ebitda, margin, finance_costs, net_income, eps, eps_adjusted, leverage; Receipt!borrowing_rate_2024, closing; Sensitivity!rate_base).",
        8,
    )
    add_notes(
        s8,
        f"Comparing our frozen forecast against 2024 actuals shows a small gap in operating profit and a large one in net income. "
        f"After taking Shaw's wireless segment out of the forecast, revenue and EBITDA came in close to it: revenue was {fmt_b(rev_act, 2)} against {fmt_b(rev_fc, 2)} expected, up {fmt_pct(rev_diff)}; "
        f"adjusted EBITDA was {fmt_b(ebitda_act, 2)} against {fmt_b(ebitda_fc, 2)}, down {fmt_pct(abs(ebitda_diff))}; "
        f"and margin was {fmt_pct(margin_act)} versus {fmt_pct(margin_fc)}. "
        f"Below the operating line, finance costs were {fmt_m(fin_diff_m)} ({fmt_pct(fin_diff, 0)}) over forecast at {fmt_b(fin_act, 2)}, while net income was {fmt_m(ni_diff_m)} ({fmt_pct(abs(ni_diff), 0)}) under forecast at {fmt_b(ni_act, 2)}. "
        f"Reported EPS was {fmt_cad(eps_act)} versus {fmt_cad(eps_fc)} forecast, and adjusted EPS was {fmt_cad(eps_adj_24)} versus {fmt_cad(eps_adj_fc)}. "
        f"Note the timing and rate differences: our forecast assumed a closing at the start of 2022 instead of {closing_got}, priced deal debt at {fmt_pct(model_debt_rate)} versus Rogers' {fmt_pct(borrow_2024, 2)} average borrowing rate in 2024, and includes Shaw wireless below EBITDA.",
        "Forecast!revenue, Forecast!ebitda, Forecast!margin, Forecast!finance_costs, Forecast!net_income, "
        "Forecast!eps, Forecast!eps_adjusted, Forecast!leverage, Receipt!borrowing_rate_2024, Receipt!closing, Sensitivity!rate_base.",
    )

    # =========================================================================
    # SLIDE 9: SENSITIVITY & MAIN RISKS (Sheet Sensitivity directly)
    # =========================================================================
    s9 = prs.slides.add_slide(blank)
    set_bg(s9, BG_COUNTER)
    t9 = (
        f"Only {above_offer} of {len(usable)} usable cases put Shaw's standalone value "
        f"above the {fmt_cad(offer_price)} offer"
    )
    add_title(s9, t9)

    add_panel(s9, 0.55, 1.48, 7.60, 5.38, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(
        s9,
        0.78,
        1.64,
        7.14,
        0.28,
        f"Shaw standalone value per share (CAD, DCF growth method vs. {fmt_cad(offer_price)} offer)",
        size=13,
        bold=True,
        color=INK_MUTED,
    )
    add_box(
        s9,
        2.10,
        1.98,
        5.82,
        0.26,
        "Terminal growth rate after 2027 →",
        size=12,
        bold=True,
        color=INK_MUTED,
        align=PP_ALIGN.CENTER,
    )

    tbl9 = s9.shapes.add_table(6, 6, Inches(0.78), Inches(2.28), Inches(7.14), Inches(3.60)).table
    tbl9.columns[0].width = Inches(1.44)
    for c_i in range(1, 6):
        tbl9.columns[c_i].width = Inches(1.14)

    style_cell(tbl9.cell(0, 0), "WACC ↓", size=12, bold=True, color=INK_MUTED, bg=BG_PAPER_ALT, align=PP_ALIGN.CENTER)
    set_cell_borders(tbl9.cell(0, 0), bottom="171C22", width_pt=1.25)
    for c_i, g_rate in enumerate(sens["growth_levels"], start=1):
        style_cell(tbl9.cell(0, c_i), fmt_pct(g_rate, 1), size=12, bold=True, color=INK, bg=BG_PAPER_ALT, align=PP_ALIGN.CENTER)
        set_cell_borders(tbl9.cell(0, c_i), bottom="171C22", width_pt=1.25)

    for r_i, (w_rate, row_vals) in enumerate(zip(sens["wacc_levels"], sens["shaw_grid"]), start=1):
        is_base_r = r_i == 3
        style_cell(
            tbl9.cell(r_i, 0),
            f"{fmt_pct(w_rate, 1)}" + (" (base)" if is_base_r else ""),
            size=12,
            bold=is_base_r,
            color=INK,
            bg=BG_PAPER_ALT,
            align=PP_ALIGN.CENTER,
        )
        set_cell_borders(tbl9.cell(r_i, 0), bottom="C6CFD9")
        for c_i, val in enumerate(row_vals, start=1):
            is_base = is_base_r and c_i == 3
            too_close = w_rate - sens["growth_levels"][c_i - 1] < 0.03
            if is_base:
                bg_c, fg_c = SLATE_DARK, WHITE
            elif too_close:
                bg_c, fg_c = BG_COUNTER, INK_MUTED
            elif val >= offer_price:
                bg_c, fg_c = MET_BG, MET_INK
            else:
                bg_c, fg_c = BG_PAPER, INK
            label = fmt_cad(val) + ("*" if too_close else "")
            style_cell(tbl9.cell(r_i, c_i), label, size=12, bold=(is_base or (val >= offer_price and not too_close)), color=fg_c, bg=bg_c, align=PP_ALIGN.CENTER)
            set_cell_borders(tbl9.cell(r_i, c_i), bottom="C6CFD9")

    add_box(
        s9,
        0.78,
        6.02,
        7.14,
        0.74,
        f"Green: at or above the offer. Dark: base case (multiple method {fmt_cad(dcf_mult)}).\n"
        "* Not meaningful: cost of capital and growth are less than 3 points apart.",
        size=12,
        color=INK_MUTED,
    )

    # Right: Main risks panel
    add_panel(s9, 8.40, 1.48, 4.38, 5.38, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(s9, 8.65, 1.64, 3.88, 0.28, "What the grid says", size=13, bold=True, color=INK_MUTED)

    r9 = add_box(s9, 8.65, 2.04, 3.88, 4.66)
    add_paragraphs(
        r9.text_frame,
        [
            (
                "Our base case: ",
                f"Shaw was worth {fmt_cad(dcf_base)} a share on its own, or {fmt_cad(dcf_mult)} on the multiple method. Rogers offered {fmt_cad(offer_price)}.",
                13,
                INK,
            ),
            (
                "What it would take: ",
                f"In all {above_offer} cases above the offer, capital is cheaper or growth is faster than in our base case.",
                13,
                INK,
            ),
            (
                "So: ",
                "Rogers had to find the rest of the price in savings from joining the two companies.",
                13,
                INK,
            ),
        ],
        space_after=10,
        bullet=True,
    )

    add_footer(
        s9,
        "Source: Deal Receipt workbook (Sensitivity!B17:H23; Deal!offer_price; DCF!value_per_share, value_per_share_multiple, wacc).",
        9,
    )
    add_notes(
        s9,
        f"This sensitivity grid shows how exposed the valuation was to small changes in assumptions. "
        f"Of 25 combinations of cost of capital and growth, {25 - len(usable)} have less than three points between the two rates, and the workbook says such values aren't meaningful. "
        f"In the other {len(usable)}, Shaw's standalone value is above Rogers' {fmt_cad(offer_price)} offer in only {above_offer}. "
        f"At the {fmt_pct(wacc_base)} base cost of capital and {fmt_pct(sens['growth_levels'][2])} growth, Shaw standalone was worth {fmt_cad(dcf_base)} a share, or {fmt_cad(dcf_mult)} on the exit-multiple method. "
        f"If asked about risks to the whole deal: raising the cost of capital to {fmt_pct(coc_high, 0)} cuts net value nearly in half to {fmt_b(sens['range_high']['net_growth'])} and lifts break-even savings to {fmt_m(sens['range_high']['syn_growth'])} a year; "
        f"borrowing at Rogers' {fmt_pct(sens['rate_rogers']['rate'])} rate instead of {fmt_pct(sens['rate_base']['rate'])} flips no-synergy EPS from {fmt_pct(sens['rate_base']['no_syn'], 1, sign=True)} to {fmt_pct(sens['rate_rogers']['no_syn'], 1, sign=True)}; "
        f"half the synergies cuts net value to {fmt_b(nv_half_g)}; and the combined bad case loses {fmt_b(abs(nv_bad_g))}.",
        "Sensitivity!shaw_value_1..5 (B17:H23), Sensitivity!range_base, Sensitivity!range_high, "
        "Sensitivity!rate_base, Sensitivity!rate_rogers, Deal!offer_price, DCF!value_per_share, "
        "DCF!value_per_share_multiple, DCF!wacc, Scenarios!2, Scenarios!3, Scenarios!7.",
    )

    # =========================================================================
    # SLIDE 10: WHAT TO DEMAND NEXT TIME, AND WHAT CAN'T BE KNOWN
    # =========================================================================
    s10 = prs.slides.add_slide(blank)
    set_bg(s10, BG_COUNTER)
    t10 = "Before the next large merger, ask for four things"
    add_title(s10, t10)

    add_panel(s10, 0.55, 1.48, 7.65, 5.38, fill=BG_PAPER, border=RULE, border_pt=1.0)
    add_box(s10, 0.80, 1.64, 7.15, 0.28, "Each one comes from a finding about Rogers and Shaw", size=13, bold=True, color=INK_MUTED)

    demands = [
        (
            "1",
            "Fix a pre-signing savings baseline and report against it every year",
            f"Rogers reported {fmt_b(syn_got)}, but filings lack a synergy line, and our tests give {fmt_m(sav_min)} to {fmt_m(sav_max)}, depending on the rival and the test.",
        ),
        (
            "2",
            "Name the no-deal peer yardstick up front",
            f"Without peers, cost savings looked like {fmt_m(cost_nopeer)}. TELUS's costs grew {fmt_pct(peer_cost_telus)}, partly from buying LifeWorks, showing why peers need scrutiny.",
        ),
        (
            "3",
            "Require deal returns after all depreciation on what is bought",
            f"Leaving out {fmt_m(fair_val_dep)} of depreciation and amortization lifts the 2024 return from {fmt_pct(ret_full_avg)} ({fmt_pct(ret_full_telus)} to {fmt_pct(ret_full_bce)}) to {fmt_pct(ret_avg)} ({fmt_pct(ret_telus)} to {fmt_pct(ret_bce)}), and adjusted EPS from {fmt_cad(eps_adj_dep_24)} to {fmt_cad(eps_adj_24)}.",
        ),
        (
            "4",
            "Ask that the price still works at half the promised savings",
            f"In our model this deal passed at half the savings ({fmt_b(nv_half_g, sign=True)} to {fmt_b(nv_half_m, sign=True)}), but only before the {fmt_b(invest)} of promised investment. At a {fmt_pct(coc_high, 0)} cost of capital it needed up to {fmt_m(sens['range_high']['syn_growth'])} a year.",
        ),
    ]

    for i, (num, head, finding) in enumerate(demands):
        ry = 2.06 + i * 1.16
        badge = s10.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.80), Inches(ry + 0.04), Inches(0.38), Inches(0.38))
        badge.fill.solid()
        badge.fill.fore_color.rgb = SLATE_DARK
        badge.line.fill.background()
        badge.shadow.inherit = False
        btf = badge.text_frame
        btf.vertical_anchor = MSO_ANCHOR.MIDDLE
        bp = btf.paragraphs[0]
        bp.alignment = PP_ALIGN.CENTER
        br = bp.add_run()
        br.text = num
        br.font.name = FONT
        br.font.size = Pt(13)
        br.font.bold = True
        br.font.color.rgb = WHITE

        add_box(s10, 1.32, ry, 6.62, 0.30, head, size=13.5, bold=True, color=INK)
        add_box(s10, 1.32, ry + 0.32, 6.62, 0.68, finding, size=12, color=INK_MUTED)

    add_panel(s10, 8.45, 1.48, 4.33, 5.38, fill=BG_PAPER_ALT, border=RULE, border_pt=1.0)
    add_box(s10, 8.70, 1.64, 3.83, 0.28, "What can't be known", size=13, bold=True, color=INK_MUTED)

    lim10 = add_box(s10, 8.70, 2.02, 3.83, 2.94)
    add_paragraphs(
        lim10.text_frame,
        [
            ("One deal, two peers, no experiment: ", "We can say what the accounts show, not prove what Rogers would have earned alone.", 12.5, INK),
            ("Peers moved differently: ", "TELUS's costs grew partly from buying LifeWorks in 2022; BCE's fell. That widens the cost-test range.", 12.5, INK),
            ("Hidden savings or customer cost: ", "Real cost cuts can be masked by inflation or new spending, and filings cannot show whether customers paid via higher bills or weaker service.", 12.5, INK),
        ],
        space_after=9,
        bullet=True,
    )

    add_panel(s10, 8.70, 5.10, 3.83, 1.56, fill=BG_PAPER, border=RULE, border_pt=0.75)
    add_box(s10, 8.86, 5.20, 3.51, 0.26, "How to check this work", size=12.5, bold=True, color=STEEL_BLUE)
    add_box(
        s10,
        8.86,
        5.50,
        3.51,
        1.08,
        "github.com/vtalla-hq/deal-receipt\nAll amounts in CAD. Not investment advice. Not connected to Rogers or Shaw. Claude Code agents did most of the work.",
        size=12,
        color=INK_MUTED,
    )

    add_footer(
        s10,
        "Source: docs/RECEIPT_PLAN.md (section 6); Receipt!cost_test, margin_test, deal_return, deal_return_full_depreciation, eps_adjusted_with_depreciation; Scenarios!2,3; Sensitivity!range_high.",
        10,
    )
    add_notes(
        s10,
        f"To close, here are four things a deal committee should ask for before signing the next large merger, each drawn from Rogers and Shaw. "
        f"First, fix a pre-signing savings baseline and report against it every year: Rogers reported {fmt_b(syn_got)}, while our tests on the filings give {fmt_m(sav_min)} to {fmt_m(sav_max)} depending on the rival and test ({fmt_m(margin_avg)} to {fmt_m(cost_avg)} on average, and {fmt_m(cost_bce)} on costs versus BCE). "
        f"Second, name the no-deal peer yardstick up front so peer shocks like TELUS's LifeWorks purchase are examined openly. "
        f"Third, require deal returns after all depreciation on acquired assets: leaving out {fmt_m(fair_val_dep)} lifts 2024 return from {fmt_pct(ret_full_avg)} ({fmt_pct(ret_full_telus)} to {fmt_pct(ret_full_bce)}) to {fmt_pct(ret_avg)} ({fmt_pct(ret_telus)} to {fmt_pct(ret_bce)}) and adjusted EPS from {fmt_cad(eps_adj_dep_24)} to {fmt_cad(eps_adj_24)}. "
        f"Fourth, ask that the price still works at half the promised synergies. In our model this deal did, by {fmt_b(nv_half_g)} to {fmt_b(nv_half_m)}, but only before the {fmt_b(invest)} of investment Rogers also promised. "
        f"Finally, keep three limits in view: one deal and two peers is not an experiment. Everything can be checked at github.com/vtalla-hq/deal-receipt.",
        "Receipt!cost_test, Receipt!margin_test, Receipt!deal_return, Receipt!deal_return_full_depreciation, "
        "Receipt!eps_adjusted_with_depreciation, Forecast!actual_eps_adjusted, "
        "Results!Rogers.shaw_fair_value_depreciation.FY2024.RCI_AR24, Scenarios!2, Scenarios!3, Sensitivity!range_high.",
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    return prs


if __name__ == "__main__":
    build_deck()
    print(f"Wrote {OUTPUT}")
