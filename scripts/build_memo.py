"""Build a two-page plain-English Word memo (deck/memo.docx) from model/final/deal_receipt.xlsx."""

from __future__ import annotations

import io
import sys
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import docx
import matplotlib
import matplotlib.pyplot as plt
import openpyxl
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

matplotlib.use("Agg")

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
import figures

WORKBOOK = ROOT / "model" / "final" / "deal_receipt.xlsx"
OUTPUT = ROOT / "deck" / "memo.docx"

FONT = "Segoe UI"

# Site palette (cool grey, white paper, dark ink; no Rogers/Shaw brand imitation)
HEX_INK = "171C22"
HEX_MUTED = "475261"
HEX_RULE = "C6CFD9"
HEX_PAPER_ALT = "F2F5F8"
HEX_MET_BG = "E5F3EB"
HEX_MISS_BG = "F8E9F0"
HEX_PART_BG = "FAF0D7"

RGB_INK = RGBColor(0x17, 0x1C, 0x22)
RGB_MUTED = RGBColor(0x47, 0x52, 0x61)
RGB_SLATE = RGBColor(0x1F, 0x36, 0x54)
RGB_BLUE = RGBColor(0x1D, 0x4B, 0x7A)
RGB_MET = RGBColor(0x13, 0x54, 0x2F)
RGB_MISS = RGBColor(0x7D, 0x1B, 0x44)
RGB_PART = RGBColor(0x69, 0x42, 0x05)


def r_dec(val: float, places: int = 0) -> Decimal:
    q = Decimal(1) if places == 0 else Decimal(f"1e-{places}")
    return Decimal(str(float(val))).quantize(q, rounding=ROUND_HALF_UP)


def fmt_m(val: float) -> str:
    d = r_dec(val, 0)
    return f"${abs(d):,} million"


def fmt_m_short(val: float) -> str:
    d = r_dec(val, 0)
    return f"${abs(d):,}M"


def fmt_b(val: float, places: int = 1) -> str:
    d = r_dec(val / 1000.0, places)
    return f"${abs(d):,.{places}f} billion"


def fmt_pct(val: float, places: int = 1, sign: bool = False) -> str:
    d = r_dec(val * 100.0, places)
    prefix = "+" if sign and d > 0 else ("-" if d < 0 else "")
    return f"{prefix}{abs(d):.{places}f}%"


def fmt_cad(val: float, places: int = 2) -> str:
    d = r_dec(val, places)
    return f"${abs(d):,.{places}f}"


def fmt_x(val: float, places: int = 1) -> str:
    return f"{r_dec(val, places):.{places}f}x"


def load_model_debt_rate(path: Path) -> float:
    wb = openpyxl.load_workbook(path, data_only=True)
    for row in wb["Sensitivity"].iter_rows(values_only=True):
        if row and row[0] == "rate_base":
            return float(row[1])
    raise KeyError("Sensitivity!rate_base not found")


def set_cell_style(
    cell,
    fill_hex: str,
    top: str | None = None,
    bottom: str | None = HEX_RULE,
    sz: str = "6",
    top_pad: int = 44,
    bottom_pad: int = 44,
    left_pad: int = 75,
    right_pad: int = 75,
) -> None:
    """Apply OOXML-ordered cell properties: tcBorders -> shd -> tcMar (before vAlign)."""
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("w:tcBorders", "w:shd", "w:tcMar"):
        existing = tcPr.find(qn(tag))
        if existing is not None:
            tcPr.remove(existing)

    borders = OxmlElement("w:tcBorders")
    for side, col in (("top", top), ("left", None), ("bottom", bottom), ("right", None)):
        el = OxmlElement(f"w:{side}")
        if col is None:
            el.set(qn("w:val"), "none")
        else:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), sz)
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), col)
        borders.append(el)

    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)

    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top_pad), ("left", left_pad), ("bottom", bottom_pad), ("right", right_pad)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)

    valign = tcPr.find(qn("w:vAlign"))
    if valign is not None:
        idx = list(tcPr).index(valign)
        tcPr.insert(idx, borders)
        tcPr.insert(idx + 1, shd)
        tcPr.insert(idx + 2, tcMar)
    else:
        tcPr.append(borders)
        tcPr.append(shd)
        tcPr.append(tcMar)


def set_para_shading_and_border(p, fill_hex: str, border_hex: str = HEX_RULE) -> None:
    """Apply OOXML-ordered paragraph border + shading (pBdr -> shd -> spacing)."""
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    for side in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "6")
        b.set(qn("w:space"), "6")
        b.set(qn("w:color"), border_hex)
        pBdr.append(b)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    pPr.insert(0, shd)
    pPr.insert(0, pBdr)


def add_run(p, text: str, size: float = 9.5, bold: bool = False, italic: bool = False, color: RGBColor = RGB_INK):
    r = p.add_run(text)
    r.font.name = FONT
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.italic = italic
    r.font.color.rgb = color
    return r


def add_heading(doc, text: str, space_before: float = 7, space_after: float = 2.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.keep_with_next = True
    add_run(p, text, size=11, bold=True, color=RGB_SLATE)


def add_body(
    doc,
    parts: list[tuple[str, bool, RGBColor | None]],
    space_after: float = 4.0,
    size: float = 9.4,
    line_spacing: float = 1.15,
):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    for text, bold, col in parts:
        add_run(p, text, size=size, bold=bold, color=(col or RGB_INK))
    return p


def render_combined_chart(
    cost_bce: float,
    cost_avg: float,
    cost_telus: float,
    cost_nopeer: float,
    margin_bce: float,
    margin_avg: float,
    margin_telus: float,
    syn_got: float,
    ret_telus: float,
    ret_avg: float,
    ret_bce: float,
    ret_out_telus: float,
    ret_out_avg: float,
    ret_out_bce: float,
    ret_full_telus: float,
    ret_full_avg: float,
    ret_full_bce: float,
    coc_low: float,
    coc_high: float,
    price_paid: float,
) -> bytes:
    """Create one crisp two-panel PNG figure with zero label-line collisions."""
    plt.rcParams["font.sans-serif"] = ["Segoe UI", "DejaVu Sans", "Arial"]
    plt.rcParams["axes.edgecolor"] = "#8F9CAE"
    plt.rcParams["axes.linewidth"] = 0.8

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.0, 2.55), dpi=300)
    fig.patch.set_facecolor("#FAFBFC")

    # --- Panel A: 2024 Savings Tests ---
    ax1.set_facecolor("#FAFBFC")
    ax1.plot([syn_got, syn_got], [-0.45, 2.48], color="#694205", linestyle="--", linewidth=1.3, zorder=1)
    ax1.text(
        syn_got,
        2.62,
        f"Rogers reported {fmt_m_short(syn_got)}",
        color="#694205",
        fontsize=7.3,
        fontweight="bold",
        ha="center",
        va="bottom",
    )

    ax1.plot([cost_bce, cost_telus], [2, 2], color="#6A7B92", linewidth=2.6, zorder=2)
    ax1.plot([margin_bce, margin_telus], [1, 1], color="#6A7B92", linewidth=2.6, zorder=2)

    ax1.scatter([cost_bce, margin_bce], [2, 1], s=42, facecolors="#FAFBFC", edgecolors="#1D4B7A", linewidths=1.6, zorder=4, label="BCE")
    ax1.scatter([cost_avg, margin_avg], [2, 1], s=46, marker="D", color="#1F3654", zorder=5, label="Average")
    ax1.scatter([cost_telus, margin_telus], [2, 1], s=40, marker="s", color="#694205", zorder=4, label="TELUS")
    ax1.scatter([cost_nopeer], [0], s=44, marker="^", color="#475261", zorder=4, label="No peer")

    # Non-overlapping labels (TELUS 1,242 cleanly right of 1,000 dashed line; avg cleanly left of 1,000)
    ax1.text(cost_avg, 2.18, f"{fmt_m_short(cost_avg)} avg", color="#171C22", fontsize=7.4, fontweight="bold", ha="center")
    ax1.text(cost_bce, 1.66, f"BCE {fmt_m_short(cost_bce)}", color="#1D4B7A", fontsize=7.1, fontweight="bold", ha="left")
    ax1.text(cost_telus + 10, 1.66, f"TELUS {fmt_m_short(cost_telus)}", color="#694205", fontsize=7.1, fontweight="bold", ha="center")

    ax1.text(margin_avg, 1.18, f"{fmt_m_short(margin_avg)} avg", color="#171C22", fontsize=7.4, fontweight="bold", ha="center")
    ax1.text(margin_bce - 40, 0.98, f"BCE {fmt_m_short(margin_bce)}", color="#1D4B7A", fontsize=7.1, fontweight="bold", ha="right", va="center")
    ax1.text(margin_telus + 40, 0.98, f"TELUS {fmt_m_short(margin_telus)}", color="#694205", fontsize=7.1, fontweight="bold", ha="left", va="center")

    ax1.text(cost_nopeer + 50, 0.0, f"{fmt_m_short(cost_nopeer)} (2022 flat)", color="#171C22", fontsize=7.4, fontweight="bold", ha="left", va="center")

    ax1.set_yticks([0, 1, 2])
    ax1.set_yticklabels(["No peer", "Margin test", "Cost test"], fontsize=8, fontweight="bold", color="#171C22")
    ax1.set_xlim(0, 1520)
    ax1.set_ylim(-0.48, 2.95)
    ax1.set_xticks([0, 500, 1000, 1500])
    ax1.set_xticklabels(["$0", "$500M", "$1,000M", "$1,500M"], fontsize=7.4, color="#475261")
    ax1.set_title("A. 2024 implied savings (CAD millions)", fontsize=8.6, fontweight="bold", color="#171C22", loc="left", pad=5)
    ax1.grid(axis="x", color="#DCE3EB", linewidth=0.6, zorder=0)
    for sp in ("top", "right", "left"):
        ax1.spines[sp].set_visible(False)
    ax1.tick_params(axis="y", length=0)

    # --- Panel B: 2024 Return on $24.2B Price (3 rows: Planned, No outage credits, All depreciation) ---
    ax2.set_facecolor("#FAFBFC")
    ax2.axvspan(coc_low * 100, coc_high * 100, ymin=0.0, ymax=0.84, facecolor="#FAF0D7", edgecolor="#D8B979", linewidth=0.8, zorder=1)
    ax2.text(
        (coc_low + coc_high) * 50,
        2.62,
        f"Cost of capital {fmt_pct(coc_low, 0)}–{fmt_pct(coc_high, 0)}",
        color="#694205",
        fontsize=7.3,
        fontweight="bold",
        ha="center",
        va="bottom",
    )

    rows_b = [
        (2, ret_telus * 100, ret_avg * 100, ret_bce * 100, "#171C22"),
        (1, ret_out_telus * 100, ret_out_avg * 100, ret_out_bce * 100, "#171C22"),
        (0, ret_full_telus * 100, ret_full_avg * 100, ret_full_bce * 100, "#7D1B44"),
    ]
    for y, t_v, a_v, b_v, avg_col in rows_b:
        ax2.plot([t_v, b_v], [y, y], color="#6A7B92", linewidth=2.6, zorder=2)
        ax2.scatter([t_v], [y], s=38, marker="s", color="#694205", zorder=4)
        ax2.scatter([a_v], [y], s=44, marker="D", color="#1F3654", zorder=5)
        ax2.scatter([b_v], [y], s=40, facecolors="#FAFBFC", edgecolors="#1D4B7A", linewidths=1.6, zorder=4)
        ax2.text(a_v, y + 0.17, f"{a_v:.1f}% avg", color=avg_col, fontsize=7.3, fontweight="bold", ha="center")
        ax2.text(t_v - 0.18, y - 0.02, f"{t_v:.1f}%", color="#694205", fontsize=7.0, fontweight="bold", ha="right", va="center")
        ax2.text(b_v + 0.18, y - 0.02, f"{b_v:.1f}%", color="#1D4B7A", fontsize=7.0, fontweight="bold", ha="left", va="center")

    ax2.set_yticks([0, 1, 2])
    ax2.set_yticklabels(["All wear &\ntear booked", "No 2022\noutage", "Main\nmeasure"], fontsize=7.8, fontweight="bold", color="#171C22")
    ax2.set_xlim(0, 7.6)
    ax2.set_ylim(-0.48, 2.95)
    ax2.set_xticks([0, 2, 4, 6])
    ax2.set_xticklabels(["0%", "2%", "4%", "6%"], fontsize=7.4, color="#475261")
    ax2.set_title(f"B. 2024 return on {fmt_b(price_paid)} price", fontsize=8.6, fontweight="bold", color="#171C22", loc="left", pad=5)
    ax2.grid(axis="x", color="#DCE3EB", linewidth=0.6, zorder=0)
    for sp in ("top", "right", "left"):
        ax2.spines[sp].set_visible(False)
    ax2.tick_params(axis="y", length=0)

    handles, labels = ax1.get_legend_handles_labels()
    fig.legend(
        handles,
        labels,
        loc="lower center",
        ncol=4,
        frameon=False,
        fontsize=7.6,
        bbox_to_anchor=(0.5, -0.02),
    )

    plt.tight_layout(rect=(0.0, 0.07, 1.0, 1.0), w_pad=1.6)
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=300, facecolor=fig.get_facecolor())
    plt.close(fig)
    return buf.getvalue()


def clear_properties(doc: docx.Document) -> None:
    cp = doc.core_properties
    cp.author = ""
    cp.last_modified_by = ""
    cp.title = "Rogers-Shaw Deal Receipt Memo"
    cp.subject = "Plain-English summary of Rogers Communications buying Shaw Communications"
    cp.comments = "Not investment advice. Not connected to Rogers or Shaw."
    cp.keywords = ""
    cp.category = ""


def build_memo(workbook_path: Path = WORKBOOK, output_path: Path = OUTPUT) -> docx.Document:
    d = figures.load(workbook_path)
    model_debt_rate = load_model_debt_rate(workbook_path)

    def f(sheet: str, row: str, col: str):
        return d[sheet, row, col]

    syn_promised = float(f("Receipt", "synergies", "promised"))
    syn_got = float(f("Receipt", "synergies", "got"))
    saving_verdict = str(f("Receipt", "saving_verdict", "Average"))

    cost_bce = float(f("Receipt", "cost_test", "BCE"))
    cost_telus = float(f("Receipt", "cost_test", "TELUS"))
    cost_avg = float(f("Receipt", "cost_test", "Average"))
    cost_nopeer = float(f("Receipt", "cost_test", "No peers"))
    margin_bce = float(f("Receipt", "margin_test", "BCE"))
    margin_telus = float(f("Receipt", "margin_test", "TELUS"))
    margin_avg = float(f("Receipt", "margin_test", "Average"))
    peer_cost_telus = float(f("Peers", "cost_growth", "TELUS"))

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

    price_paid = float(f("Receipt", "price_paid", "Total"))
    fair_val_dep = abs(float(f("Results", "Rogers.shaw_fair_value_depreciation.FY2024.RCI_AR24", "Value")))

    consent_fees = abs(float(f("Results", "Rogers.consent_fees.FY2023.RCI_AR23", "Value")))
    ret_fees_avg = float(f("Receipt", "deal_return_consent_fees", "Average"))
    restructuring = abs(float(f("Results", "Rogers.restructuring.FY2024.RCI_AR24", "Value")))
    cash_payout = float(f("Results", "Rogers.dividends_paid.FY2024.RCI_AR24", "Value")) / -float(f("Results", "Rogers.free_cash_flow.FY2024.RCI_AR24", "Value"))
    outage = float(f("Results", "Rogers.outage_credits.FY2022.RCI_AR23", "Value"))

    eps_rep_22 = float(f("Forecast", "actual_eps", "FY2022"))
    eps_rep_24 = float(f("Forecast", "actual_eps", "FY2024"))
    eps_rep_23 = float(f("Forecast", "actual_eps", "FY2023"))
    eps_alone = float(f("Receipt", "eps_adjusted", "rogers_alone"))
    ret_fees_bce = float(f("Receipt", "deal_return_consent_fees", "BCE"))
    ret_fees_telus = float(f("Receipt", "deal_return_consent_fees", "TELUS"))
    lev_fc_24 = float(f("Forecast", "leverage", "forecast"))
    lev_act_24 = float(f("Forecast", "leverage", "actual"))
    eps_adj_22 = float(f("Forecast", "actual_eps_adjusted", "FY2022"))
    eps_adj_24 = float(f("Forecast", "actual_eps_adjusted", "FY2024"))
    eps_adj_dep_24 = float(f("Receipt", "eps_adjusted_with_depreciation", "figure_2024"))
    v_eps_adj = str(f("Receipt", "eps_adjusted", "verdict"))
    cfps_22 = float(f("Forecast", "actual_cash_flow_per_share", "FY2022"))
    cfps_24 = float(f("Forecast", "actual_cash_flow_per_share", "FY2024"))
    lev_prom = float(f("Receipt", "leverage", "promised"))
    lev_got = float(f("Receipt", "leverage", "got"))
    lev_3mo = float(f("Results", "Rogers.debt_leverage_ratio.2023-06-30.RCI_Q223", "Value"))
    payout_prom = float(f("Receipt", "payout", "promised"))
    payout_fcf = float(f("Forecast", "payout_free_cash_flow", "actual"))
    payout_ni = float(f("Forecast", "payout_net_income", "actual"))
    rating_got = int(f("Receipt", "rating", "got"))
    closing_got = str(f("Receipt", "closing", "got"))

    rev_fc = float(f("Forecast", "revenue", "without_wireless"))
    rev_act = float(f("Forecast", "revenue", "actual"))
    ebitda_fc = float(f("Forecast", "ebitda", "without_wireless"))
    ebitda_act = float(f("Forecast", "ebitda", "actual"))
    fin_fc = float(f("Forecast", "finance_costs", "forecast"))
    fin_act = float(f("Forecast", "finance_costs", "actual"))
    fin_diff_m = float(f("Forecast", "finance_costs", "difference"))
    fin_diff = float(f("Forecast", "finance_costs", "difference_share"))
    ni_fc = float(f("Forecast", "net_income", "forecast"))
    ni_act = float(f("Forecast", "net_income", "actual"))
    ni_diff_m = abs(float(f("Forecast", "net_income", "difference")))
    ni_diff = float(f("Forecast", "net_income", "difference_share"))

    # Assertions matching directional claims in the memo
    assert saving_verdict == "partly visible"
    assert coc_low <= ret_avg <= coc_high
    assert ret_out_avg < coc_low
    assert ret_full_avg < coc_low and ret_full_bce < coc_low and ret_full_telus < coc_low
    assert cost_bce < 200 and cost_telus > syn_promised
    assert fin_act > fin_fc and ni_act < ni_fc
    assert v_eps_adj == "met, on Rogers' own measure only"

    doc = docx.Document()
    clear_properties(doc)
    zoom = doc.settings.element.find(qn("w:zoom"))
    if zoom is not None and not zoom.get(qn("w:percent")):
        zoom.set(qn("w:percent"), "100")

    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.54)
    sec.bottom_margin = Inches(0.50)
    sec.left_margin = Inches(0.68)
    sec.right_margin = Inches(0.68)

    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(9.4)
    normal.font.color.rgb = RGB_INK

    # Masthead (sentence case, no all-caps line)
    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_before = Pt(0)
    p_meta.paragraph_format.space_after = Pt(2)
    add_run(
        p_meta,
        "Memo  ·  Rogers–Shaw deal receipt  ·  Announced March 15, 2021  ·  Closed April 3, 2023",
        size=9,
        bold=True,
        color=RGB_MUTED,
    )

    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(3)
    add_run(
        p_title,
        f"Rogers reported {fmt_b(syn_got, 0)} a year in savings from buying Shaw, "
        f"yet the {fmt_b(price_paid)} price has not clearly been earned back",
        size=14.5,
        bold=True,
        color=RGB_INK,
    )

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(6)
    add_run(
        p_sub,
        "All amounts are in Canadian dollars. Plain-English summary of 2024 filings checked against a model built from 2021 documents.",
        size=8.8,
        italic=True,
        color=RGB_MUTED,
    )

    # Answer-first summary box (short sentences, full savings range included)
    p_ans = doc.add_paragraph()
    p_ans.paragraph_format.space_before = Pt(2)
    p_ans.paragraph_format.space_after = Pt(7)
    p_ans.paragraph_format.line_spacing = 1.16
    set_para_shading_and_border(p_ans, HEX_PAPER_ALT, HEX_RULE)
    add_run(p_ans, "The short answer: ", size=9.4, bold=True, color=RGB_SLATE)
    add_run(
        p_ans,
        f"Rogers Communications bought Shaw Communications promising more than {fmt_b(syn_promised, 0)} a year in "
        "synergies (cost cuts or extra sales from combining two companies). "
        f"Rogers reported hitting {fmt_b(syn_got, 0)} a year by early 2024. "
        f"We compared its 2024 accounts with those of two rivals, BCE and TELUS. Our two tests point to {fmt_m(cost_avg)} and {fmt_m(margin_avg)} on average, but anywhere from {fmt_m(sav_min)} to {fmt_m(sav_max)} depending on the rival. "
        f"Rogers paid {fmt_b(price_paid)} after selling off Freedom Mobile, most of Shaw's wireless business. "
        f"We estimate the deal earned {fmt_pct(ret_avg)} on that price in 2024 ({fmt_pct(ret_telus)} to {fmt_pct(ret_bce)}, depending on the rival). That is only just inside the {fmt_pct(coc_low, 0)} to {fmt_pct(coc_high, 0)} "
        "cost of capital: the yearly return lenders and shareholders want on their money, as Shaw's bank CIBC estimated it in 2021. "
        f"Without the credits Rogers gave customers after its July 2022 outage, it is {fmt_pct(ret_out_avg)} ({fmt_pct(ret_out_telus)} to {fmt_pct(ret_out_bce)}). "
        f"Counting all depreciation, the yearly charge for wearing out what was bought, it drops to {fmt_pct(ret_full_avg)} ({fmt_pct(ret_full_telus)} to {fmt_pct(ret_full_bce)}), below the cost of capital under both rivals. "
        "The price has not clearly been earned back.",
        size=9.4,
        color=RGB_INK,
    )

    # Section 1: How we checked the deal
    add_heading(doc, "How we checked the deal", space_before=4, space_after=2)
    add_body(
        doc,
        [
            (
                ("We built the model in December 2026 using only documents published by March 15, 2021, and the bank opinions in Shaw's April 2021 shareholder circular. "
                "We saved the judging rules and froze the model before opening Rogers' 2023 to 2025 reports. "
                "It wasn't a blind test: we already knew that the deal had closed, that Rogers had reported $1 billion of savings, a few later debt figures, and some 2022 and 2023 results for BCE and TELUS. "
                "Changes made afterwards are listed in the repository, including four choices we had left open: what counts as debt of just over 5 times profit, which of Rogers' two debt ratios to use, what counts as higher earnings per share, and that dividends must pass on both measures. "
                "We used 2024 because it was the first full year together. "
                "Nobody can see what Rogers would have earned alone, so BCE and TELUS are our yardsticks."),
                False,
                None,
            ),
        ],
        space_after=5,
    )

    # Section 2: One compact table — Seven promises checked
    add_heading(doc, "Seven promises from March 2021, checked against filings", space_before=4, space_after=2.5)

    tbl = doc.add_table(rows=8, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    col_widths = [Inches(1.95), Inches(3.59), Inches(1.60)]
    hdr_titles = ["Promised (March 2021)", "What happened (CAD)", "Verdict"]
    for c_i, title in enumerate(hdr_titles):
        cell = tbl.cell(0, c_i)
        cell.width = col_widths[c_i]
        cell.vertical_anchor = WD_ALIGN_VERTICAL.CENTER
        set_cell_style(cell, HEX_PAPER_ALT, top=HEX_INK, bottom=HEX_INK, sz="8", top_pad=48, bottom_pad=48)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_i == 2 else WD_ALIGN_PARAGRAPH.LEFT
        add_run(p, title, size=8.5, bold=True, color=RGB_MUTED)

    rows_data = [
        (
            f"Savings above {fmt_b(syn_promised, 0)}/yr within 2 years",
            f"Rogers reported {fmt_b(syn_got, 0)}/yr by early 2024. The promise was more than that.",
            "Company says met, filings can't confirm",
            RGB_PART,
            HEX_PART_BG,
        ),
        (
            "Much higher earnings per share from the first year (2022 vs. 2024)",
            f"Reported: {fmt_cad(eps_rep_22)} to {fmt_cad(eps_rep_24)}. Adjusted by Rogers (leaving out one-offs and {fmt_m(fair_val_dep)} of Shaw asset depreciation): {fmt_cad(eps_adj_22)} to {fmt_cad(eps_adj_24)}. Counting that depreciation: about {fmt_cad(eps_adj_dep_24)}, which wouldn't pass, because we forecast {fmt_cad(eps_alone)} for Rogers alone. Reported earnings were {fmt_cad(eps_rep_23)} in 2023, the year it closed. Interest on money borrowed early for Shaw had already cut 2022 by about $0.31.",
            f"Reported: not met\nAdjusted: {v_eps_adj}",
            RGB_INK,
            HEX_PAPER_ALT,
        ),
        (
            "Much higher cash flow per share from the first year",
            f"Rose from {fmt_cad(cfps_22)} in 2022 to {fmt_cad(cfps_24)} in 2024. Rogers gave no number, so met means above both 2022 and our forecast for Rogers alone.",
            "Met",
            RGB_MET,
            HEX_MET_BG,
        ),
        (
            f"Debt just over {fmt_x(lev_prom, 0)} yearly operating profit before depreciation, at close",
            f"{fmt_x(lev_got)} in June 2023, counting a full year of Shaw. Rogers also printed {fmt_x(lev_3mo)}, counting 3 months, which wouldn't pass.",
            "Met",
            RGB_MET,
            HEX_MET_BG,
        ),
        (
            f"Dividends under {fmt_pct(payout_prom, 0)} within 24 mo.",
            f"{fmt_pct(payout_fcf)} of free cash flow and {fmt_pct(payout_ni)} of net income in 2024. Rogers didn't say 30% of what, so we needed both below it. Cash dividends alone were {fmt_pct(cash_payout, 0)} of free cash flow.",
            "Not met",
            RGB_MISS,
            HEX_MISS_BG,
        ),
        (
            "Keep investment-grade credit rating",
            f"Kept at all {rating_got} credit rating agencies.",
            "Met",
            RGB_MET,
            HEX_MET_BG,
        ),
        (
            "Close in the first half of 2022",
            f"Closed {closing_got}, nine months after the promised window.",
            "Not met",
            RGB_MISS,
            HEX_MISS_BG,
        ),
    ]

    for r_i, (prom, got, verd, v_rgb, v_bg) in enumerate(rows_data, start=1):
        is_last = r_i == len(rows_data)
        b_col = HEX_INK if is_last else HEX_RULE
        b_sz = "8" if is_last else "4"
        for c_i, (txt, bold, col, bg) in enumerate(
            [
                (prom, True, RGB_INK, "FFFFFF"),
                (got, False, RGB_INK, "FFFFFF"),
                (verd, True, v_rgb, v_bg),
            ]
        ):
            cell = tbl.cell(r_i, c_i)
            cell.width = col_widths[c_i]
            cell.vertical_anchor = WD_ALIGN_VERTICAL.CENTER
            set_cell_style(cell, bg, top=None, bottom=b_col, sz=b_sz, top_pad=42, bottom_pad=42)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.12
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_i == 2 else WD_ALIGN_PARAGRAPH.LEFT
            add_run(p, txt, size=8.4, bold=bold, color=col)

    # Natural flow (no manual page break) so Page 1 and Page 2 stay evenly filled
    add_heading(doc, "Did the savings show up, and was the price earned back?", space_before=8, space_after=2)
    add_body(
        doc,
        [
            ("Annual reports do not contain a line called synergies. ", False, None),
            (f"To test the {fmt_b(syn_got, 0)} claim, we compared Rogers' 2024 costs and ", False, None),
            ("adjusted profit ", True, None),
            ("(operating earnings before interest, taxes, depreciation, and one-off charges) with BCE and TELUS. ", False, None),
            (
                (f"The cost test adds up what Rogers and Shaw's cable business spent in 2022, grows that at a rival's pace, and asks how much less Rogers really spent in 2024. On average that suggests {fmt_m(cost_avg)} of savings, but the two rivals split widely. "
                f"TELUS's costs grew {fmt_pct(peer_cost_telus)}, partly because it bought LifeWorks in September 2022, lifting the TELUS comparison to {fmt_m(cost_telus)}. "
                f"Against BCE alone, the cost test gives just {fmt_m(cost_bce)}. "
                f"With 2022 costs held flat and no rival, it gives {fmt_m(cost_nopeer)}. "
                f"The margin test asks how much more of each dollar of sales Rogers kept as profit, beyond the change at its rivals. That is steadier: {fmt_m(margin_bce)} against BCE and {fmt_m(margin_telus)} against TELUS (average {fmt_m(margin_avg)}). "
                f"Because both averages are positive but under {fmt_b(syn_promised, 0)}, our verdict is "),
                False,
                None,
            ),
            (f"{saving_verdict}.", True, RGB_PART),
        ],
        space_after=4,
    )

    add_body(
        doc,
        [
            ("The return depends on how depreciation and the July 2022 outage are treated. ", True, None),
            (
                (f"The return is Rogers' extra 2024 profit, compared with Rogers alone growing like a rival, divided by the price. Using Shaw's old depreciation charge, the deal earned {fmt_pct(ret_avg)} in 2024 on the {fmt_b(price_paid)} price ({fmt_pct(ret_telus)} against TELUS, {fmt_pct(ret_bce)} against BCE). "
                f"That sits only just inside the {fmt_pct(coc_low, 0)} to {fmt_pct(coc_high, 0)} cost of capital. "
                f"In July 2022 an outage led Rogers to credit customers {fmt_m(outage)}, which made 2022 look weaker. Without that, the return is {fmt_pct(ret_out_avg)} ({fmt_pct(ret_out_telus)} to {fmt_pct(ret_out_bce)}). "
                f"Rogers also recorded {fmt_m(fair_val_dep)} of depreciation and amortization in 2024 on the extra value it placed on Shaw's assets. "
                f"Counting all of that depreciation cuts the 2024 return to {fmt_pct(ret_full_avg)} ({fmt_pct(ret_full_telus)} to {fmt_pct(ret_full_bce)}). "
                f"That is below the cost of capital under both rivals. "
                f"The price leaves out {fmt_m(consent_fees)} of fees Rogers paid to keep the Shaw financing when closing slipped. With them the first figure is {fmt_pct(ret_fees_avg)} ({fmt_pct(ret_fees_telus)} to {fmt_pct(ret_fees_bce)}). We added the {fmt_pct(ret_out_avg)}, {fmt_pct(ret_full_avg)}, {fmt_pct(ret_fees_avg)} and {fmt_cad(eps_adj_dep_24)} figures after seeing the results, so none is used for a verdict."),
                False,
                None,
            ),
        ],
        space_after=5,
    )

    # Single embedded chart (two clean side-by-side panels)
    png_bytes = render_combined_chart(
        cost_bce=cost_bce,
        cost_avg=cost_avg,
        cost_telus=cost_telus,
        cost_nopeer=cost_nopeer,
        margin_bce=margin_bce,
        margin_avg=margin_avg,
        margin_telus=margin_telus,
        syn_got=syn_got,
        ret_telus=ret_telus,
        ret_avg=ret_avg,
        ret_bce=ret_bce,
        ret_out_telus=ret_out_telus,
        ret_out_avg=ret_out_avg,
        ret_out_bce=ret_out_bce,
        ret_full_telus=ret_full_telus,
        ret_full_avg=ret_full_avg,
        ret_full_bce=ret_full_bce,
        coc_low=coc_low,
        coc_high=coc_high,
        price_paid=price_paid,
    )
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(2)
    p_img.paragraph_format.space_after = Pt(1)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(io.BytesIO(png_bytes), width=Inches(7.0))

    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(5)
    add_run(
        p_cap,
        f"Figure 1: 2024 implied savings vs. {fmt_m_short(syn_got)} reported (left) and 2024 after-tax return on the {fmt_b(price_paid)} price vs. {fmt_pct(coc_low, 0)}–{fmt_pct(coc_high, 0)} cost of capital (right). All amounts CAD. Source: Deal Receipt workbook (Receipt sheet).",
        size=8,
        italic=True,
        color=RGB_MUTED,
    )

    # Operations vs Financing (factual, no unsupported causal claims)
    add_heading(doc, "Operating profit came in close to our forecast; net income didn't", space_before=4, space_after=2)
    add_body(
        doc,
        [
            (
                (f"With Shaw's wireless segment removed from the forecast, revenue and operating profit came in close to it. "
                f"Revenue was {fmt_b(rev_act)} against {fmt_b(rev_fc)} expected, and adjusted profit was {fmt_b(ebitda_act, 2)} against {fmt_b(ebitda_fc, 2)}. "
                f"After that come interest and other costs. Finance costs were {fmt_b(fin_act, 2)} versus {fmt_b(fin_fc, 2)} forecast ({fmt_m(fin_diff_m)}, or {fmt_pct(fin_diff, 0)} higher). "
                f"Net income was {fmt_b(ni_act, 2)} against {fmt_b(ni_fc, 2)} expected ({fmt_m(ni_diff_m)}, or {fmt_pct(abs(ni_diff), 0)} lower). "
                f"Those two forecasts still include Shaw's wireless business, and the actual profit is after {fmt_m(restructuring)} of restructuring and other costs that we didn't forecast. "
                f"Our forecast assumed a closing at the start of 2022 rather than {closing_got}, and put the deal's debt at {fmt_pct(model_debt_rate)} compared with Rogers' {fmt_pct(borrow_2024, 2)} average rate in 2024. "
                f"Debt ended 2024 at {fmt_x(lev_act_24)} adjusted profit, against {fmt_x(lev_fc_24)} in the forecast (also with wireless)."),
                False,
                None,
            ),
        ],
        space_after=4,
    )

    # What can't be known
    add_heading(doc, "What can't be known", space_before=4, space_after=2)
    add_body(
        doc,
        [
            (
                ("This is one deal and two rivals, not a controlled experiment. "
                "We can show what public accounts say and whether that fits the company's claim, not prove what would have happened without the merger. "
                "Real cost cuts can still be hidden by inflation, reinvestment, or lost customers. "
                "Filings also cannot show what Rogers counted as a saving or whether customers paid through higher bills or weaker service."),
                False,
                None,
            ),
        ],
        space_after=4,
    )

    # How to check it
    add_heading(doc, "How to check it", space_before=4, space_after=2)
    add_body(
        doc,
        [
            (
                ("Every reported figure in the workbook has its source document and page (or web page), and our own assumptions are listed with reasons. "
                "A separately written Python program works out the same figures from scratch, and the frozen model and judging rules are preserved in git history. "
                "Inspect the workbook, rules, and code at "),
                False,
                None,
            ),
            ("https://github.com/vtalla-hq/deal-receipt", True, RGB_BLUE),
            (".", False, None),
        ],
        space_after=6,
    )

    # Footer disclosure strip
    p_disc = doc.add_paragraph()
    p_disc.paragraph_format.space_before = Pt(2)
    p_disc.paragraph_format.space_after = Pt(0)
    set_para_shading_and_border(p_disc, HEX_PAPER_ALT, HEX_RULE)
    add_run(
        p_disc,
        "All amounts are in Canadian dollars. Not investment advice. Not connected to Rogers or Shaw. Claude Code agents did most of the work.",
        size=8.5,
        color=RGB_MUTED,
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return doc


if __name__ == "__main__":
    build_memo()
    print(f"Wrote {OUTPUT}")
