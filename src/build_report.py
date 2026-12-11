"""
Step 5: build the report (Word .docx, then PDF through LibreOffice).

Layout
  page 1      title block and table of contents (page numbers filled in on a
              second pass after the PDF is rendered once)
  page 2      the one-page report (text, commentary, summary statistics)
  pages 3+    appendices A-H: data and method, summary statistics, AR(5)
              results, market model, figures, Excel workbook and reconciliation,
              Python code, run log. Every page is numbered.

Body text is 12 pt Calibri; tables are 12 pt; code and log listings are
10 pt Courier New on landscape pages so long lines do not wrap.

Run:  python src/build_report.py
"""
import json
import re
import subprocess

import pandas as pd
import scipy.stats as sps
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

import config as C

BODY_FONT, CODE_FONT = "Calibri", "Courier New"
NAVY = RGBColor(0x1F, 0x4E, 0x79)
TOC = []            # (level, text) registered while building; filled with pages on pass 2


# ================================================================ helpers
def set_font(run, name=BODY_FONT, size=12, bold=None, italic=None, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    if bold is not None: run.font.bold = bold
    if italic is not None: run.font.italic = italic
    if color is not None: run.font.color.rgb = color


def para(doc, text="", size=12, bold=False, italic=False, align=None, space_after=6,
         space_before=0, line=1.08, keep_next=False, color=None, style=None):
    p = doc.add_paragraph(style=style)
    if text:
        set_font(p.add_run(text), size=size, bold=bold, italic=italic, color=color)
    pf = p.paragraph_format
    pf.space_after = Pt(space_after); pf.space_before = Pt(space_before); pf.line_spacing = line
    pf.keep_with_next = keep_next
    if align: p.alignment = align
    return p


def minus(text):
    """Use the proper minus sign before numbers in prose (no line break after it)."""
    return re.sub(r"(?<=[ (=])-(?=\d)", "\u2212", text)


def rich(doc, parts, size=12, space_after=6, line=1.08, align=None):
    """parts = [(text, {"bold":..,"italic":..}), ...] in one paragraph."""
    p = doc.add_paragraph()
    for text, fmt in parts:
        set_font(p.add_run(minus(text)), size=size, bold=fmt.get("bold"), italic=fmt.get("italic"))
    pf = p.paragraph_format; pf.space_after = Pt(space_after); pf.line_spacing = line
    if align: p.alignment = align
    return p


def heading(doc, text, level=1, register=True, page_break=False):
    size = {1: 15, 2: 13, 3: 12}[level]
    p = para(doc, text, size=size, bold=True, space_before=10 if level > 1 else 0,
             space_after=6, keep_next=True, color=NAVY if level == 1 else None)
    if page_break:
        p.paragraph_format.page_break_before = True
    if register:
        TOC.append((level, text))
    return p


def caption(doc, text, register=True, page_break=False):
    p = para(doc, text, size=12, bold=True, space_before=8, space_after=4, keep_next=True)
    if page_break:
        p.paragraph_format.page_break_before = True
    if register:
        TOC.append((3, text))
    return p


def add_page_number_footer(section, left_text):
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.text = ""
    set_font(p.add_run(left_text + "\t"), size=10, color=RGBColor(0x55, 0x55, 0x55))
    set_font(p.add_run("Page "), size=10, color=RGBColor(0x55, 0x55, 0x55))
    for instr in ("PAGE", None, "NUMPAGES"):
        if instr is None:
            set_font(p.add_run(" of "), size=10, color=RGBColor(0x55, 0x55, 0x55))
            continue
        run = p.add_run(); set_font(run, size=10, color=RGBColor(0x55, 0x55, 0x55))
        for tag, attr in (("w:fldChar", "begin"), ("w:instrText", instr), ("w:fldChar", "end")):
            el = OxmlElement(tag)
            if tag == "w:fldChar":
                el.set(qn("w:fldCharType"), attr)
            else:
                el.set(qn("xml:space"), "preserve"); el.text = attr
            run._r.append(el)
    pf = p.paragraph_format
    pf.tab_stops.add_tab_stop(section.page_width - section.left_margin - section.right_margin,
                              WD_TAB_ALIGNMENT.RIGHT)


def set_margins(section, top=0.7, bottom=0.7, left=0.8, right=0.8):
    section.top_margin, section.bottom_margin = Inches(top), Inches(bottom)
    section.left_margin, section.right_margin = Inches(left), Inches(right)
    section.footer_distance = Inches(0.4)


def new_section(doc, landscape=False):
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    if landscape:
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width, sec.page_height = Inches(11), Inches(8.5)
        set_margins(sec, top=0.6, bottom=0.6)
    else:
        sec.orientation = WD_ORIENT.PORTRAIT
        sec.page_width, sec.page_height = Inches(8.5), Inches(11)
        set_margins(sec)
    add_page_number_footer(sec, "FINE 3310 A, Group Assignment 1, Data Science 1")
    return sec


def rule(paragraph, color="1F4E79", sz=8):
    """Thin horizontal rule under a paragraph (paragraph bottom border)."""
    pPr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr"); bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single"); bottom.set(qn("w:sz"), str(sz)); bottom.set(qn("w:space"), "4"); bottom.set(qn("w:color"), color)
    pbdr.append(bottom); pPr.append(pbdr)


def booktabs(t):
    """Horizontal rules only: a navy rule above and below the table, a hairline between rows."""
    tblPr = t._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge, val, sz, color in (("top", "single", 12, "1F4E79"), ("bottom", "single", 12, "1F4E79"),
                                 ("insideH", "single", 4, "BFC7D1"), ("left", "nil", 0, "auto"),
                                 ("right", "nil", 0, "auto"), ("insideV", "nil", 0, "auto")):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), val); el.set(qn("w:sz"), str(sz)); el.set(qn("w:space"), "0"); el.set(qn("w:color"), color)
        borders.append(el)
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    tblPr.append(borders)


def shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill); tcPr.append(shd)


def cell_text(cell, text, size=12, bold=False, align="right", italic=False, color=None, compact=False):
    cell.text = ""
    p = cell.paragraphs[0]
    set_font(p.add_run(str(text)), size=size, bold=bold, italic=italic, color=color)
    p.alignment = {"right": WD_ALIGN_PARAGRAPH.RIGHT, "left": WD_ALIGN_PARAGRAPH.LEFT,
                   "center": WD_ALIGN_PARAGRAPH.CENTER}[align]
    pad = 0 if compact else 1
    p.paragraph_format.space_after = Pt(pad); p.paragraph_format.space_before = Pt(pad)
    p.paragraph_format.line_spacing = 1.0


def table(doc, header, rows, widths, size=12, first_col_left=True, header_fill="1F4E79",
          note=None, align_first="left", keep_together=None, compact=False):
    if keep_together is None:
        keep_together = len(rows) <= 14
    t = doc.add_table(rows=1 + len(rows), cols=len(header))
    t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    booktabs(t)
    for j, h in enumerate(header):
        c = t.rows[0].cells[j]
        cell_text(c, h, size=size, bold=True, align="center", color=RGBColor(0xFF, 0xFF, 0xFF))
        shade(c, header_fill)
    for i, row in enumerate(rows, start=1):
        for j, v in enumerate(row):
            cell_text(t.rows[i].cells[j], v, size=size,
                      align=(align_first if (j == 0 and first_col_left) else "right"), compact=compact)
            if i % 2 == 0:
                shade(t.rows[i].cells[j], "F2F5F9")
    for j, w in enumerate(widths):
        t.columns[j].width = Inches(w)          # grid column (LibreOffice reads this)
        for r in t.rows:
            r.cells[j].width = Inches(w)        # cell width (Word reads this)
    # repeat the header row on page breaks; never split a row across pages
    for i, r in enumerate(t.rows):
        trPr = r._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit"); cs.set(qn("w:val"), "true"); trPr.append(cs)
        if i == 0:
            th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); trPr.append(th)
        if (keep_together and i < len(t.rows) - 1) or (note and i == len(t.rows) - 1):
            for c in r.cells:
                for pp in c.paragraphs:
                    pp.paragraph_format.keep_with_next = True
    if note:
        para(doc, note, size=11, italic=True, space_before=3, space_after=8, line=1.0)
    elif compact:
        para(doc, "", space_after=0, size=6, line=1.0)
    else:
        para(doc, "", space_after=4)
    return t


def figure(doc, path, width=6.9, cap=None, register=True):
    doc.add_picture(str(path), width=Inches(width))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.paragraphs[-1].paragraph_format.space_after = Pt(2)
    doc.paragraphs[-1].paragraph_format.keep_with_next = True
    if cap:
        p = para(doc, cap, size=12, bold=True, space_after=10, align=WD_ALIGN_PARAGRAPH.CENTER)
        if register:
            TOC.append((3, cap))
        return p


def code_block(doc, text, size=10, line_pt=11):
    """One paragraph per line, Courier New; lines longer than the page wrap with a hanging indent."""
    for line in text.rstrip("\n").split("\n"):
        p = doc.add_paragraph()
        r = p.add_run(line.replace("\t", "    ") if line else " ")
        set_font(r, name=CODE_FONT, size=size)
        pf = p.paragraph_format
        pf.space_after = Pt(0); pf.space_before = Pt(0); pf.line_spacing = Pt(line_pt)
        pf.left_indent = Inches(0.5); pf.first_line_indent = Inches(-0.5)


def dlong(ts):
    ts = pd.Timestamp(ts); return f"{ts:%B} {ts.day}, {ts.year}"


def dshort(ts):
    ts = pd.Timestamp(ts); return f"{ts:%b} {ts.day}, {ts.year}"


def fmt(x, nd=4):
    return f"{x:,.{nd}f}"


def pct(x, nd=2):
    return f"{x*100:.{nd}f}%"


def pval(p):
    return "<0.0001" if p < 1e-4 else f"{p:.4f}"


def sig_stars(p):
    return "***" if p < 0.01 else "**" if p < 0.05 else "*" if p < 0.10 else ""


# ================================================================ content
def coef_table(doc, py, cap, names):
    caption(doc, cap)
    rows = []
    for row, nm in zip(py["table"], names):
        rows.append([nm, fmt(row["coef"], 6), fmt(row["se"], 6), fmt(row["t"], 2),
                     pval(row["p"]) + sig_stars(row["p"]), fmt(row["ci_lo"], 4), fmt(row["ci_hi"], 4)])
    F = py["fit"]
    table(doc, ["Variable", "Coefficient", "Std. error", "t statistic", "p-value", "Lower 95%", "Upper 95%"],
          rows, [1.55, 1.05, 0.95, 0.85, 0.95, 0.8, 0.8],
          note=(f"OLS with conventional standard errors. N = {F['n']:,}, R² = {F['r2']:.4f}, "
                f"adjusted R² = {F['adj_r2']:.4f}, F = {F['f']:.2f} (p = {pval(F['f_p'])}), "
                f"regression standard error = {F['resid_std']:.6f}, Durbin-Watson = {F['dw']:.3f}. "
                "Stars: *** p<0.01, ** p<0.05, * p<0.10."))


def robust_table(doc, py, cap, names):
    caption(doc, cap)
    rows = []
    for row, nm in zip(py["table"], names):
        rows.append([nm, fmt(row["coef"], 4), fmt(row["t"], 2), fmt(row["t_hc1"], 2), fmt(row["t_hac"], 2),
                     pval(row["p"]), pval(row["p_hc1"]), pval(row["p_hac"])])
    table(doc, ["Variable", "Coef.", "t (OLS)", "t (HC1)", "t (HAC)", "p (OLS)", "p (HC1)", "p (HAC)"],
          rows, [1.45, 0.85, 0.75, 0.75, 0.75, 0.8, 0.8, 0.8],
          note="Same point estimates; HC1 = White heteroskedasticity-robust standard errors, HAC = Newey-West "
               f"with {C.HAC_LAGS} lags. p-values use the t distribution in all three cases.")


def build(page_numbers=None):
    TOC.clear()
    R = json.load(open(C.RESULTS_JSON))
    S, M, A5 = R["summary"], R["meta"], R["ar5"]
    Si, Ss = S["index"], S["stock"]
    Ai, As = A5["index"], A5["stock"]
    MM = R["market_model"]
    X5 = R["ar5x"]
    recon = pd.read_csv(C.OUT_DIR / "reconciliation_summary.csv")
    start = pd.Timestamp(M["sample_start"]); end = pd.Timestamp(M["sample_end"])
    n = M["n"]

    doc = Document()
    # base style
    st = doc.styles["Normal"]; st.font.name = BODY_FONT; st.font.size = Pt(12)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.5), Inches(11)
    set_margins(sec)
    add_page_number_footer(sec, "FINE 3310 A, Group Assignment 1, Data Science 1")

    # ------------------------------------------------------------ page 1: title + TOC
    para(doc, "FINE 3310 A: Applications of Data Science in Finance", size=13, bold=True,
         align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2, color=NAVY)
    p_ = para(doc, "Schulich School of Business, York University. Fall 2026. Instructor: Prof. Mark Kamstra",
              size=11, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)
    rule(p_)
    para(doc, "Group Assignment 1: Autoregressive Model", size=20, bold=True,
         align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    para(doc, f"Daily returns of the {C.INDEX_NAME} and {C.STOCK_NAME}, "
              f"{start:%B %Y} to {end:%B %Y}", size=13, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)
    para(doc, "Group Data Science 1: Sachin Janagan, Md Zihan Khan Majlish and Nathan Park",
         size=12, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
    p_ = para(doc, "Submitted October 2026", size=12, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=14)
    rule(p_)

    para(doc, "Table of Contents", size=15, bold=True, space_after=6, color=NAVY)
    toc_anchor = len(doc.paragraphs)     # TOC lines are inserted here on pass 2

    # ------------------------------------------------------------ page 2: the one-page report
    h = heading(doc, "Report", level=1, page_break=True)
    h.paragraph_format.space_after = Pt(3)
    L, SA = 1.0, 2
    ti, ts, tm = Ai["table"], As["table"], MM["table"]
    excl_r2 = [d for d in R["subsamples"]
               if d["series"] == C.INDEX_SHORT and d["period"].startswith("Full sample excl")][0]["r2"]
    b_lo = min(R["beta_by_year"], key=lambda d: d["beta"]); b_hi = max(R["beta_by_year"], key=lambda d: d["beta"])
    g_i, g_s = 1 + Si["cum_return"], 1 + Ss["cum_return"]
    rich(doc, [("Data. ", {"bold": True}),
               (f"We use daily simple returns, r(t) = P(t)/P(t-1) - 1, on the {C.INDEX_NAME} (dividends reinvested, our "
                "stand-in for the CRSP value-weighted index with distributions) and on Intel (INTC), from Yahoo Finance "
                f"adjusted closes. The sample runs from {dlong(start)} to {dlong(end)}, N = {n:,} trading "
                "days. Appendix A has the sources and formulas, Appendices B to H the full results.", {})],
         line=L, space_after=SA)
    # --- Table 1: key results
    para(doc, "Table 1. Key results (annualised figures in parentheses; NW = Newey-West standard errors)",
         size=11, bold=True, space_before=2, space_after=2, line=1.0, keep_next=True)
    t1 = [["Mean daily return (annualised)", f"{pct(Si['mean'], 3)} ({pct(Si['ann_mean'], 1)})", f"{pct(Ss['mean'], 3)} ({pct(Ss['ann_mean'], 1)})"],
          ["Standard deviation (annualised)", f"{pct(Si['std'], 2)} ({pct(Si['ann_vol'], 1)})", f"{pct(Ss['std'], 2)} ({pct(Ss['ann_vol'], 1)})"],
          ["Skewness; excess kurtosis", f"{Si['skew']:.2f}; {Si['excess_kurt']:.1f}", f"{Ss['skew']:.2f}; {Ss['excess_kurt']:.1f}"],
          ["Growth of $1 over the ten years", f"${g_i:.2f} ({pct(Si['cagr'], 1)} a year)", f"${g_s:.2f} ({pct(Ss['cagr'], 1)} a year)"],
          ["AR(5): φ₁ (t OLS; t NW), φ₂ (t OLS)", f"{ti[1]['coef']:.3f} ({ti[1]['t']:.1f}; {ti[1]['t_hac']:.1f}), {ti[2]['coef']:.3f} ({ti[2]['t']:.1f})",
           f"{ts[1]['coef']:.3f} ({ts[1]['t']:.1f}; {ts[1]['t_hac']:.1f}), {ts[2]['coef']:.3f} ({ts[2]['t']:.1f})"],
          ["AR(5): R²; F; p of joint test (OLS; NW)", f"{pct(Ai['fit']['r2'], 1)}; {Ai['fit']['f']:.1f}; {pval(Ai['fit']['f_p'])}; {Ai['f_lags_hac_p']:.3f}",
           f"{pct(As['fit']['r2'], 1)}; {As['fit']['f']:.1f}; {pval(As['fit']['f_p'])}; {As['f_lags_hac_p']:.2f}"],
          ["Market model: β (s.e.); α per year (t); R²", "regressor",
           f"{MM['beta']:.2f} ({tm[1]['se']:.3f}); {pct(MM['alpha_annual'], 1)} ({tm[0]['t']:.1f}); {MM['fit']['r2']:.2f}"]]
    t1 = [[minus(a), minus(b), minus(c)] for a, b, c in t1]
    table(doc, ["", C.INDEX_SHORT, C.STOCK_SHORT], t1, [2.75, 2.05, 2.1], size=11, keep_together=True, compact=True)
    rich(doc, [("Summary statistics (Tables B1 to B3). ", {"bold": True}),
               (f"Intel was the harder stock to hold: twice the index's volatility for a third of its compound growth. Its "
                f"arithmetic mean of {pct(Ss['ann_mean'], 1)} a year turns into only {pct(Ss['cagr'], 1)} compounded, and the gap is "
                f"volatility drag, almost exactly half the variance ({Ss['ann_vol']:.2f}²/2 = {pct(Ss['ann_vol']**2/2, 1)}). Neither "
                f"series looks normal: {Si['n_beyond_3sd']} and {Ss['n_beyond_3sd']} days beyond three standard deviations, against "
                f"about {Si['expected_beyond_3sd_normal']:.0f} for a normal. The index has the fat left tail "
                f"(worst day {pct(Si['min'], 1)}, {dlong(Si['min_date'])}). Intel's tails go both ways, and its two biggest moves "
                f"({pct(Ss['min'], 1)} on {dlong(Ss['min_date'])} and +{pct(Ss['max'], 1)} on {dlong(Ss['max_date'])}) came on "
                "company news, on days the index hardly moved (Table B3).", {})],
         line=L, space_after=SA)
    rich(doc, [("AR(5) regressions (Tables C1 to C5). ", {"bold": True}),
               ("We fit r(t) = c + φ₁r(t-1) + … + φ₅r(t-5) + ε(t) by OLS in Python (statsmodels) and in Excel (LINEST, laid "
                "out like the ToolPak); the two agree to ten decimals (Appendix F). Both series have a negative first lag and a "
                "positive second lag, a reversal pattern that looks very significant on plain OLS t statistics. We do not "
                "believe them: daily variance is nowhere near constant (Figure 7), and with Newey-West standard errors "
                f"the index's lag-1 t drops from {ti[1]['t']:.1f} to {ti[1]['t_hac']:.1f} and the joint test of the "
                f"five lags goes to p = {Ai['f_lags_hac_p']:.3f} for the index and {As['f_lags_hac_p']:.2f} for Intel. The estimates are "
                "fine; their precision was overstated. The pattern also belongs to one episode: take out 2020 and the index R² "
                f"falls from {pct(Ai['fit']['r2'], 1)} to {pct(excl_r2, 1)}, and neither joint test survives at 5% (Table C5). It is also "
                f"worth nothing in practice: the fitted values call the next day's direction right {pct(Ai['hit_rate'], 1)} of the "
                f"time, worse than always saying 'up' ({pct(Ai['naive_hit_rate'], 1)}). With N = {n:,} the standard error of an "
                f"autocorrelation is 1/√N = {Si['acf_se']:.2f}, so a coefficient of 0.05 can be 'significant' and useless at once.", {})],
         line=L, space_after=SA)
    rich(doc, [("Index versus stock. ", {"bold": True}),
               (f"The index has the stronger autocorrelation (φ₁ = {ti[1]['coef']:.2f} against {ts[1]['coef']:.2f}, R² "
                f"{pct(Ai['fit']['r2'], 1)} against {pct(As['fit']['r2'], 1)}), the opposite of the classic Lo and MacKinlay result of "
                "positive index autocorrelation from stale small-stock prices. Most of Intel's pattern is "
                "the market's pattern coming through its beta: add the same-day index return to Intel's AR(5) and φ₁ shrinks to "
                f"{X5['table'][1]['coef']:.3f} (t = {X5['table'][1]['t']:.1f}) while the other lags go quiet (Table C6). What is left "
                "is Intel-specific noise.", {})],
         line=L, space_after=SA)
    rich(doc, [("Market model (Tables D1 to D3). ", {"bold": True}),
               (f"r_INTC = α + β r_SP500 + ε gives β = {MM['beta']:.2f}, well above one, but only R² = {MM['fit']['r2']:.2f}: a "
                f"third of Intel's variance is the market, the other two thirds ({pct(MM['idio_vol_annual'], 1)} a year of "
                f"idiosyncratic volatility) is Intel. α is {pct(MM['alpha_daily'], 3)} a day, roughly {pct(MM['alpha_annual'], 0)} a "
                f"year, with t = {tm[0]['t']:.1f}. Ten years of daily data cannot tell a bad stock from an unlucky one. β moved "
                f"around too, {b_lo['beta']:.2f} in {b_lo['year']} and {b_hi['beta']:.2f} in {b_hi['year']} (Table D3, Figure 6), so a "
                "single ten-year β is a blunt risk number.", {})],
         line=L, space_after=SA)
    rich(doc, [("For a portfolio manager. ", {"bold": True}),
               ("Yesterday's return says almost nothing tradable about today's. What is worth using is the volatility, "
                "which persists, and the split between market and stock-specific risk.", {})],
         line=L, space_after=0)

    # ------------------------------------------------------------ Appendix A
    heading(doc, "Appendix A. Data and methodology", level=1, page_break=True)
    heading(doc, "A.1 Data sources and sample", level=2, register=False)
    para(doc, f"Index: {C.INDEX_NAME}, Yahoo Finance ticker {C.INDEX_TICKER}. It is the S&P 500 with dividends reinvested, "
              "so its daily change is a total return, the same concept as the CRSP value-weighted index return "
              "including distributions (vwretd) named in the assignment. The assignment allows a similar index such as "
              "the S&P 500; we chose the total-return version so that distributions are included on both sides of "
              "the market model. The two indices are not identical: CRSP's value-weighted index covers every common "
              "stock on the NYSE, NYSE American and Nasdaq (several thousand names) while the S&P 500 covers 500 large "
              "companies, but value weighting makes both dominated by the same large caps, so their daily returns "
              "move almost one for one.")
    para(doc, f"Stock: {C.STOCK_NAME}, ticker {C.STOCK_TICKER} (Nasdaq). Yahoo's 'Adj Close' is adjusted for dividends and "
              "splits, so returns computed from it are holding-period returns including distributions, matching the "
              "CRSP RET definition. Intel had no stock splits in the window (its last split was in 2000) and paid "
              "quarterly dividends until 2024 (35 ex-dividend dates in the sample, the last on August 7, 2024), so the "
              "adjustment matters for the first eight and a half years. Yahoo applies the dividend adjustment "
              "multiplicatively (prices before an ex-date are scaled by 1 - D/P), whereas CRSP's RET adds the dividend "
              "to the price, (P(t) + D(t))/P(t-1) - 1; the two differ by a second-order term of order (D/P)², which for "
              "a $0.125 dividend on a $30 stock is about 0.002 basis points and is invisible in any result reported here.")
    para(doc, f"Sample: prices from {dlong(pd.Timestamp('2015-12-31'))} (base day) through {dlong(end)}; returns from "
              f"{dlong(start)} to {dlong(end)}, N = {n:,} trading days for both series (252, 251, 251, 252, 253, 252, "
              "251, 250, 252 and 250 days in the ten calendar years). The two series were joined on the trading-day "
              "calendar and checked for identical dates, no gaps, no duplicates and no missing values; nothing had to "
              "be dropped. Raw downloads are kept unchanged in data/raw_yahoo_SP500TR.csv and "
              f"data/raw_yahoo_{C.STOCK_TICKER}.csv and on the Raw_Index and Raw_Stock sheets of the workbook.")
    para(doc, f"Index level: {M['index_level_start']:,.2f} on the first return day and {M['index_level_end']:,.2f} on the last. "
              f"Intel: unadjusted close ${M['stock_close_start']:.2f} to ${M['stock_close_end']:.2f}; adjusted close "
              f"${M['stock_adj_start']:.2f} to ${M['stock_adj_end']:.2f}.")
    heading(doc, "A.2 Definitions and formulas", level=2, register=False)
    for line in [
        "Daily simple return: r(t) = P(t) / P(t-1) - 1, with P the adjusted close. All statistics use simple, not log, returns.",
        "Mean and standard deviation are the usual sample estimates (Excel AVERAGE and STDEV.S, n-1 in the denominator); "
        "annualised mean = 252 × daily mean; annualised volatility = √252 × daily standard deviation.",
        "Skewness and excess kurtosis use the sample-adjusted formulas that Excel's SKEW and KURT implement "
        "(scipy.stats.skew and kurtosis with bias=False), so the two programs are directly comparable. A normal "
        "distribution has both equal to zero.",
        "Jarque-Bera statistic: JB = N/6 (S² + K²/4), with S the skewness and K the excess kurtosis, chi-square with 2 "
        "degrees of freedom under normality.",
        "Cumulative return = product of (1 + r(t)) - 1; compound annual growth rate = (1 + cumulative)^(252/N) - 1.",
        "Autocorrelation at lag k: ρ(k) = Σ (r(t) - r̄)(r(t-k) - r̄) / Σ (r(t) - r̄)², summing over t, with approximate "
        "standard error 1/√N under the null of no autocorrelation.",
        "Ljung-Box statistic for m lags: Q(m) = N(N+2) Σ ρ(k)²/(N-k) for k = 1 to m, chi-square with m degrees "
        "of freedom under the null of no autocorrelation. Applied to returns (predictability in the mean) and to squared "
        "returns (volatility clustering, i.e. ARCH effects).",
    ]:
        para(doc, line, space_after=4)
    heading(doc, "A.3 Regression specifications and tests", level=2, register=False)
    for line in [
        f"AR(5): r(t) = c + φ₁ r(t-1) + φ₂ r(t-2) + φ₃ r(t-3) + φ₄ r(t-4) + φ₅ r(t-5) + ε(t), estimated by OLS on "
        f"the {Ai['fit']['n']:,} observations from {dlong(pd.Timestamp(Ai['first_obs']))} onward (the first five days "
        "of the sample are used only as lags). This conditional-least-squares estimator is exactly what "
        "statsmodels AutoReg(y, 5) computes (the course code); the estimates coincide to machine precision and are "
        "reported in the run log. AutoReg divides the residual sum of squares by n rather than n-6 when it forms "
        "standard errors, so its standard errors are about 0.1% smaller than the OLS ones reported here.",
        "Market model: r_stock(t) = α + β r_index(t) + ε(t), estimated by OLS on all N observations (Sharpe, 1963). "
        "β = Cov(r_stock, r_index)/Var(r_index), and R² is the share of the stock's variance that the index explains.",
        "Extra specification (course 'add a regressor' example): stock AR(5) with the same-day index return added as an "
        "exogenous regressor, AutoReg(y, 5, exog=index return), estimated by OLS.",
        "Standard errors: conventional OLS standard errors (Excel ToolPak); White heteroskedasticity-robust HC1 standard "
        f"errors; and Newey-West HAC standard errors with {C.HAC_LAGS} lags, which are also robust to residual "
        "autocorrelation. t statistic = coefficient / standard error; two-sided p-values from the t distribution with "
        "n-k-1 degrees of freedom (Excel T.DIST.2T); 95% limits = coefficient ± t(0.975, n-k-1) × standard error.",
        "Joint significance of the five lags: the regression F statistic (Excel F.DIST.RT) with conventional standard errors, "
        "and a Wald F test using the HAC covariance matrix.",
        "Residual diagnostics: Durbin-Watson d = Σ (e(t) - e(t-1))² / Σ e(t)² (about 2 when residuals are "
        "uncorrelated); Ljung-Box Q(10) and Q(20) on residuals and on squared residuals.",
        "Other checks: AR(5) re-estimated on 2016-2019, 2020-2021, 2022-2025 and on the full sample without 2020; "
        "market-model beta by calendar year and a rolling 252-day beta; directional hit rate = share of days on which "
        "the sign of the AR(5) fitted value matches the sign of the realised return.",
    ]:
        para(doc, line, space_after=4)
    heading(doc, "A.4 Software and reproducibility", level=2, register=False)
    para(doc, "Python 3.11 with pandas, numpy, scipy, statsmodels, matplotlib, openpyxl, python-docx and yfinance (versions "
              "are printed at the top of the run log in Appendix H). Excel: all formulas are standard Excel functions "
              "(LINEST, T.DIST.2T, T.INV.2T, F.DIST.RT, CHISQ.DIST.RT, SKEW, KURT, STDEV.S, SUMPRODUCT, DEVSQ, SUMXMY2) and "
              "were verified by recalculating the workbook in LibreOffice, a third, independent calculation engine. "
              "Running python run_all.py in the project folder downloads the data, re-estimates everything, rebuilds the "
              "workbook, the figures, the tables, this report and the reconciliation in about a minute.")

    heading(doc, "A.5 References", level=2, register=False)
    for ref in [
        "Brooks, C. (2019). Introductory Econometrics for Finance, 4th ed. Cambridge University Press. (Course text: "
        "OLS, autoregressive models, autocorrelation tests and heteroskedasticity.)",
        "Campbell, J. Y., A. W. Lo and A. C. MacKinlay (1997). The Econometrics of Financial Markets. Princeton "
        "University Press. (Chapter 2 on return predictability, chapter 3 on nonsynchronous trading.)",
        "Chordia, T., R. Roll and A. Subrahmanyam (2011). Recent trends in trading activity and market quality. "
        "Journal of Financial Economics 101(2), 243-263. (The decline of short-horizon return autocorrelation as "
        "trading became continuous.)",
        "Engle, R. F. (1982). Autoregressive conditional heteroscedasticity with estimates of the variance of United "
        "Kingdom inflation. Econometrica 50(4), 987-1007. (ARCH effects, the volatility clustering in Figure 7.)",
        "Fama, E. F. (1970). Efficient capital markets: a review of theory and empirical work. Journal of Finance "
        "25(2), 383-417. (Weak-form efficiency.)",
        "Jarque, C. M. and A. K. Bera (1980). Efficient tests for normality, homoscedasticity and serial independence "
        "of regression residuals. Economics Letters 6(3), 255-259.",
        "Ljung, G. M. and G. E. P. Box (1978). On a measure of lack of fit in time series models. Biometrika 65(2), "
        "297-303.",
        "Lo, A. W. and A. C. MacKinlay (1988). Stock market prices do not follow random walks: evidence from a simple "
        "specification test. Review of Financial Studies 1(1), 41-66. (Positive index autocorrelation in 1962-1985 "
        "CRSP data, the benchmark our negative estimates are contrasted with.)",
        "Newey, W. K. and K. D. West (1987). A simple, positive semi-definite, heteroskedasticity and autocorrelation "
        "consistent covariance matrix. Econometrica 55(3), 703-708.",
        "Sharpe, W. F. (1963). A simplified model for portfolio analysis. Management Science 9(2), 277-293. (The "
        "market model.)",
        "White, H. (1980). A heteroskedasticity-consistent covariance matrix estimator and a direct test for "
        "heteroskedasticity. Econometrica 48(4), 817-838.",
        "Data: Yahoo Finance daily prices for ^SP500TR and INTC, downloaded with the yfinance package on "
        f"{dlong(M['run_time'][:10])}; raw files kept unchanged in the data folder.",
    ]:
        p_ = para(doc, ref, size=12, space_after=3, line=1.0)
        p_.paragraph_format.left_indent = Inches(0.35); p_.paragraph_format.first_line_indent = Inches(-0.35)

    # ------------------------------------------------------------ Appendix B
    heading(doc, "Appendix B. Summary statistics", level=1, page_break=True)
    caption(doc, f"Table B1. Summary statistics of daily simple returns, {dshort(start)} to {dshort(end)}")
    tb = pd.read_csv(C.TAB_DIR / "table_summary_stats.csv")
    rows = tb.values.tolist()
    rows = [[str(a), str(b), str(c)] for a, b, c in rows]
    table(doc, ["Statistic", C.INDEX_SHORT, C.STOCK_SHORT], rows, [3.4, 1.7, 1.7],
          note="Excel counterparts are on the Summary_Stats sheet of the workbook and agree with these values "
               "(Appendix F). Jarque-Bera p-values of 0.0000 are below 1e-300.")
    caption(doc, "Table B2. Autocorrelations of returns and Ljung-Box tests")
    ac = pd.read_csv(C.TAB_DIR / "table_autocorrelation.csv")
    rows = []
    for _, r in ac.iterrows():
        lab = r.iloc[0]
        v1, v2 = r.iloc[1], r.iloc[2]
        if str(lab).isdigit():
            rows.append([f"rho({lab})", fmt(v1, 4), fmt(v2, 4)])
        elif "p-value" in str(lab):
            rows.append([lab, pval(v1), pval(v2)])
        else:
            rows.append([lab, fmt(v1, 4), fmt(v2, 4)])
    table(doc, ["Quantity", C.INDEX_SHORT, C.STOCK_SHORT], rows, [3.6, 1.6, 1.6],
          note="The Ljung-Box tests on returns reject 'no autocorrelation' for both series; the tests on squared returns "
               "reject far more strongly, which is the volatility clustering that motivates the robust standard errors "
               "in Appendix C. Figure 4 plots the autocorrelations to lag 20.")
    caption(doc, "Table B3. Five best and five worst days of each series", page_break=True)
    ex = pd.read_csv(C.TAB_DIR / "table_extreme_days.csv")
    rows = []
    for series in (C.INDEX_SHORT, C.STOCK_SHORT):
        other = C.STOCK_SHORT if series == C.INDEX_SHORT else C.INDEX_SHORT
        for kind in ("best", "worst"):
            sub = ex[(ex["series"] == series) & (ex["kind"] == kind)]
            for k, (_, r) in enumerate(sub.iterrows(), start=1):
                rows.append([f"{series}, {kind} #{k}", dshort(r['date']),
                             f"{r['ret']*100:+.2f}%", f"{r['other']*100:+.2f}% ({other})"])
    table(doc, ["Series and rank", "Date", "Return", "Other series that day"], rows, [2.2, 1.4, 1.2, 2.0],
          note="Every one of the index's ten extreme days falls in March-June 2020 or April 2025 (the tariff shock and "
               "its reversal). Three of Intel's five worst and three of its five best days, including its two largest "
               "moves, are company-specific: the index moved less than 2% on each of them.")

    # ------------------------------------------------------------ Appendix C
    heading(doc, "Appendix C. AR(5) regressions", level=1, page_break=True)
    names5 = ["Intercept (c)"] + [f"Lag {k} (φ{chr(0x2080 + k)})" for k in range(1, 6)]
    coef_table(doc, Ai, f"Table C1. AR(5) for the {C.INDEX_SHORT} daily return, OLS", names5)
    coef_table(doc, As, f"Table C2. AR(5) for the {C.STOCK_SHORT} daily return, OLS", names5)
    caption(doc, "Table C3. AR(5) fit statistics and residual diagnostics")
    ft = pd.read_csv(C.TAB_DIR / "table_ar5_fit.csv").set_index("series")
    rows = [["Observations", f"{int(ft.loc[C.INDEX_SHORT, 'n']):,}", f"{int(ft.loc[C.STOCK_SHORT, 'n']):,}"],
            ["R²", fmt(ft.loc[C.INDEX_SHORT, 'r2'], 4), fmt(ft.loc[C.STOCK_SHORT, 'r2'], 4)],
            ["Adjusted R²", fmt(ft.loc[C.INDEX_SHORT, 'adj_r2'], 4), fmt(ft.loc[C.STOCK_SHORT, 'adj_r2'], 4)],
            ["F statistic, all five lags = 0", fmt(ft.loc[C.INDEX_SHORT, 'f'], 2), fmt(ft.loc[C.STOCK_SHORT, 'f'], 2)],
            ["p-value of F (OLS standard errors)", pval(ft.loc[C.INDEX_SHORT, 'f_p']), pval(ft.loc[C.STOCK_SHORT, 'f_p'])],
            ["p-value of Wald F (HAC standard errors)", pval(ft.loc[C.INDEX_SHORT, 'f_p_hac']), pval(ft.loc[C.STOCK_SHORT, 'f_p_hac'])],
            ["Sum of the five AR coefficients (φ₁ + … + φ₅)", fmt(ft.loc[C.INDEX_SHORT, 'sum_coefs'], 4), fmt(ft.loc[C.STOCK_SHORT, 'sum_coefs'], 4)],
            ["Regression standard error (daily)", fmt(ft.loc[C.INDEX_SHORT, 'resid_std'], 6), fmt(ft.loc[C.STOCK_SHORT, 'resid_std'], 6)],
            ["Durbin-Watson", fmt(ft.loc[C.INDEX_SHORT, 'dw'], 3), fmt(ft.loc[C.STOCK_SHORT, 'dw'], 3)],
            ["Ljung-Box Q(10) on residuals, p-value", pval(ft.loc[C.INDEX_SHORT, 'lb10_resid_p']), pval(ft.loc[C.STOCK_SHORT, 'lb10_resid_p'])],
            ["Ljung-Box Q(10) on squared residuals, p-value", pval(ft.loc[C.INDEX_SHORT, 'lb10_resid_sq_p']), pval(ft.loc[C.STOCK_SHORT, 'lb10_resid_sq_p'])],
            ["Directional hit rate of fitted values", pct(ft.loc[C.INDEX_SHORT, 'hit_rate'], 1), pct(ft.loc[C.STOCK_SHORT, 'hit_rate'], 1)],
            ["Hit rate of calling every day 'up'", pct(ft.loc[C.INDEX_SHORT, 'naive_hit_rate'], 1), pct(ft.loc[C.STOCK_SHORT, 'naive_hit_rate'], 1)],
            ["AIC", fmt(ft.loc[C.INDEX_SHORT, 'aic'], 1), fmt(ft.loc[C.STOCK_SHORT, 'aic'], 1)],
            ["BIC", fmt(ft.loc[C.INDEX_SHORT, 'bic'], 1), fmt(ft.loc[C.STOCK_SHORT, 'bic'], 1)]]
    table(doc, ["Statistic", C.INDEX_SHORT, C.STOCK_SHORT], rows, [3.7, 1.5, 1.5],
          note="Five lags do not remove all residual autocorrelation (Q(10) rejects at 1% for both series), and the "
               "squared residuals are strongly autocorrelated: the AR(5) captures a little of the mean dynamics and "
               "none of the variance dynamics.")
    robust_table(doc, Ai, f"Table C4a. Robust inference for the {C.INDEX_SHORT} AR(5)", names5)
    robust_table(doc, As, f"Table C4b. Robust inference for the {C.STOCK_SHORT} AR(5)", names5)
    sub = pd.read_csv(C.TAB_DIR / "table_subsamples.csv")
    short = {"2016-2019": "2016-2019", "2020-2021": "2020-2021", "2022-2025": "2022-2025",
             "Full sample": "Full sample", "Full sample excluding 2020": "Excl. 2020"}
    for tag, series in [("a", C.INDEX_SHORT), ("b", C.STOCK_SHORT)]:
        caption(doc, f"Table C5{tag}. Sub-sample stability of the {series} AR(5) coefficients")
        blk = sub[sub["series"] == series].reset_index(drop=True)
        cols = [short[pn] for pn in blk["period"]]
        rows = [["Observations"] + [f"{int(v):,}" for v in blk["n"]]]
        for k in range(1, 6):
            cells = []
            for _, r in blk.iterrows():
                p_ = 2 * (1 - sps.t.cdf(abs(r[f"t{k}"]), int(r["n"]) - 6))
                cells.append(minus(f"{r[f'phi{k}']:.3f}") + sig_stars(p_))
            rows.append([f"φ{chr(0x2080 + k)}"] + cells)
        rows.append(["R²"] + [pct(v, 2) for v in blk["r2"]])
        rows.append(["p, joint F test"] + [pval(v) for v in blk["f_p"]])
        table(doc, ["", *cols], rows, [1.4, 1.1, 1.1, 1.1, 1.1, 1.1], keep_together=True,
              note=("Stars from conventional OLS t statistics: *** p<0.01, ** p<0.05, * p<0.10; the t statistics are in "
                    "output/tables/table_subsamples.csv and on the Subsamples sheet of the workbook. Outside 2020-2021 the "
                    "joint test is not significant at 5%." if tag == "a" else
                    "Same layout as Table C5a. The 2020-2021 sub-sample carries the whole result for Intel as well."))
    caption(doc, f"Table C6. {C.STOCK_SHORT} AR(5) with the same-day {C.INDEX_SHORT} return added as a regressor")
    rows = []
    for row, nm in zip(X5["table"], names5 + [f"{C.INDEX_SHORT} return (same day)"]):
        rows.append([nm, fmt(row["coef"], 6), fmt(row["se"], 6), fmt(row["t"], 2), pval(row["p"]) + sig_stars(row["p"]),
                     fmt(row["t_hac"], 2)])
    Fx = X5["fit"]
    table(doc, ["Variable", "Coefficient", "Std. error", "t (OLS)", "p (OLS)", "t (HAC)"], rows,
          [2.0, 1.1, 1.0, 0.85, 1.0, 0.85],
          note=f"N = {Fx['n']:,}, R² = {Fx['r2']:.4f}, Durbin-Watson = {Fx['dw']:.3f}. Once the contemporaneous "
               "market return is in the regression, Intel's own lags carry no significant information.")

    # ------------------------------------------------------------ Appendix D
    heading(doc, "Appendix D. Market model", level=1, page_break=True)
    coef_table(doc, MM, f"Table D1. Market model: {C.STOCK_SHORT} daily return on {C.INDEX_SHORT} daily return, OLS",
               ["Intercept (α)", f"{C.INDEX_SHORT} return (β)"])
    caption(doc, "Table D2. Additional market-model statistics")
    rows = [["β", fmt(MM["beta"], 4)],
            ["Standard error of β: OLS / HC1 / HAC", f"{tm[1]['se']:.4f} / {tm[1]['se_hc1']:.4f} / {tm[1]['se_hac']:.4f}"],
            ["t statistic for β = 1 (OLS s.e.)", fmt(MM["t_beta_eq_1"], 2)],
            ["p-value for β = 1", pval(MM["p_beta_eq_1"])],
            ["t statistic for β = 1 (HC1 s.e.)", fmt(MM["t_beta_eq_1_hc1"], 2)],
            ["α, daily", pct(MM["alpha_daily"], 4)],
            ["α, annualised (x252)", pct(MM["alpha_annual"], 2)],
            ["t statistic of α: OLS / HC1 / HAC", f"{tm[0]['t']:.2f} / {tm[0]['t_hc1']:.2f} / {tm[0]['t_hac']:.2f}"],
            ["Correlation of the two return series", fmt(MM["corr"], 4)],
            ["R² (share of Intel variance explained by the index)", pct(MM["fit"]["r2"], 1)],
            ["Idiosyncratic volatility, daily (regression standard error)", pct(MM["idio_vol_daily"], 3)],
            ["Idiosyncratic volatility, annualised", pct(MM["idio_vol_annual"], 1)],
            ["Total Intel volatility, annualised", pct(Ss["ann_vol"], 1)],
            ["Durbin-Watson", fmt(MM["fit"]["dw"], 3)],
            ["Ljung-Box Q(10) on residuals, p-value", pval(MM["fit"]["lb_resid"]["10"]["p"])],
            ["Ljung-Box Q(10) on squared residuals, p-value", pval(MM["fit"]["lb_resid_sq"]["10"]["p"])],
            ["Rolling 252-day β, minimum (window ending)", f"{R['rolling_beta']['min']:.2f} ({pd.Timestamp(R['rolling_beta']['min_end']):%b %Y})"],
            ["Rolling 252-day β, maximum (window ending)", f"{R['rolling_beta']['max']:.2f} ({pd.Timestamp(R['rolling_beta']['max_end']):%b %Y})"]]
    table(doc, ["Quantity", "Value"], rows, [4.6, 2.2])
    caption(doc, "Table D3. Market-model β by calendar year")
    by = pd.read_csv(C.TAB_DIR / "table_beta_by_year.csv")
    rows = [[str(int(r['year'])), f"{int(r['n'])}", fmt(r['beta'], 3), fmt(r['se'], 3), pct(r['alpha_daily'] * 252, 1),
             fmt(r['r2'], 3), pct(r['stock_ann_vol'], 1), pct(r['index_ann_vol'], 1)] for _, r in by.iterrows()]
    table(doc, ["Year", "N", "β", "s.e.", "α (ann.)", "R²", f"{C.STOCK_SHORT} vol", f"{C.INDEX_SHORT} vol"],
          rows, [0.7, 0.55, 0.8, 0.75, 1.1, 0.8, 1.05, 1.15],
          note="Each row is a separate OLS market model on that year's daily returns; volatilities are annualised.")

    # ------------------------------------------------------------ Appendix E
    heading(doc, "Appendix E. Figures", level=1, page_break=True)
    figs = [("fig1_cumulative_growth.png", f"Figure 1. Cumulative total return, growth of $1, {start:%b %Y} to {end:%b %Y}", 6.9),
            ("fig2_daily_returns.png", "Figure 2. Daily simple returns, percent (different y-axis scales)", 6.9),
            ("fig3_histograms.png", "Figure 3. Return distributions against the normal with the same mean and SD", 6.9),
            ("fig4_acf.png", "Figure 4. Autocorrelations of returns and squared returns, lags 1 to 20, with 95% bands", 6.6),
            ("fig5_market_model_scatter.png", f"Figure 5. Market model: {C.STOCK_SHORT} against {C.INDEX_SHORT} daily returns with the OLS fit", 5.6),
            ("fig6_rolling_beta.png", "Figure 6. Rolling one-year (252-day) market-model beta", 6.9),
            ("fig7_rolling_volatility.png", "Figure 7. Volatility clustering: rolling three-month annualised volatility", 6.9)]
    for f, cap, w in figs:
        figure(doc, C.FIG_DIR / f, width=w, cap=cap)

    # ------------------------------------------------------------ Appendix F
    heading(doc, "Appendix F. Excel workbook and reconciliation with Python", level=1, page_break=True)
    heading(doc, "F.1 Workbook guide", level=2, register=False)
    para(doc, f"File: {C.WORKBOOK.name}. Every statistic in it is a live formula over the raw data; nothing is pasted "
              "as a value. Sheets: README (definitions and formulas); Raw_Index and Raw_Stock (the downloads); Returns "
              "(returns from the raw closes, five lags of each, growth of $1, a date-alignment check that reads "
              f"'All {n:,} dates aligned'); Summary_Stats; AR5_Index, AR5_Stock and MarketModel (LINEST laid out exactly "
              "like the Data Analysis ToolPak SUMMARY OUTPUT, plus residuals, Durbin-Watson and a cross-check block "
              "against the Python estimates); Subsamples; Extreme_Days; Charts.")
    heading(doc, "F.2 Excel regression output", level=2, register=False)
    para(doc, "The three regression sheets follow on landscape pages so they stay legible, two panels per sheet: the "
              "SUMMARY OUTPUT block, then the residual diagnostics and the Python cross-check block beneath it.")
    figure(doc, C.FIG_DIR / "excel_summary_stats.png", width=4.6, cap="Table F1. Excel Summary_Stats sheet")
    new_section(doc, landscape=True)
    panels = [("excel_ar5_index_1.png", f"Table F2. Excel AR5_Index sheet, {C.INDEX_SHORT} AR(5): SUMMARY OUTPUT (ToolPak layout)", True),
              ("excel_ar5_index_2.png", "Table F2 (continued). AR5_Index sheet: residual diagnostics and Python cross-check", False),
              ("excel_ar5_stock_1.png", f"Table F3. Excel AR5_Stock sheet, {C.STOCK_SHORT} AR(5): SUMMARY OUTPUT (ToolPak layout)", True),
              ("excel_ar5_stock_2.png", "Table F3 (continued). AR5_Stock sheet: residual diagnostics and Python cross-check", False),
              ("excel_market_model_1.png", "Table F4. Excel MarketModel sheet: SUMMARY OUTPUT (ToolPak layout)", True),
              ("excel_market_model_2.png", "Table F4 (continued). MarketModel sheet: diagnostics, Python cross-check, extra statistics", False)]
    for f, cap, reg in panels:
        figure(doc, C.FIG_DIR / f, width=9.4, cap=cap, register=reg)
    heading(doc, "F.3 Reconciliation", level=2, register=False)
    caption(doc, "Table F5. Excel versus Python, largest absolute difference by block")
    rows = [[r["block"], str(int(r["items"])), f"{r['max_abs_difference']:.1e}"] for _, r in recon.iterrows()]
    rows.append(["All blocks", str(int(recon["items"].sum())), f"{recon['max_abs_difference'].max():.1e}"])
    table(doc, ["Block", "Items compared", "Max |Excel - Python|"], rows, [3.0, 1.6, 2.2],
          note="The workbook was recalculated headlessly in LibreOffice (an engine independent of both Excel and "
               "statsmodels) and every listed cell was compared with results.json. The item-by-item list is in "
               "output/reconciliation_excel_vs_python.csv. Differences are rounding noise at the 1e-12 level.")

    # ------------------------------------------------------------ Appendix G (landscape)
    heading(doc, "Appendix G. Python code", level=1, page_break=True)
    para(doc, "All code, in the order it runs. run_all.py runs the five steps below in sequence; config.py holds every "
              "setting (tickers, window, lags, paths).", size=12)
    for fname in ["run_all.py", "src/config.py", "src/get_data.py", "src/analysis.py", "src/build_excel.py",
                  "src/verify.py", "src/build_report.py"]:
        caption(doc, f"Listing: {fname}", register=False)
        code_block(doc, (C.ROOT / fname).read_text(encoding="utf-8"))

    # ------------------------------------------------------------ Appendix H (landscape)
    heading(doc, "Appendix H. Run log (output/run_log.txt)", level=1, page_break=True)
    para(doc, "Complete console output of python src/analysis.py: data description, summary statistics, the three "
              "regressions (statsmodels OLS summaries, robust standard errors, AutoReg cross-checks), the extra "
              "specification, sub-samples, betas by year and extreme days.", size=12)
    code_block(doc, C.RUN_LOG.read_text(encoding="utf-8"))

    # ------------------------------------------------------------ TOC lines (inserted at the anchor)
    anchor = doc.paragraphs[toc_anchor - 1]
    lines = []
    for level, text in TOC:
        if level == 3 and not re.match(r"^(Table|Figure|Listing)", text):
            continue
        pg = (page_numbers or {}).get(text, "")
        lines.append((level, text, pg))
    # build in reverse so each new paragraph is inserted right after the anchor
    for level, text, pg in reversed(lines):
        p = anchor._p
        new_p = OxmlElement("w:p"); p.addnext(new_p)
        from docx.text.paragraph import Paragraph
        np_ = Paragraph(new_p, anchor._parent)
        indent = {1: 0, 2: 0.25, 3: 0.35}[level]
        size = 12 if level == 1 else 11
        r = np_.add_run(text); set_font(r, size=size, bold=(level == 1))
        r2 = np_.add_run("\t" + str(pg)); set_font(r2, size=size, bold=(level == 1))
        pf = np_.paragraph_format
        pf.left_indent = Inches(indent); pf.space_after = Pt(0); pf.space_before = Pt(1 if level == 1 else 0)
        pf.line_spacing = 1.0
        pf.tab_stops.add_tab_stop(Inches(6.9), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    doc.save(C.REPORT_DOCX)
    return lines


def to_pdf():
    subprocess.run(["soffice", "--headless", "--norestore", "--convert-to", "pdf", "--outdir", str(C.ROOT),
                    str(C.REPORT_DOCX)], check=True, capture_output=True, timeout=600)
    assert C.REPORT_PDF.exists()


def page_index(lines):
    """Find the PDF page on which each TOC entry's heading/caption appears."""
    txt = subprocess.run(["pdftotext", "-layout", str(C.REPORT_PDF), "-"], capture_output=True,
                         text=True, check=True).stdout
    pages = txt.split("\f")
    found = {}
    for level, text, _ in lines:
        key = re.sub(r"\s+", " ", text).strip()
        for i, pg in enumerate(pages, start=1):
            flat = re.sub(r"\s+", " ", pg)
            if key in flat and (i > 1):          # page 1 is the TOC itself
                found[text] = i
                break
    return found, len(pages) - (1 if pages[-1].strip() == "" else 0)


def main():
    lines = build()
    to_pdf()
    pages, total = page_index(lines)
    missing = [t for _, t, _ in lines if t not in pages]
    if missing:
        print("WARNING: TOC entries not located:", missing)
    lines = build(page_numbers=pages)
    to_pdf()
    pages2, total2 = page_index(lines)
    drift = {t: (pages[t], pages2.get(t)) for _, t, _ in lines if pages.get(t) != pages2.get(t)}
    if drift:
        print("WARNING: page numbers moved between passes:", drift)
    print(f"Report written: {C.REPORT_DOCX.name} and {C.REPORT_PDF.name} ({total2} pages)")
    for level, text, _ in lines:
        if level == 1:
            print(f"  page {pages2.get(text)}: {text}")


if __name__ == "__main__":
    main()
