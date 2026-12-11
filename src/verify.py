"""
Step 4: independent check that the Excel workbook and the Python results agree.

1. Recalculates the workbook headlessly in LibreOffice (a different formula
   engine from both Excel and Python) and reads every computed cell back.
2. Compares each Excel statistic with the statsmodels / scipy value in
   results.json and writes output/reconciliation_excel_vs_python.csv plus a
   per-block summary (max absolute difference) used in the report appendix.
3. Exports the Summary_Stats and regression sheets to PNG images so the
   Excel output can be shown in the report appendix.

Run:  python src/verify.py
"""
import json
import shutil
import subprocess
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

import config as C

VERIFY_DIR = C.OUT_DIR / "verify"
VERIFY_DIR.mkdir(exist_ok=True)


def soffice(args, timeout=600):
    cmd = ["soffice", "--headless", "--norestore"] + args
    r = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    if r.returncode != 0:
        raise RuntimeError(r.stderr)
    return r


def recalc_with_libreoffice():
    """Round-trip the workbook through LibreOffice so every formula gets a cached value."""
    for f in VERIFY_DIR.glob("*.xlsx"):
        f.unlink()
    soffice(["--calc", "--convert-to", "xlsx", "--outdir", str(VERIFY_DIR), str(C.WORKBOOK)])
    out = VERIFY_DIR / C.WORKBOOK.name
    assert out.exists(), "LibreOffice did not produce the recalculated workbook"
    return out


def find_row(ws, label, col=1, start=1):
    for r in range(start, ws.max_row + 1):
        v = ws.cell(row=r, column=col).value
        if isinstance(v, str) and v.strip() == label:
            return r
    raise KeyError(f"label {label!r} not found in {ws.title}")


def compare(recalc_path):
    R = json.load(open(C.RESULTS_JSON))
    wb = load_workbook(recalc_path, data_only=True)
    rows = []

    def add(block, item, excel, python):
        if hasattr(excel, "date"):
            excel = str(excel.date())
        if isinstance(excel, str) or isinstance(python, str):
            diff = 0.0 if str(excel) == str(python) else float("nan")
        else:
            diff = float(excel) - float(python)
        rows.append({"block": block, "item": item, "excel": excel, "python": python, "difference": diff})

    # ---- summary statistics
    ws = wb["Summary_Stats"]
    S = R["summary"]
    items = [("Observations (trading days)", "n"), ("Mean daily return", "mean"),
             ("Standard deviation (daily)", "std"), ("t-statistic, mean = 0", "t_mean_zero"),
             ("Median daily return", "median"), ("Minimum daily return", "min"),
             ("Date of minimum", "min_date"), ("Maximum daily return", "max"), ("Date of maximum", "max_date"),
             ("Skewness (Excel SKEW)", "skew"), ("Excess kurtosis (Excel KURT)", "excess_kurt"),
             ("Days beyond 3 SD (actual)", "n_beyond_3sd"), ("Share of positive days", "pct_positive"),
             ("Annualised mean (x252)", "ann_mean"), ("Annualised volatility (x sqrt 252)", "ann_vol"),
             ("Cumulative total return, 10 years", "cum_return"), ("Compound annual growth rate", "cagr")]
    for label, key in items:
        r = find_row(ws, label)
        for col, series in [(2, "index"), (3, "stock")]:
            add("Summary statistics", f"{label} [{S[series]['label']}]", ws.cell(row=r, column=col).value, S[series][key])
    r = find_row(ws, "Correlation of daily returns")
    add("Summary statistics", "Correlation of daily returns", ws.cell(row=r, column=2).value, S["correlation"])
    r0 = find_row(ws, "Lag k") + 1
    for k in range(1, 6):
        for col, series in [(2, "index"), (3, "stock")]:
            add("Autocorrelations", f"rho({k}) [{S[series]['label']}]", ws.cell(row=r0 + k - 1, column=col).value,
                S[series]["acf"][k - 1])
    r = find_row(ws, "Ljung-Box Q(5) = N(N+2) sum rho(k)^2/(N-k)")
    for col, series in [(2, "index"), (3, "stock")]:
        add("Autocorrelations", f"Ljung-Box Q(5) [{S[series]['label']}]", ws.cell(row=r, column=col).value, S[series]["lb_ret"]["5"]["Q"])
        add("Autocorrelations", f"Ljung-Box Q(5) p-value [{S[series]['label']}]", ws.cell(row=r + 1, column=col).value, S[series]["lb_ret"]["5"]["p"])

    # ---- regressions
    def regression(sheet, py, block):
        ws = wb[sheet]
        F = py["fit"]
        add(block, "R Square", ws["B8"].value, F["r2"])
        add(block, "Adjusted R Square", ws["B9"].value, F["adj_r2"])
        add(block, "Standard Error of regression", ws["B10"].value, F["resid_std"])
        add(block, "Observations", ws["B11"].value, F["n"])
        add(block, "F statistic", ws["E15"].value, F["f"])
        add(block, "Significance F", ws["F15"].value, F["f_p"])
        add(block, "Regression SS", ws["C15"].value, F["ess"])
        add(block, "Residual SS", ws["C16"].value, F["ssr"])
        for i, row in enumerate(py["table"]):
            r = 20 + i
            nm = ws.cell(row=r, column=1).value
            add(block, f"{nm}: coefficient", ws.cell(row=r, column=2).value, row["coef"])
            add(block, f"{nm}: standard error", ws.cell(row=r, column=3).value, row["se"])
            add(block, f"{nm}: t statistic", ws.cell(row=r, column=4).value, row["t"])
            add(block, f"{nm}: p-value", ws.cell(row=r, column=5).value, row["p"])
            add(block, f"{nm}: lower 95%", ws.cell(row=r, column=6).value, row["ci_lo"])
            add(block, f"{nm}: upper 95%", ws.cell(row=r, column=7).value, row["ci_hi"])
        r = find_row(ws, "Durbin-Watson")
        add(block, "Durbin-Watson", ws.cell(row=r, column=2).value, F["dw"])
        return ws

    regression("AR5_Index", R["ar5"]["index"], f"AR(5) {C.INDEX_SHORT}")
    regression("AR5_Stock", R["ar5"]["stock"], f"AR(5) {C.STOCK_SHORT}")
    ws = regression("MarketModel", R["market_model"], "Market model")
    MM = R["market_model"]
    for label, key in [("Alpha, annualised (x252)", "alpha_annual"), ("t-statistic for beta = 1", "t_beta_eq_1"),
                       ("p-value for beta = 1", "p_beta_eq_1"), ("Idiosyncratic volatility, annualised", "idio_vol_annual")]:
        r = find_row(ws, label)
        add("Market model", label, ws.cell(row=r, column=2).value, MM[key])

    # ---- sub-samples
    ws = wb["Subsamples"]
    py = {(d["series"], d["period"]): d for d in R["subsamples"]}
    for r in range(4, 12):
        series, period = ws.cell(row=r, column=1).value, ws.cell(row=r, column=2).value
        d = py[(series, period)]
        add("Sub-sample AR(5)", f"{series} {period}: N", ws.cell(row=r, column=4).value, d["n"])
        for k in range(1, 6):
            add("Sub-sample AR(5)", f"{series} {period}: phi{k}", ws.cell(row=r, column=4 + k).value, d[f"phi{k}"])
        add("Sub-sample AR(5)", f"{series} {period}: R Square", ws.cell(row=r, column=10).value, d["r2"])
        add("Sub-sample AR(5)", f"{series} {period}: Significance F", ws.cell(row=r, column=12).value, d["f_p"])

    # ---- extreme days
    ws = wb["Extreme_Days"]
    for col0, series in [(1, "index"), (9, "stock")]:
        for k in range(1, 6):
            r = 3 + k
            for off, kind in [(1, "best"), (4, "worst")]:
                d = R["extreme_days"][series][kind][k - 1]
                add("Extreme days", f"{S[series]['label']} {kind} #{k}: date", ws.cell(row=r, column=col0 + off).value, d["date"])
                add("Extreme days", f"{S[series]['label']} {kind} #{k}: return", ws.cell(row=r, column=col0 + off + 1).value, d["ret"])

    df = pd.DataFrame(rows)
    df.to_csv(C.OUT_DIR / "reconciliation_excel_vs_python.csv", index=False)
    summary = (df.assign(absdiff=df["difference"].abs())
                 .groupby("block", sort=False)
                 .agg(items=("item", "count"), max_abs_difference=("absdiff", "max"))
                 .reset_index())
    summary.to_csv(C.OUT_DIR / "reconciliation_summary.csv", index=False)
    return df, summary


def export_sheet_images(recalc_path):
    """Values-only copies of the key sheet areas -> PDF (LibreOffice) -> PNG (pdftoppm).
    Each regression sheet is exported as two panels (SUMMARY OUTPUT, then the
    diagnostics and Python cross-check) so the text stays readable in the report."""
    src = load_workbook(recalc_path, data_only=True)
    fmt_src = load_workbook(C.WORKBOOK)          # original formatting (fonts, number formats)
    specs = [("Summary_Stats", "A1:C33", "excel_summary_stats", "portrait"),
             ("AR5_Index", "A1:G25", "excel_ar5_index_1", "landscape"),
             ("AR5_Index", "A27:G45", "excel_ar5_index_2", "landscape"),
             ("AR5_Stock", "A1:G25", "excel_ar5_stock_1", "landscape"),
             ("AR5_Stock", "A27:G45", "excel_ar5_stock_2", "landscape"),
             ("MarketModel", "A1:G21", "excel_market_model_1", "landscape"),
             ("MarketModel", "A23:G46", "excel_market_model_2", "landscape")]
    images = []
    for sheet, rng, stem, orient in specs:
        wb = Workbook(); ws = wb.active; ws.title = sheet
        s_val, s_fmt = src[sheet], fmt_src[sheet]
        for row in s_fmt[rng]:
            for cell in row:
                v = s_val[cell.coordinate].value
                t = ws[cell.coordinate]
                t.value = v
                t.font = Font(name="Calibri", size=cell.font.size or 11, bold=cell.font.bold,
                              italic=cell.font.italic, color=cell.font.color)
                t.number_format = cell.number_format
                if cell.fill and cell.fill.fgColor and cell.fill.fill_type == "solid":
                    t.fill = PatternFill("solid", fgColor=cell.fill.fgColor.rgb)
                t.alignment = Alignment(wrap_text=cell.alignment.wrap_text, horizontal=cell.alignment.horizontal)
        for col in "ABCDEFG":
            ws.column_dimensions[col].width = s_fmt.column_dimensions[col].width
        r0, r1 = int(rng.split(":")[0][1:]), int(rng.split(":")[1][1:])
        for r in range(r0, r1 + 1):
            ws.row_dimensions[r].height = 13.5        # compact rows so two panels fit on a page
        ws.print_options.gridLines = True; ws.print_options.headings = True
        ws.page_setup.orientation = orient; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_area = rng
        tmp = VERIFY_DIR / f"{stem}.xlsx"
        wb.save(tmp)
        soffice(["--calc", "--convert-to", "pdf", "--outdir", str(VERIFY_DIR), str(tmp)])
        pdf = VERIFY_DIR / f"{stem}.pdf"
        png_stem = C.FIG_DIR / stem
        subprocess.run(["pdftoppm", "-png", "-r", "220", "-singlefile", str(pdf), str(png_stem)], check=True)
        png = png_stem.with_suffix(".png")
        crop_whitespace(png)
        images.append(png)
    for old in ("excel_ar5_index.png", "excel_ar5_stock.png", "excel_market_model.png"):
        (C.FIG_DIR / old).unlink(missing_ok=True)
    return images


def crop_whitespace(png, margin=18):
    """Trim the blank page margins around the printed sheet."""
    from PIL import Image, ImageChops
    im = Image.open(png).convert("RGB")
    bg = Image.new("RGB", im.size, (255, 255, 255))
    bbox = ImageChops.difference(im, bg).getbbox()
    if bbox:
        l, t, r, b = bbox
        im.crop((max(0, l - margin), max(0, t - margin), min(im.width, r + margin), min(im.height, b + margin))).save(png)


def main():
    recalc = recalc_with_libreoffice()
    df, summary = compare(recalc)
    print("Excel (LibreOffice recalculation) versus Python, max |difference| per block:")
    print(summary.to_string(index=False))
    worst = df.assign(a=df["difference"].abs()).sort_values("a", ascending=False).head(3)
    print("\nThree largest differences:")
    print(worst[["block", "item", "excel", "python", "difference"]].to_string(index=False))
    assert df["difference"].abs().max() < 1e-6, "Excel and Python disagree beyond tolerance"
    imgs = export_sheet_images(recalc)
    print("\nSheet images:", ", ".join(p.name for p in imgs))


if __name__ == "__main__":
    main()
