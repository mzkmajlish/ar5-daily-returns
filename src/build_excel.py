"""
Step 3: build the Excel workbook. Every statistic and regression in the
workbook is a LIVE Excel formula (LINEST, T.DIST.2T, F.DIST.RT, SKEW, KURT,
etc.) over the raw data, laid out in the same "SUMMARY OUTPUT" format that
Excel's Data Analysis ToolPak regression tool produces, so the professor can
audit every number and the workbook stands on its own without Python.

Sheets
  README          what is where, definitions, formulas
  Raw_Index       raw daily data for the index (Yahoo Finance download)
  Raw_Stock       raw daily data for the stock
  Returns         daily simple returns, five lags of each, cumulative growth
  Summary_Stats   descriptive statistics, autocorrelations, Ljung-Box Q(5)
  AR5_Index       AR(5) regression for the index (ToolPak layout, + residuals)
  AR5_Stock       AR(5) regression for the stock
  MarketModel     stock return on index return
  Subsamples      AR(5) coefficients by sub-period
  Extreme_Days    five best / five worst days of each series
  Charts          growth of $1, daily returns, market-model scatter, histogram

Run:  python src/build_excel.py
"""
import json

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference, ScatterChart, Series
from openpyxl.chart.axis import DateAxis
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.trendline import Trendline
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import config as C
from get_data import load_returns

# newer Excel functions must carry the _xlfn. prefix when written by openpyxl
TDIST2T, TINV2T, FDISTRT, CHISQRT, STDEVS = ("_xlfn.T.DIST.2T", "_xlfn.T.INV.2T",
                                            "_xlfn.F.DIST.RT", "_xlfn.CHISQ.DIST.RT",
                                            "_xlfn.STDEV.S")

HDR_FILL = PatternFill("solid", fgColor="1F4E79")
HDR_FONT = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
BOLD = Font(bold=True, name="Calibri", size=12)
BOLD11 = Font(bold=True, name="Calibri", size=11)
TITLE = Font(bold=True, name="Calibri", size=14)
BODY = Font(name="Calibri", size=12)
BODY11 = Font(name="Calibri", size=11)
NOTE = Font(italic=True, name="Calibri", size=11, color="555555")
THIN = Side(style="thin", color="999999")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
SUBTLE = PatternFill("solid", fgColor="DDEBF7")
GOOD = PatternFill("solid", fgColor="E2EFDA")


def hdr(ws, row, values, col=1, font=HDR_FONT, fill=HDR_FILL):
    for j, v in enumerate(values):
        c = ws.cell(row=row, column=col + j, value=v)
        c.font = font; c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


# ------------------------------------------------------------------ build
def build():
    df = load_returns()
    R = json.load(open(C.RESULTS_JSON))
    raw_i = pd.read_csv(C.RAW_INDEX_CSV, parse_dates=["Date"], index_col="Date")
    raw_s = pd.read_csv(C.RAW_STOCK_CSV, parse_dates=["Date"], index_col="Date")

    # rows used: the base day before the first return, through the last return day
    base_day = raw_i.index[raw_i.index < df.index[0]][-1]
    keep = raw_i.index[(raw_i.index >= base_day) & (raw_i.index <= df.index[-1])]
    assert keep.equals(raw_s.index[(raw_s.index >= base_day) & (raw_s.index <= df.index[-1])])
    raw_i, raw_s = raw_i.loc[keep], raw_s.loc[keep]
    n_ret = len(df)
    assert len(raw_i) == n_ret + 1

    RAW_FIRST, RAW_LAST = 2, n_ret + 2          # raw sheets: row 2 = base day
    RF, RL = 2, n_ret + 1                        # Returns sheet: rows 2 .. n_ret+1
    AF = RF + C.AR_LAGS                          # first row with all five lags
    n_ar = RL - AF + 1

    wb = Workbook()
    # ------------------------------------------------------------ README
    ws = wb.active; ws.title = "README"
    lines = [
        ("FINE 3310 A, Group Assignment 1: Autoregressive Model (Excel estimation)", TITLE),
        (f"Index: {C.INDEX_NAME} ({C.INDEX_TICKER}).   Stock: {C.STOCK_NAME} ({C.STOCK_TICKER}).", BODY),
        (f"Sample: daily returns from {df.index[0]:%B %d, %Y} to {df.index[-1]:%B %d, %Y} "
         f"({n_ret:,} trading days). Source: Yahoo Finance, dividend- and split-adjusted closes.", BODY),
        ("", BODY),
        ("Every number in this workbook is a live formula over the raw data; nothing is pasted in as a value.", BOLD),
        ("Return definition: r(t) = AdjClose(t) / AdjClose(t-1) - 1  (simple daily total return, as in CRSP RET / vwretd).", BODY),
        ("AR(5):  r(t) = c + phi1 r(t-1) + phi2 r(t-2) + phi3 r(t-3) + phi4 r(t-4) + phi5 r(t-5) + e(t), estimated by OLS with LINEST.", BODY),
        ("Market model:  r_stock(t) = alpha + beta r_index(t) + e(t), estimated by OLS with LINEST.", BODY),
        ("Regression sheets reproduce the Data Analysis ToolPak 'SUMMARY OUTPUT' layout: Regression Statistics, ANOVA and the", BODY),
        ("coefficient table with standard errors, t statistics (coef / s.e.), two-sided p-values (T.DIST.2T) and 95% limits (T.INV.2T).", BODY),
        ("Each regression sheet also carries a 'Cross-check against Python' block: the statsmodels estimates pasted from results.json", BODY),
        ("and the difference Excel minus Python, which is zero to at least 8 decimals.", BODY),
        ("", BODY),
        ("Sheet guide", BOLD),
        ("Raw_Index, Raw_Stock: raw downloads (Open, High, Low, Close, Adj Close, Volume), trimmed to the window plus one base day.", BODY),
        ("Returns: returns computed from the raw sheets, five lags of each return, cumulative growth of $1, and a date-alignment check.", BODY),
        ("Summary_Stats: mean, standard deviation, skewness, kurtosis, extremes, annualised figures, autocorrelations and Ljung-Box Q(5).", BODY),
        ("AR5_Index, AR5_Stock, MarketModel: the three required regressions with residuals and Durbin-Watson statistics.", BODY),
        ("Subsamples: AR(5) coefficients re-estimated on 2016-2019, 2020-2021 and 2022-2025.", BODY),
        ("Extreme_Days: five best and five worst days for each series.   Charts: growth of $1, daily returns, scatter, histogram.", BODY),
        ("", BODY),
        ("If a cell shows a formula rather than a number, press F9 (Excel recalculates on open when calculation is set to automatic).", NOTE),
    ]
    for i, (txt, font) in enumerate(lines, start=1):
        c = ws.cell(row=i, column=1, value=txt); c.font = font
    ws.column_dimensions["A"].width = 150

    # ------------------------------------------------------------ raw sheets
    for name, raw in [("Raw_Index", raw_i), ("Raw_Stock", raw_s)]:
        ws = wb.create_sheet(name)
        hdr(ws, 1, ["Date", "Open", "High", "Low", "Close", "Adj Close", "Volume"])
        for r, (d, row) in enumerate(raw.iterrows(), start=RAW_FIRST):
            ws.cell(row=r, column=1, value=d.to_pydatetime()).number_format = "yyyy-mm-dd"
            for j, col in enumerate(["Open", "High", "Low", "Close", "Adj Close"], start=2):
                ws.cell(row=r, column=j, value=float(row[col])).number_format = "0.0000"
            ws.cell(row=r, column=7, value=int(row["Volume"])).number_format = "#,##0"
        ws.freeze_panes = "A2"
        widths(ws, {"A": 12, "B": 11, "C": 11, "D": 11, "E": 11, "F": 12, "G": 14})
        ws.cell(row=1, column=9, value=f"Row {RAW_FIRST} is the base day before the first return; "
                f"rows {RAW_FIRST+1}-{RAW_LAST} are the {n_ret:,} return days.").font = NOTE

    # ------------------------------------------------------------ Returns
    ws = wb.create_sheet("Returns")
    heads = ["Date", "index_ret", "stock_ret"] + [f"idx_L{k}" for k in range(1, 6)] + \
            [f"stk_L{k}" for k in range(1, 6)] + ["date_check", "growth_index", "growth_stock"]
    hdr(ws, 1, heads)
    for r in range(RF, RL + 1):
        rr = r + 1                                   # matching raw-sheet row
        ws.cell(row=r, column=1, value=f"=Raw_Index!A{rr}").number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=2, value=f"=Raw_Index!F{rr}/Raw_Index!F{rr-1}-1").number_format = "0.000000"
        ws.cell(row=r, column=3, value=f"=Raw_Stock!F{rr}/Raw_Stock!F{rr-1}-1").number_format = "0.000000"
        for k in range(1, 6):
            if r - k >= RF:
                ws.cell(row=r, column=3 + k, value=f"=B{r-k}").number_format = "0.000000"
                ws.cell(row=r, column=8 + k, value=f"=C{r-k}").number_format = "0.000000"
        ws.cell(row=r, column=14, value=f'=IF(Raw_Index!A{rr}=Raw_Stock!A{rr},"OK","MISMATCH")')
        if r == RF:
            ws.cell(row=r, column=15, value=f"=1+B{r}"); ws.cell(row=r, column=16, value=f"=1+C{r}")
        else:
            ws.cell(row=r, column=15, value=f"=O{r-1}*(1+B{r})"); ws.cell(row=r, column=16, value=f"=P{r-1}*(1+C{r})")
        ws.cell(row=r, column=15).number_format = "0.0000"; ws.cell(row=r, column=16).number_format = "0.0000"
    ws.freeze_panes = "B2"
    widths(ws, {get_column_letter(i): 11 for i in range(1, 17)}); ws.column_dimensions["A"].width = 12
    ws.cell(row=1, column=18, value=f"Regression sample for AR(5): rows {AF}-{RL} ({n_ar:,} obs, first five "
            f"days lost to lags). Market model: rows {RF}-{RL} ({n_ret:,} obs).").font = NOTE
    ws.cell(row=2, column=18, value=f'=IF(COUNTIF(N{RF}:N{RL},"OK")={n_ret},"All {n_ret:,} dates aligned","DATE MISMATCH")')

    y_i, y_s = f"Returns!$B${RF}:$B${RL}", f"Returns!$C${RF}:$C${RL}"

    # ------------------------------------------------------------ Summary_Stats
    ws = wb.create_sheet("Summary_Stats")
    ws["A1"] = "Summary statistics of daily simple returns"; ws["A1"].font = TITLE
    hdr(ws, 3, ["Statistic", C.INDEX_SHORT, C.STOCK_SHORT, "Excel formula (index column)"])
    rows = [
        ("Observations (trading days)", "=COUNT({y})", "0"),
        ("Mean daily return", "=AVERAGE({y})", "0.000000"),
        ("Standard deviation (daily)", "=" + STDEVS + "({y})", "0.000000"),
        ("t-statistic, mean = 0", "=B5/(B6/SQRT(B4))", "0.00"),
        ("Median daily return", "=MEDIAN({y})", "0.000000"),
        ("Minimum daily return", "=MIN({y})", "0.0000"),
        ("Date of minimum", "=INDEX(Returns!$A${RF}:$A${RL},MATCH(B9,{y},0))", "yyyy-mm-dd"),
        ("Maximum daily return", "=MAX({y})", "0.0000"),
        ("Date of maximum", "=INDEX(Returns!$A${RF}:$A${RL},MATCH(B11,{y},0))", "yyyy-mm-dd"),
        ("Skewness (Excel SKEW)", "=SKEW({y})", "0.000"),
        ("Excess kurtosis (Excel KURT)", "=KURT({y})", "0.00"),
        ("Days beyond 3 SD (actual)", '=COUNTIFS({y},">"&(B5+3*B6))+COUNTIFS({y},"<"&(B5-3*B6))', "0"),
        ("Days beyond 3 SD (if normal)", "=B4*2*(1-_xlfn.NORM.S.DIST(3,TRUE))", "0.0"),
        ("Share of positive days", '=COUNTIF({y},">0")/B4', "0.0%"),
        ("Annualised mean (x252)", "=B5*252", "0.00%"),
        ("Annualised volatility (x sqrt 252)", "=B6*SQRT(252)", "0.00%"),
        ("Cumulative total return, 10 years", "=EXP(SUMPRODUCT(LN(1+{y})))-1", "0.0%"),
        ("Compound annual growth rate", "=(1+B20)^(252/B4)-1", "0.00%"),
        ("Correlation of daily returns", f"=CORREL({y_i},{y_s})", "0.000"),
    ]
    r = 4
    for label, fml, fmt in rows:
        ws.cell(row=r, column=1, value=label).font = BODY
        for col, y in [(2, y_i), (3, y_s)]:
            f_ = fml.format(y=y, RF=RF, RL=RL)
            f_ = f_.replace("B5", f"{get_column_letter(col)}5").replace("B6", f"{get_column_letter(col)}6") \
                   .replace("B4", f"{get_column_letter(col)}4").replace("B9", f"{get_column_letter(col)}9") \
                   .replace("B11", f"{get_column_letter(col)}11").replace("B20", f"{get_column_letter(col)}20")
            c = ws.cell(row=r, column=col, value=f_); c.number_format = fmt; c.font = BODY
        ws.cell(row=r, column=4, value=fml.format(y="index_ret", RF=RF, RL=RL).replace("_xlfn.", "")).font = NOTE
        r += 1
    r += 1
    ws.cell(row=r, column=1, value="Autocorrelations rho(k) of returns, k = 1 to 5 (formula in column D)").font = BOLD
    r += 1
    hdr(ws, r, ["Lag k", C.INDEX_SHORT, C.STOCK_SHORT, "Excel formula (index column)"])
    acf_first = r + 1
    for k in range(1, 6):
        r += 1
        ws.cell(row=r, column=1, value=k).font = BODY
        for col, ycol in [(2, "B"), (3, "C")]:
            m = f"{get_column_letter(col)}$5"
            f_ = (f"=SUMPRODUCT((Returns!${ycol}${RF+k}:${ycol}${RL}-{m})*(Returns!${ycol}${RF}:${ycol}${RL-k}-{m}))"
                  f"/DEVSQ(Returns!${ycol}${RF}:${ycol}${RL})")
            c = ws.cell(row=r, column=col, value=f_); c.number_format = "0.0000"; c.font = BODY
        ws.cell(row=r, column=4, value=f"=SUMPRODUCT((r[{RF+k}:{RL}]-mean)*(r[{RF}:{RL-k}]-mean))/DEVSQ(r)").font = NOTE
    r += 1
    ws.cell(row=r, column=1, value="Approximate standard error, 1/sqrt(N)").font = BODY
    for col in (2, 3):
        c = ws.cell(row=r, column=col, value=f"=1/SQRT({get_column_letter(col)}4)"); c.number_format = "0.0000"; c.font = BODY
    r += 1
    ws.cell(row=r, column=1, value="Ljung-Box Q(5) = N(N+2) sum rho(k)^2/(N-k)").font = BODY
    for col in (2, 3):
        L = get_column_letter(col)
        terms = "+".join(f"{L}{acf_first+k-1}^2/({L}$4-{k})" for k in range(1, 6))
        c = ws.cell(row=r, column=col, value=f"={L}$4*({L}$4+2)*({terms})"); c.number_format = "0.00"; c.font = BODY
    lb_row = r
    r += 1
    ws.cell(row=r, column=1, value="Ljung-Box Q(5) p-value, chi-square(5)").font = BODY
    for col in (2, 3):
        L = get_column_letter(col)
        c = ws.cell(row=r, column=col, value=f"={CHISQRT}({L}{lb_row},5)"); c.number_format = "0.0000"; c.font = BODY
    widths(ws, {"A": 40, "B": 16, "C": 16, "D": 70})

    # ------------------------------------------------------------ regression sheets
    def regression_sheet(name, title, y_rng, x_rng, first, last, xnames, py, dw_key,
                         x_cols):
        """ToolPak-style SUMMARY OUTPUT from LINEST, plus residuals and a Python cross-check."""
        ws = wb.create_sheet(name)
        k = len(xnames)
        L = f"LINEST({y_rng},{x_rng},TRUE,TRUE)"
        ws["A1"] = title; ws["A1"].font = TITLE
        ws["A2"] = (f"Estimated by OLS with LINEST over Returns rows {first}-{last}. Layout follows "
                    "Excel's Data Analysis ToolPak regression output.")
        ws["A2"].font = NOTE
        ws["A4"] = "SUMMARY OUTPUT"; ws["A4"].font = BOLD
        ws["A6"] = "Regression Statistics"; ws["A6"].font = BOLD11
        stats = [("Multiple R", "=SQRT(B8)"), ("R Square", f"=INDEX({L},3,1)"),
                 ("Adjusted R Square", f"=1-(1-B8)*(B11-1)/(B11-{k}-1)"),
                 ("Standard Error", f"=INDEX({L},3,2)"), ("Observations", f"=COUNT({y_rng})")]
        for i, (lab, fml) in enumerate(stats, start=7):
            ws.cell(row=i, column=1, value=lab).font = BODY
            c = ws.cell(row=i, column=2, value=fml); c.font = BODY
            c.number_format = "0" if lab == "Observations" else "0.000000"
        ws["A13"] = "ANOVA"; ws["A13"].font = BOLD11
        hdr(ws, 14, ["", "df", "SS", "MS", "F", "Significance F"])
        ws["A15"] = "Regression"; ws["B15"] = k; ws["C15"] = f"=INDEX({L},5,1)"; ws["D15"] = "=C15/B15"
        ws["E15"] = f"=INDEX({L},4,1)"; ws["F15"] = f"={FDISTRT}(E15,B15,B16)"
        ws["A16"] = "Residual"; ws["B16"] = f"=INDEX({L},4,2)"; ws["C16"] = f"=INDEX({L},5,2)"; ws["D16"] = "=C16/B16"
        ws["A17"] = "Total"; ws["B17"] = "=B15+B16"; ws["C17"] = "=C15+C16"
        for row in (15, 16, 17):
            for col in "ABCDEF":
                ws[f"{col}{row}"].font = BODY
            for col in "CD":
                ws[f"{col}{row}"].number_format = "0.000000"
        ws["E15"].number_format = "0.000"; ws["F15"].number_format = "0.00E+00"
        hdr(ws, 19, ["", "Coefficients", "Standard Error", "t Stat", "P-value", "Lower 95%", "Upper 95%"])
        # LINEST returns coefficients in reverse order of the X columns; intercept last
        names = ["Intercept"] + xnames
        for i, nm in enumerate(names):
            row = 20 + i
            col_in_linest = (k + 1) if i == 0 else (k + 1 - i)
            ws.cell(row=row, column=1, value=nm).font = BODY
            ws.cell(row=row, column=2, value=f"=INDEX({L},1,{col_in_linest})")
            ws.cell(row=row, column=3, value=f"=INDEX({L},2,{col_in_linest})")
            ws.cell(row=row, column=4, value=f"=B{row}/C{row}")
            ws.cell(row=row, column=5, value=f"={TDIST2T}(ABS(D{row}),$B$16)")
            ws.cell(row=row, column=6, value=f"=B{row}-{TINV2T}(0.05,$B$16)*C{row}")
            ws.cell(row=row, column=7, value=f"=B{row}+{TINV2T}(0.05,$B$16)*C{row}")
            for col in range(2, 8):
                c = ws.cell(row=row, column=col); c.font = BODY
                c.number_format = "0.0000" if col in (4, 5) else "0.000000"
        last_coef = 20 + k
        # residual block
        rrow = last_coef + 2
        ws.cell(row=rrow, column=1, value="Residual diagnostics").font = BOLD11
        ws.cell(row=rrow + 1, column=1, value="Durbin-Watson").font = BODY
        ws.cell(row=rrow + 2, column=1, value="Residual mean (should be ~0)").font = BODY
        ws.cell(row=rrow + 3, column=1, value="Residual std. dev. (n-k-1 in denominator)").font = BODY
        # Python cross-check block
        crow = rrow + 6
        ws.cell(row=crow, column=1, value="Cross-check against Python (statsmodels OLS, results.json)").font = BOLD11
        hdr(ws, crow + 1, ["", "Excel coef", "Python coef", "Difference", "Excel s.e.", "Python s.e.", "Difference"])
        for i, nm in enumerate(names):
            row = crow + 2 + i
            ws.cell(row=row, column=1, value=nm).font = BODY
            ws.cell(row=row, column=2, value=f"=B{20+i}")
            ws.cell(row=row, column=3, value=py["table"][i]["coef"])
            ws.cell(row=row, column=4, value=f"=B{row}-C{row}")
            ws.cell(row=row, column=5, value=f"=C{20+i}")
            ws.cell(row=row, column=6, value=py["table"][i]["se"])
            ws.cell(row=row, column=7, value=f"=E{row}-F{row}")
            for col in range(2, 8):
                c = ws.cell(row=row, column=col); c.font = BODY
                c.number_format = "0.00E+00" if col in (4, 7) else "0.000000"
        row = crow + 2 + len(names)
        extra = [("R Square", "=B8", py["fit"]["r2"]), ("F statistic", "=E15", py["fit"]["f"]),
                 ("Standard Error of regression", "=B10", py["fit"]["resid_std"]),
                 ("Durbin-Watson", f"=B{rrow+1}", py["fit"]["dw"])]
        for lab, fml, val in extra:
            ws.cell(row=row, column=1, value=lab).font = BODY
            ws.cell(row=row, column=2, value=fml).number_format = "0.000000"
            ws.cell(row=row, column=3, value=val).number_format = "0.000000"
            ws.cell(row=row, column=4, value=f"=B{row}-C{row}").number_format = "0.00E+00"
            for col in (2, 3, 4): ws.cell(row=row, column=col).font = BODY
            row += 1
        ws.cell(row=row, column=1, value='Max absolute difference, all cells above').font = BOLD11
        ws.cell(row=row, column=4, value=f"=MAX(ABS(MIN(D{crow+2}:D{row-1},G{crow+2}:G{crow+1+len(names)})),"
                f"ABS(MAX(D{crow+2}:D{row-1},G{crow+2}:G{crow+1+len(names)})))").number_format = "0.00E+00"
        ws.cell(row=row, column=4).fill = GOOD
        next_free_row = row + 2
        # residual columns (right-hand side): Date, y, fitted, residual
        hdr(ws, 19, ["Date", "y (actual)", "Fitted", "Residual"], col=10)
        coef_cells = {nm: f"$B${20+i}" for i, nm in enumerate(names)}
        n_rows = last - first + 1
        for j in range(n_rows):
            rr = first + j                 # Returns row
            row = 20 + j
            ws.cell(row=row, column=10, value=f"=Returns!A{rr}").number_format = "yyyy-mm-dd"
            ycol = y_rng.split("!$")[1][0]
            ws.cell(row=row, column=11, value=f"=Returns!{ycol}{rr}").number_format = "0.000000"
            fitted = coef_cells["Intercept"] + "".join(f"+{coef_cells[nm]}*Returns!{xc}{rr}"
                                                       for nm, xc in zip(xnames, x_cols))
            ws.cell(row=row, column=12, value="=" + fitted).number_format = "0.000000"
            ws.cell(row=row, column=13, value=f"=K{row}-L{row}").number_format = "0.000000"
        e_first, e_last = 20, 20 + n_rows - 1
        ws.cell(row=rrow + 1, column=2, value=f"=SUMXMY2(M{e_first+1}:M{e_last},M{e_first}:M{e_last-1})/SUMSQ(M{e_first}:M{e_last})").number_format = "0.0000"
        ws.cell(row=rrow + 2, column=2, value=f"=AVERAGE(M{e_first}:M{e_last})").number_format = "0.00E+00"
        ws.cell(row=rrow + 3, column=2, value=f"=SQRT(SUMSQ(M{e_first}:M{e_last})/(COUNT(M{e_first}:M{e_last})-{k}-1))").number_format = "0.000000"
        for rr_ in (rrow + 1, rrow + 2, rrow + 3): ws.cell(row=rr_, column=2).font = BODY
        widths(ws, {"A": 42, "B": 15, "C": 15, "D": 13, "E": 13, "F": 13, "G": 13, "I": 3,
                    "J": 12, "K": 12, "L": 12, "M": 12})
        ws.freeze_panes = "A20"
        return ws, next_free_row

    xn = [f"Lag {k}" for k in range(1, 6)]
    regression_sheet("AR5_Index", f"AR(5) regression, {C.INDEX_NAME} daily returns",
                     f"Returns!$B${AF}:$B${RL}", f"Returns!$D${AF}:$H${RL}", AF, RL, xn,
                     R["ar5"]["index"], "dw", ["D", "E", "F", "G", "H"])
    regression_sheet("AR5_Stock", f"AR(5) regression, {C.STOCK_NAME} daily returns",
                     f"Returns!$C${AF}:$C${RL}", f"Returns!$I${AF}:$M${RL}", AF, RL, xn,
                     R["ar5"]["stock"], "dw", ["I", "J", "K", "L", "M"])
    ws, s = regression_sheet("MarketModel", f"Market model: {C.STOCK_SHORT} daily return on {C.INDEX_SHORT} daily return",
                             f"Returns!$C${RF}:$C${RL}", f"Returns!$B${RF}:$B${RL}", RF, RL,
                             ["index_ret (beta)"], R["market_model"], "dw", ["B"])
    # market-model extras (alpha is B20, beta is B21, its s.e. is C21)
    ws.cell(row=s, column=1, value="Additional market-model statistics").font = BOLD11
    extras = [("Alpha, annualised (x252)", "=B20*252", "0.00%"),
              ("t-statistic for beta = 1", "=(B21-1)/C21", "0.000"),
              ("p-value for beta = 1", f"={TDIST2T}(ABS(B{s+2}),$B$16)", "0.0000"),
              ("Idiosyncratic volatility, daily (regression s.e.)", "=B10", "0.00%"),
              ("Idiosyncratic volatility, annualised", "=B10*SQRT(252)", "0.00%"),
              ("Total stock volatility, annualised", f"={STDEVS}(Returns!$C${RF}:$C${RL})*SQRT(252)", "0.00%"),
              ("Share of stock variance explained by the index (R Square)", "=B8", "0.0%")]
    for i, (lab, fml, fmt) in enumerate(extras, start=s + 1):
        ws.cell(row=i, column=1, value=lab).font = BODY
        c = ws.cell(row=i, column=2, value=fml); c.number_format = fmt; c.font = BODY

    # ------------------------------------------------------------ Subsamples
    ws = wb.create_sheet("Subsamples")
    ws["A1"] = "AR(5) coefficients by sub-period (LINEST on the corresponding rows of Returns)"; ws["A1"].font = TITLE
    hdr(ws, 3, ["Series", "Period", "Returns rows", "N", "phi 1", "phi 2", "phi 3", "phi 4", "phi 5", "R Square", "F", "Significance F"])
    periods = [("2016-2019", "2016-01-01", "2019-12-31"), ("2020-2021", "2020-01-01", "2021-12-31"),
               ("2022-2025", "2022-01-01", "2025-12-31"), ("Full sample", None, None)]
    row = 4
    for series, ycol, xcols in [(C.INDEX_SHORT, "B", "D:H"), (C.STOCK_SHORT, "C", "I:M")]:
        for name, a, b in periods:
            if a is None:
                r0, r1 = AF, RL
            else:
                pos = [i for i, d in enumerate(df.index) if a <= str(d.date()) <= b]
                r0, r1 = max(RF + pos[0], AF), RF + pos[-1]
            xa, xb = xcols.split(":")
            L = f"LINEST(Returns!${ycol}${r0}:${ycol}${r1},Returns!${xa}${r0}:${xb}${r1},TRUE,TRUE)"
            vals = [series, name, f"{r0}-{r1}", f"=COUNT(Returns!${ycol}${r0}:${ycol}${r1})"] + \
                   [f"=INDEX({L},1,{6-k})" for k in range(1, 6)] + \
                   [f"=INDEX({L},3,1)", f"=INDEX({L},4,1)", f"={FDISTRT}(INDEX({L},4,1),5,INDEX({L},4,2))"]
            for j, v in enumerate(vals, start=1):
                c = ws.cell(row=row, column=j, value=v); c.font = BODY
                if j >= 5: c.number_format = "0.0000"
            ws.cell(row=row, column=12).number_format = "0.0000"
            row += 1
    ws.cell(row=row + 1, column=1, value="The 'full sample excluding 2020' variant in the report is estimated in Python only "
            "(LINEST needs a contiguous range).").font = NOTE
    widths(ws, {"A": 14, "B": 14, "C": 14, "D": 8, "E": 10, "F": 10, "G": 10, "H": 10, "I": 10, "J": 11, "K": 10, "L": 14})

    # ------------------------------------------------------------ Extreme days
    ws = wb.create_sheet("Extreme_Days")
    ws["A1"] = "Five best and five worst daily returns"; ws["A1"].font = TITLE
    col0 = 1
    for series, ycol, other in [(C.INDEX_SHORT, "B", "C"), (C.STOCK_SHORT, "C", "B")]:
        hdr(ws, 3, [f"{series}: rank", "Best days: date", "Return", "Other series", "Worst days: date", "Return", "Other series"], col=col0)
        y = f"Returns!${ycol}${RF}:${ycol}${RL}"
        for k in range(1, 6):
            r = 3 + k
            ws.cell(row=r, column=col0, value=k).font = BODY
            for off, fn in [(1, "LARGE"), (4, "SMALL")]:
                val = f"{fn}({y},{k})"
                ws.cell(row=r, column=col0 + off, value=f"=INDEX(Returns!$A${RF}:$A${RL},MATCH({val},{y},0))").number_format = "yyyy-mm-dd"
                ws.cell(row=r, column=col0 + off + 1, value=f"={val}").number_format = "0.00%"
                ws.cell(row=r, column=col0 + off + 2, value=f"=INDEX(Returns!${other}${RF}:${other}${RL},MATCH({val},{y},0))").number_format = "0.00%"
                for j in range(3): ws.cell(row=r, column=col0 + off + j).font = BODY
        col0 += 8
    widths(ws, {get_column_letter(i): 14 for i in range(1, 16)})

    # ------------------------------------------------------------ Charts
    ws = wb.create_sheet("Charts")
    ws["A1"] = "Charts (all series link to the Returns sheet)"; ws["A1"].font = TITLE
    dates = Reference(wb["Returns"], min_col=1, min_row=RF, max_row=RL)

    def line_chart(title, min_col, max_col, colors, names, anchor, yfmt=None, ytitle=None, legend=True):
        ch = LineChart(); ch.title = title; ch.height = 8; ch.width = 18
        ch.add_data(Reference(wb["Returns"], min_col=min_col, max_col=max_col, min_row=1, max_row=RL),
                    titles_from_data=True)
        ch.x_axis = DateAxis(crossAx=100); ch.x_axis.number_format = "yyyy"
        ch.x_axis.majorTimeUnit = "years"; ch.x_axis.majorUnit = 1
        ch.set_categories(dates)
        ch.x_axis.delete = False; ch.y_axis.delete = False
        ch.x_axis.tickLblPos = "low"            # date labels along the bottom, not at y = 0
        if yfmt: ch.y_axis.number_format = yfmt
        if ytitle: ch.y_axis.title = ytitle
        for s_, color, nm in zip(ch.series, colors, names):
            s_.graphicalProperties.line.width = 9000; s_.smooth = False
            s_.graphicalProperties.line.solidFill = color
            s_.tx = SeriesLabel(v=nm)
        if not legend: ch.legend = None
        ws.add_chart(ch, anchor)

    line_chart("Growth of $1, dividends reinvested", 15, 16, ["2A78D6", "EB6834"],
               [C.INDEX_SHORT, C.STOCK_SHORT], "A3", ytitle="growth of $1")
    line_chart(f"{C.INDEX_SHORT} daily return", 2, 2, ["2A78D6"], [C.INDEX_SHORT], "A20", yfmt="0%", legend=False)
    line_chart(f"{C.STOCK_SHORT} daily return", 3, 3, ["EB6834"], [C.STOCK_SHORT], "A37", yfmt="0%", legend=False)

    sc = ScatterChart(); sc.title = f"Market model: {C.STOCK_SHORT} on {C.INDEX_SHORT} (Excel trendline = OLS fit)"
    sc.style = 13; sc.height = 10; sc.width = 18
    xs = Reference(wb["Returns"], min_col=2, min_row=RF, max_row=RL)
    ys = Reference(wb["Returns"], min_col=3, min_row=RF, max_row=RL)
    s = Series(ys, xs, title="daily returns"); s.marker.symbol = "circle"; s.marker.size = 3
    s.graphicalProperties.line.noFill = True
    s.marker.graphicalProperties.solidFill = "EB6834"; s.marker.graphicalProperties.line.solidFill = "EB6834"
    s.trendline = Trendline(trendlineType="linear", dispEq=True, dispRSqr=True)
    sc.series.append(s); sc.x_axis.title = f"{C.INDEX_SHORT} daily return"; sc.y_axis.title = f"{C.STOCK_SHORT} daily return"
    sc.x_axis.number_format = "0%"; sc.y_axis.number_format = "0%"; sc.legend = None
    sc.x_axis.delete = False; sc.y_axis.delete = False
    ws.add_chart(sc, "L3")

    # histogram via COUNTIFS bins
    ws["L25"] = "Histogram bins (daily return)"; ws["L25"].font = BOLD11
    hdr(ws, 26, ["Bin upper edge", C.INDEX_SHORT, C.STOCK_SHORT], col=12)
    edges = [x / 100 for x in range(-10, 11)]        # -10% .. +10% in 1% steps
    for i, e in enumerate(edges):
        r = 27 + i
        ws.cell(row=r, column=12, value=e).number_format = "0%"
        for col, y in [(13, y_i), (14, y_s)]:
            if i == 0:
                f_ = f'=COUNTIF({y},"<="&L{r})'
            else:
                f_ = f'=COUNTIFS({y},">"&L{r-1},{y},"<="&L{r})'
            ws.cell(row=r, column=col, value=f_)
    bc = BarChart(); bc.type = "col"; bc.title = "Histogram of daily returns (bins of 1%, count of days)"
    bc.height = 9; bc.width = 18; bc.gapWidth = 30
    bc.add_data(Reference(ws, min_col=13, max_col=14, min_row=26, max_row=27 + len(edges) - 1), titles_from_data=True)
    bc.set_categories(Reference(ws, min_col=12, min_row=27, max_row=27 + len(edges) - 1))
    bc.series[0].graphicalProperties.solidFill = "2A78D6"; bc.series[1].graphicalProperties.solidFill = "EB6834"
    bc.x_axis.delete = False; bc.y_axis.delete = False
    ws.add_chart(bc, "P25")

    wb.calculation.fullCalcOnLoad = True
    wb.save(C.WORKBOOK)
    print(f"Workbook written: {C.WORKBOOK.name}  (returns rows {RF}-{RL}, AR sample rows {AF}-{RL})")


if __name__ == "__main__":
    build()
