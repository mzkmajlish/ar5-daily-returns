"""
FINE 3310 A, Group Assignment 1 (Autoregressive Model)
Central configuration: tickers, sample window, paths, and model settings.

Everything else in the project (data download, analysis, Excel workbook,
report) reads its settings from this one file, so changing the stock or the
sample window here and re-running run_all.py regenerates every output.
"""
from pathlib import Path

# ---------------------------------------------------------------- paths
ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
OUT_DIR = ROOT / "output"
FIG_DIR = OUT_DIR / "figures"
TAB_DIR = OUT_DIR / "tables"
for _d in (DATA_DIR, FIG_DIR, TAB_DIR):
    _d.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------- data
# Index: S&P 500 Total Return index (dividends reinvested). This is the
# closest freely available analogue of the CRSP value-weighted index return
# "including distributions" (vwretd) named in the assignment.
INDEX_TICKER = "^SP500TR"
INDEX_NAME = "S&P 500 Total Return Index"
INDEX_SHORT = "S&P 500 TR"

# Stock: one individual stock of our choice. Yahoo Finance "Adj Close" is
# adjusted for dividends and splits, so simple returns computed from it are
# total (holding-period) returns, matching the CRSP RET definition.
STOCK_TICKER = "INTC"
STOCK_NAME = "Intel Corporation"
STOCK_SHORT = "Intel"

# Sample window for the RETURN series (inclusive). The first return in the
# window uses the last closing price of the previous year, so the price
# download starts a couple of weeks earlier.
SAMPLE_START = "2016-01-01"
SAMPLE_END = "2025-12-31"

RETURNS_CSV = DATA_DIR / "daily_returns_2016_2025.csv"
RAW_INDEX_CSV = DATA_DIR / "raw_yahoo_SP500TR.csv"
RAW_STOCK_CSV = DATA_DIR / f"raw_yahoo_{STOCK_TICKER}.csv"

# ---------------------------------------------------------------- models
AR_LAGS = 5            # AR(5) as required by the assignment
TRADING_DAYS = 252     # for annualising daily mean and standard deviation
HAC_LAGS = 5           # Newey-West lag length for the robustness columns
LB_LAGS = (5, 10, 20)  # Ljung-Box test horizons

# ---------------------------------------------------------------- output names
WORKBOOK = ROOT / "FINE3310_GA1_AR5_Workbook.xlsx"
REPORT_DOCX = ROOT / "FINE3310_GA1_AR5_Report.docx"
REPORT_PDF = ROOT / "FINE3310_GA1_AR5_Report.pdf"
RESULTS_JSON = OUT_DIR / "results.json"
RUN_LOG = OUT_DIR / "run_log.txt"
