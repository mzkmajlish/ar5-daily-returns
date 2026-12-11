"""
Step 1: download the raw daily price data and build the aligned daily
return dataset used by every regression in the project.

Return definition (same as CRSP's RET / vwretd holding-period returns):
    r_t = P_t / P_(t-1) - 1
where P is the dividend- and split-adjusted closing level ("Adj Close").

Run directly to (re)build data/daily_returns_2016_2025.csv:
    python src/get_data.py            # uses cached raw files if present
    python src/get_data.py --refresh  # force a fresh download
"""
import sys
from datetime import date, timedelta

import numpy as np
import pandas as pd

import config as C


def download_raw(ticker: str, path, refresh: bool = False) -> pd.DataFrame:
    """Download OHLCV + Adj Close from Yahoo Finance, or read the cached CSV."""
    if path.exists() and not refresh:
        raw = pd.read_csv(path, parse_dates=["Date"], index_col="Date")
        return raw
    import yfinance as yf

    start = (date.fromisoformat(C.SAMPLE_START) - timedelta(days=20)).isoformat()
    end = (date.fromisoformat(C.SAMPLE_END) + timedelta(days=10)).isoformat()
    raw = yf.download(ticker, start=start, end=end, auto_adjust=False,
                      progress=False)
    if raw.empty:
        raise RuntimeError(f"No data returned for {ticker}")
    if isinstance(raw.columns, pd.MultiIndex):      # yfinance >= 0.2 layout
        raw.columns = raw.columns.get_level_values(0)
    raw = raw[["Open", "High", "Low", "Close", "Adj Close", "Volume"]].copy()
    raw.index.name = "Date"
    raw.to_csv(path)
    return raw


def simple_returns(raw: pd.DataFrame) -> pd.Series:
    """Daily simple (holding-period) returns from the adjusted close."""
    px = raw["Adj Close"].astype(float)
    ret = px / px.shift(1) - 1.0
    return ret.loc[C.SAMPLE_START:C.SAMPLE_END]


def build_returns(refresh: bool = False) -> pd.DataFrame:
    idx_raw = download_raw(C.INDEX_TICKER, C.RAW_INDEX_CSV, refresh)
    stk_raw = download_raw(C.STOCK_TICKER, C.RAW_STOCK_CSV, refresh)

    idx_ret = simple_returns(idx_raw).rename("index_ret")
    stk_ret = simple_returns(stk_raw).rename("stock_ret")

    # --- alignment checks: both series must cover exactly the same trading days
    only_idx = idx_ret.index.difference(stk_ret.index)
    only_stk = stk_ret.index.difference(idx_ret.index)
    if len(only_idx) or len(only_stk):
        print(f"WARNING: {len(only_idx)} index-only and {len(only_stk)} "
              f"stock-only dates were dropped by the inner join.")
    df = pd.concat([idx_ret, stk_ret], axis=1, join="inner")
    df = df.dropna()
    assert df.index.is_monotonic_increasing and df.index.is_unique
    assert np.isfinite(df.values).all()

    # keep the price levels alongside the returns for reference and charts
    df.insert(0, "index_level", idx_raw["Adj Close"].reindex(df.index))
    df.insert(1, "stock_adj_close", stk_raw["Adj Close"].reindex(df.index))
    df.insert(2, "stock_close", stk_raw["Close"].reindex(df.index))
    df.insert(3, "stock_volume", stk_raw["Volume"].reindex(df.index).astype("int64"))
    df.index.name = "date"
    df.to_csv(C.RETURNS_CSV)
    return df


def load_returns() -> pd.DataFrame:
    """Load the aligned return dataset (building it first if necessary)."""
    if not C.RETURNS_CSV.exists():
        return build_returns()
    return pd.read_csv(C.RETURNS_CSV, parse_dates=["date"], index_col="date")


def load_crsp_export(dsf_csv, dsi_csv) -> pd.DataFrame:
    """
    Optional alternative source: WRDS/CRSP exports instead of Yahoo Finance.
    dsf_csv = CRSP Daily Stock File export (columns date, RET; one PERMNO)
    dsi_csv = CRSP Daily Index File export (columns date, vwretd)
    Returns a frame with the same index_ret / stock_ret columns as build_returns.
    """
    dsf = pd.read_csv(dsf_csv, parse_dates=["date"])
    dsi = pd.read_csv(dsi_csv, parse_dates=["date"])
    dsf["RET"] = pd.to_numeric(dsf["RET"], errors="coerce")   # CRSP codes -> NaN
    out = (dsi[["date", "vwretd"]].merge(dsf[["date", "RET"]], on="date")
           .rename(columns={"vwretd": "index_ret", "RET": "stock_ret"})
           .set_index("date").sort_index().dropna())
    return out.loc[C.SAMPLE_START:C.SAMPLE_END]


if __name__ == "__main__":
    refresh = "--refresh" in sys.argv
    data = build_returns(refresh)
    print(f"Built {C.RETURNS_CSV.name}: {len(data):,} trading days "
          f"from {data.index[0].date()} to {data.index[-1].date()}")
    print(data.head(3))
    print(data.tail(3))
