# Do daily returns predict tomorrow's?

An AR(5) model of daily returns for the S&P 500 Total Return Index and Intel, from January 2016 to December 2025 (2,514 trading days). Built for Group Assignment 1 in FINE 3310 (Applications of Data Science in Finance) at the Schulich School of Business, Fall 2026. The version handed in used CRSP data from WRDS (the value-weighted index and Apple), which can't be shared publicly, so this repo runs the same models on free Yahoo Finance data that anyone can download.

The short answer is no, not in any way you could trade on. Five days of past returns explain 3.5% of the S&P 500's next-day return and 1.4% of Intel's.

![Growth of $1, January 2016 to December 2025](output/figures/fig1_cumulative_growth.png)

## What we found

- The S&P 500 has a real but small pattern. Yesterday's return gets partly reversed today (lag 1 coefficient -0.14). The five lags are jointly significant even with Newey-West standard errors (p = 0.03).
- The pattern isn't worth much. Predicting tomorrow's direction from the AR(5) is right 53.7% of the time. Guessing "up" every day is right 55.3% of the time.
- Intel has nothing once you allow for volatility clustering. With plain OLS standard errors the lags look significant. With Newey-West they're not (joint p = 0.14).
- Volatility clustering is the bigger story. Both series have excess kurtosis of 14 to 16, and 36 to 42 days moved more than three standard deviations, against about 7 if returns were normal. That's why the robust standard errors matter.
- Intel's market beta is 1.31. Over the ten years the S&P 500 returned 298% and Intel returned 35.5%.

![Rolling one-year market beta for Intel](output/figures/fig6_rolling_beta.png)

## How it works

Everything is estimated twice, in Python and in an Excel workbook built entirely from live formulas (LINEST, T.DIST.2T and so on). `src/verify.py` recalculates the workbook in LibreOffice and checks 268 statistics against Python. The largest difference is about 3e-12 ([reconciliation_summary.csv](output/reconciliation_summary.csv)).

| File | What it does |
|---|---|
| `src/config.py` | Tickers, sample window, lag length and paths. Change the stock here and re-run. |
| `src/get_data.py` | Downloads adjusted closes from Yahoo Finance and builds the daily simple-return file |
| `src/analysis.py` | Summary statistics, AR(5) by OLS (cross-checked against statsmodels AutoReg), the market model, HC1 and Newey-West standard errors, sub-samples, betas by year, extreme days, figures and tables |
| `src/build_excel.py` | Writes the Excel workbook |
| `src/verify.py` | Recalculates the workbook in LibreOffice and compares it with Python |
| `src/build_report.py` | Writes the report as Word and PDF |
| `output/` | Figures, tables, `results.json` and the run log from the final run |

## Running it

```
pip install -r requirements.txt
python run_all.py
```

Needs Python 3.10+. The verification step and the PDF need LibreOffice (`soffice` on the PATH) and Poppler. Without them you still get the data, the analysis, the workbook and the Word report. Price data isn't stored in the repo. The first run downloads it from Yahoo Finance.
