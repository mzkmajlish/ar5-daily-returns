"""
FINE 3310 A, Group Assignment 1 (Autoregressive Model): one-command pipeline.

    python run_all.py            # rebuild everything from the cached raw data
    python run_all.py --refresh  # re-download the raw data first

Steps (each is also runnable on its own from the src/ folder):
    1. get_data.py      download / load prices, build daily_returns_2016_2025.csv
    2. analysis.py      summary statistics, AR(5) x 2, market model, figures,
                        tables, results.json, run_log.txt
    3. build_excel.py   Excel workbook with live LINEST regressions and charts
    4. verify.py        LibreOffice recalculation of the workbook, Excel-vs-Python
                        reconciliation, sheet images for the appendix
    5. build_report.py  Word report + PDF (title, TOC, one-page report, appendices)
"""
import subprocess
import sys
from pathlib import Path

SRC = Path(__file__).resolve().parent / "src"
STEPS = ["get_data.py", "analysis.py", "build_excel.py", "verify.py", "build_report.py"]

if __name__ == "__main__":
    extra = [a for a in sys.argv[1:] if a == "--refresh"]
    for step in STEPS:
        print(f"\n>>> {step}")
        args = [sys.executable, str(SRC / step)] + (extra if step == "get_data.py" else [])
        subprocess.run(args, cwd=SRC, check=True)
    print("\nAll steps finished.")
