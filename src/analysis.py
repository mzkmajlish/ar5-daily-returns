"""
Step 2: statistical analysis in Python.

Produces, for the index and the stock:
  * summary statistics and autocorrelation diagnostics
  * AR(5) regressions (OLS on five lags, cross-checked against statsmodels AutoReg)
  * the market model (stock return on index return)
  * robustness checks: heteroskedasticity-robust (HC1) and Newey-West (HAC)
    standard errors, sub-sample stability, betas by year, extreme days
  * figures (PNG) and tables (CSV) for the report, results.json for the Excel
    reconciliation, and run_log.txt containing every printed regression summary.

Run:  python src/analysis.py
"""
import json
import platform
import sys
from datetime import datetime

import numpy as np
import pandas as pd
import scipy
import scipy.stats as st
import statsmodels
import statsmodels.api as sm
from statsmodels.stats.diagnostic import acorr_ljungbox
from statsmodels.stats.stattools import durbin_watson
from statsmodels.tsa.ar_model import AutoReg
from statsmodels.tsa.stattools import acf

import config as C
from get_data import load_returns

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates

# --------------------------------------------------------------- logging
class Tee:
    """Write everything printed to both the console and the run log."""
    def __init__(self, path):
        self.file = open(path, "w", encoding="utf-8")
        self.stdout = sys.stdout
    def write(self, s):
        self.stdout.write(s)
        self.file.write(s)
    def flush(self):
        self.stdout.flush()
        self.file.flush()

def banner(title):
    print("\n" + "=" * 78 + f"\n{title}\n" + "=" * 78)

# --------------------------------------------------------------- helpers
def f(x):
    """Cast numpy scalars to plain floats for JSON."""
    return None if x is None else float(x)

def ann_mean(x):  return x.mean() * C.TRADING_DAYS
def ann_vol(x):   return x.std(ddof=1) * np.sqrt(C.TRADING_DAYS)

def ljung_box(x, lags):
    out = acorr_ljungbox(x, lags=list(lags), return_df=True)
    return {int(k): {"Q": f(out.loc[k, "lb_stat"]), "p": f(out.loc[k, "lb_pvalue"])}
            for k in lags}

def describe(r: pd.Series, label: str) -> dict:
    """Summary statistics for one daily return series."""
    n = len(r)
    d = {
        "label": label,
        "n": n,
        "start": str(r.index[0].date()), "end": str(r.index[-1].date()),
        "mean": f(r.mean()),
        "std": f(r.std(ddof=1)),                       # Excel STDEV.S
        "t_mean_zero": f(r.mean() / (r.std(ddof=1) / np.sqrt(n))),
        "median": f(r.median()),
        "min": f(r.min()), "min_date": str(r.idxmin().date()),
        "max": f(r.max()), "max_date": str(r.idxmax().date()),
        "skew": f(st.skew(r, bias=False)),             # Excel SKEW
        "excess_kurt": f(st.kurtosis(r, bias=False)),  # Excel KURT
        "jb": f(st.jarque_bera(r).statistic), "jb_p": f(st.jarque_bera(r).pvalue),
        "ann_mean": f(ann_mean(r)), "ann_vol": f(ann_vol(r)),
        "pct_positive": f((r > 0).mean()),
        "cum_return": f(np.prod(1 + r) - 1),
        "cagr": f((np.prod(1 + r)) ** (C.TRADING_DAYS / n) - 1),
        "n_beyond_3sd": int((np.abs(r - r.mean()) > 3 * r.std(ddof=1)).sum()),
        "expected_beyond_3sd_normal": f(n * 2 * st.norm.sf(3)),
    }
    rho = acf(r, nlags=20, adjusted=False, fft=False)
    d["acf"] = [f(v) for v in rho[1:21]]
    d["acf_se"] = f(1 / np.sqrt(n))
    d["lb_ret"] = ljung_box(r, C.LB_LAGS)
    d["lb_ret_sq"] = ljung_box(r ** 2, C.LB_LAGS)
    return d

def make_lags(r: pd.Series, p: int) -> pd.DataFrame:
    X = pd.concat({f"lag{k}": r.shift(k) for k in range(1, p + 1)}, axis=1)
    return X

def ols_table(res, res_hc1, res_hac) -> list:
    rows = []
    for name in res.params.index:
        rows.append({
            "variable": name,
            "coef": f(res.params[name]), "se": f(res.bse[name]),
            "t": f(res.tvalues[name]), "p": f(res.pvalues[name]),
            "ci_lo": f(res.conf_int().loc[name, 0]), "ci_hi": f(res.conf_int().loc[name, 1]),
            "se_hc1": f(res_hc1.bse[name]), "t_hc1": f(res_hc1.tvalues[name]),
            "p_hc1": f(res_hc1.pvalues[name]),
            "se_hac": f(res_hac.bse[name]), "t_hac": f(res_hac.tvalues[name]),
            "p_hac": f(res_hac.pvalues[name]),
        })
    return rows

def fit_stats(res) -> dict:
    e = res.resid
    lb = ljung_box(e, (10, 20))
    lb2 = ljung_box(e ** 2, (10, 20))
    return {
        "n": int(res.nobs),
        "k": int(res.df_model),           # number of slope coefficients
        "r2": f(res.rsquared), "adj_r2": f(res.rsquared_adj),
        "multiple_r": f(np.sqrt(res.rsquared)),
        "f": f(res.fvalue), "f_p": f(res.f_pvalue),
        "df_model": int(res.df_model), "df_resid": int(res.df_resid),
        "ess": f(res.ess), "ssr": f(res.ssr), "tss": f(res.centered_tss),
        "resid_std": f(np.sqrt(res.mse_resid)),   # ToolPak "Standard Error"
        "dw": f(durbin_watson(e)),
        "aic": f(res.aic), "bic": f(res.bic), "llf": f(res.llf),
        "lb_resid": lb, "lb_resid_sq": lb2,
    }

def run_ols(y, X):
    Xc = sm.add_constant(X)
    res = sm.OLS(y, Xc).fit()
    # use_t=True keeps t-distribution p-values for the robust versions too
    res_hc1 = sm.OLS(y, Xc).fit(cov_type="HC1", use_t=True)
    res_hac = sm.OLS(y, Xc).fit(cov_type="HAC", cov_kwds={"maxlags": C.HAC_LAGS}, use_t=True)
    return res, res_hc1, res_hac

def fit_ar5(r: pd.Series, label: str) -> dict:
    """AR(5) by OLS on lagged returns; cross-check with statsmodels AutoReg."""
    X = make_lags(r, C.AR_LAGS)
    data = pd.concat([r.rename("y"), X], axis=1).dropna()
    y, X = data["y"], data.drop(columns="y")
    res, res_hc1, res_hac = run_ols(y, X)

    # Kamstra's course code uses AutoReg; conditional-MLE == OLS on lags.
    ar = AutoReg(r.values, lags=C.AR_LAGS, trend="c").fit()
    max_param_diff = float(np.max(np.abs(ar.params - res.params.values)))

    fitted = res.fittedvalues
    nz = y != 0
    hit = float((np.sign(fitted[nz]) == np.sign(y[nz])).mean())

    out = {
        "label": label,
        "first_obs": str(data.index[0].date()), "last_obs": str(data.index[-1].date()),
        "table": ols_table(res, res_hc1, res_hac),
        "fit": fit_stats(res),
        "sum_coefs": f(res.params.drop("const").sum()),
        # joint test that all five lag coefficients are zero, HAC covariance
        "f_lags_hac_p": f(res_hac.wald_test(
            np.hstack([np.zeros((C.AR_LAGS, 1)), np.eye(C.AR_LAGS)]), scalar=True).pvalue),
        "hit_rate": hit,
        "naive_hit_rate": f((y > 0).mean()),
        "autoreg_max_param_diff": max_param_diff,
        "autoreg_bse": [f(v) for v in ar.bse],
    }
    banner(f"AR({C.AR_LAGS}) for {label}: OLS on {C.AR_LAGS} lags (statsmodels OLS)")
    print(res.summary(title=f"AR(5) OLS, {label}",
                      xname=["const"] + list(X.columns)))
    print("\nRobust standard errors (same point estimates):")
    rob = pd.DataFrame({"coef": res.params, "OLS se": res.bse,
                        "HC1 se": res_hc1.bse, "HAC(5) se": res_hac.bse,
                        "HC1 t": res_hc1.tvalues, "HAC(5) t": res_hac.tvalues})
    print(rob.to_string(float_format=lambda v: f"{v:10.5f}"))
    print(f"\nJoint test, all {C.AR_LAGS} lags = 0: F = {res.fvalue:.3f}, "
          f"p = {res.f_pvalue:.4f} (OLS); Wald p = {out['f_lags_hac_p']:.4f} (HAC)")
    print(f"Durbin-Watson = {out['fit']['dw']:.4f}; "
          f"Ljung-Box(10) on residuals p = {out['fit']['lb_resid'][10]['p']:.4f}; "
          f"on squared residuals p = {out['fit']['lb_resid_sq'][10]['p']:.2e}")
    print(f"Sign hit rate of AR(5) fitted values = {hit:.3%} "
          f"(naive 'always up' = {out['naive_hit_rate']:.3%})")
    banner(f"Cross-check: statsmodels AutoReg(y, {C.AR_LAGS}) as in the course code, {label}")
    print(ar.summary())
    print(f"Max |AutoReg param - OLS param| = {max_param_diff:.2e}  "
          "(identical estimates; AutoReg's standard errors use the ML residual "
          "variance ssr/n instead of ssr/(n-k-1), so they are marginally smaller)")
    return out

def fit_market_model(rs: pd.Series, ri: pd.Series) -> dict:
    data = pd.concat([rs.rename("y"), ri.rename("index_ret")], axis=1).dropna()
    y, X = data["y"], data[["index_ret"]]
    res, res_hc1, res_hac = run_ols(y, X)
    beta, se_b = res.params["index_ret"], res.bse["index_ret"]
    out = {
        "table": ols_table(res, res_hc1, res_hac),
        "fit": fit_stats(res),
        "alpha_daily": f(res.params["const"]),
        "alpha_annual": f(res.params["const"] * C.TRADING_DAYS),
        "beta": f(beta),
        "t_beta_eq_1": f((beta - 1) / se_b),
        "p_beta_eq_1": f(2 * st.t.sf(abs((beta - 1) / se_b), res.df_resid)),
        "t_beta_eq_1_hc1": f((beta - 1) / res_hc1.bse["index_ret"]),
        "idio_vol_daily": f(np.sqrt(res.mse_resid)),
        "idio_vol_annual": f(np.sqrt(res.mse_resid) * np.sqrt(C.TRADING_DAYS)),
        "systematic_var_share": f(res.rsquared),
        "corr": f(np.corrcoef(y, X["index_ret"])[0, 1]),
    }
    banner("Market model: stock return on index return (statsmodels OLS)")
    print(res.summary(title="Market model OLS", xname=["const (alpha)", "index_ret (beta)"]))
    print("\nRobust standard errors:")
    rob = pd.DataFrame({"coef": res.params, "OLS se": res.bse,
                        "HC1 se": res_hc1.bse, "HAC(5) se": res_hac.bse})
    print(rob.to_string(float_format=lambda v: f"{v:10.5f}"))
    print(f"\nTest beta = 1: t = {out['t_beta_eq_1']:.3f} (OLS se), p = {out['p_beta_eq_1']:.4f}; "
          f"t = {out['t_beta_eq_1_hc1']:.3f} (HC1 se)")
    print(f"Alpha: {out['alpha_daily']*100:.4f}% per day = {out['alpha_annual']*100:.2f}% per year "
          f"(t = {res.tvalues['const']:.2f})")
    print(f"Idiosyncratic volatility: {out['idio_vol_daily']*100:.3f}% per day = "
          f"{out['idio_vol_annual']*100:.1f}% annualised; R-squared = {res.rsquared:.4f}")
    return out

def fit_ar5_with_market(rs, ri) -> dict:
    """Extra: AR(5) for the stock with the index return added as a regressor
    (the 'add a regressor' example from the course code)."""
    X = make_lags(rs, C.AR_LAGS)
    X["index_ret"] = ri
    data = pd.concat([rs.rename("y"), X], axis=1).dropna()
    y, X = data["y"], data.drop(columns="y")
    res, res_hc1, res_hac = run_ols(y, X)
    banner("Extra: stock AR(5) with the index return added as a regressor")
    print(res.summary(title="Stock AR(5) + index_ret", xname=["const"] + list(X.columns)))
    return {"table": ols_table(res, res_hc1, res_hac), "fit": fit_stats(res)}

def subsample_ar5(r: pd.Series, label: str) -> list:
    """AR(5) coefficients by sub-period, lags built on the full series first."""
    X = make_lags(r, C.AR_LAGS)
    data = pd.concat([r.rename("y"), X], axis=1).dropna()
    periods = [("2016-2019", "2016-01-01", "2019-12-31"),
               ("2020-2021", "2020-01-01", "2021-12-31"),
               ("2022-2025", "2022-01-01", "2025-12-31"),
               ("Full sample", None, None),
               ("Full sample excluding 2020", "excl2020", None)]
    rows = []
    for name, a, b in periods:
        if a == "excl2020":
            sub = data[data.index.year != 2020]
        elif a is None:
            sub = data
        else:
            sub = data.loc[a:b]
        res = sm.OLS(sub["y"], sm.add_constant(sub.drop(columns="y"))).fit()
        row = {"series": label, "period": name, "n": int(res.nobs),
               "r2": f(res.rsquared), "f_p": f(res.f_pvalue)}
        for k in range(1, C.AR_LAGS + 1):
            row[f"phi{k}"] = f(res.params[f"lag{k}"])
            row[f"t{k}"] = f(res.tvalues[f"lag{k}"])
        rows.append(row)
    return rows

def beta_by_year(rs, ri) -> list:
    rows = []
    for yr, g in pd.concat([rs.rename("y"), ri.rename("x")], axis=1).groupby(
            pd.concat([rs, ri], axis=1).index.year):
        res = sm.OLS(g["y"], sm.add_constant(g["x"])).fit()
        rows.append({"year": int(yr), "n": int(res.nobs), "beta": f(res.params["x"]),
                     "se": f(res.bse["x"]), "alpha_daily": f(res.params["const"]),
                     "r2": f(res.rsquared),
                     "stock_ann_vol": f(ann_vol(g["y"])), "index_ann_vol": f(ann_vol(g["x"]))})
    return rows

def extreme_days(df) -> dict:
    out = {}
    for col, other, name in [("index_ret", "stock_ret", "index"),
                             ("stock_ret", "index_ret", "stock")]:
        s = df[col]
        top = s.nlargest(5); bot = s.nsmallest(5)
        out[name] = {
            "best": [{"date": str(d.date()), "ret": f(v), "other": f(df.loc[d, other])}
                     for d, v in top.items()],
            "worst": [{"date": str(d.date()), "ret": f(v), "other": f(df.loc[d, other])}
                      for d, v in bot.items()],
        }
    return out

# --------------------------------------------------------------- figures
BLUE, ORANGE, GREY = "#2a78d6", "#eb6834", "#6b6b6b"
plt.rcParams.update({"font.size": 10, "axes.titlesize": 11, "axes.labelsize": 10,
                     "legend.fontsize": 9.5, "axes.spines.top": False,
                     "axes.spines.right": False, "axes.grid": True,
                     "grid.color": "#e3e3e3", "grid.linewidth": 0.6,
                     "figure.dpi": 100, "savefig.dpi": 200})

def save(fig, name):
    fig.tight_layout()
    fig.savefig(C.FIG_DIR / name, bbox_inches="tight")
    plt.close(fig)

def figures(df, R, mm_rolling, vol_rolling):
    ri, rs = df["index_ret"], df["stock_ret"]
    n = len(df)
    # 1. growth of $1
    fig, ax = plt.subplots(figsize=(7.2, 3.4))
    gi, gs = (1 + ri).cumprod(), (1 + rs).cumprod()
    ax.plot(gi.index, gi, color=BLUE, lw=1.6, label=C.INDEX_SHORT)
    ax.plot(gs.index, gs, color=ORANGE, lw=1.6, label=C.STOCK_SHORT)
    ax.set_ylabel("Growth of $1 (dividends reinvested)")
    ax.set_title("Cumulative total return, Jan 2016 to Dec 2025")
    ax.annotate(f"${gi.iloc[-1]:.2f}", (gi.index[-1], gi.iloc[-1]), xytext=(4, 0),
                textcoords="offset points", va="center", fontsize=9.5)
    ax.annotate(f"${gs.iloc[-1]:.2f}", (gs.index[-1], gs.iloc[-1]), xytext=(4, 0),
                textcoords="offset points", va="center", fontsize=9.5)
    ax.legend(frameon=False, loc="upper left")
    save(fig, "fig1_cumulative_growth.png")

    # 2. daily returns
    fig, axes = plt.subplots(2, 1, figsize=(7.2, 4.6), sharex=True)
    for ax, r, col, lab in [(axes[0], ri, BLUE, C.INDEX_SHORT), (axes[1], rs, ORANGE, C.STOCK_SHORT)]:
        ax.plot(r.index, r * 100, color=col, lw=0.6)
        ax.axhline(0, color=GREY, lw=0.6)
        ax.set_ylabel(f"{lab}\ndaily return (%)")
    axes[0].set_title("Daily simple returns (%). Note the different y-axis scales.")
    axes[1].set_ylim(-30, 30); axes[0].set_ylim(-14, 14)
    save(fig, "fig2_daily_returns.png")

    # 3. histograms with normal overlay
    fig, axes = plt.subplots(1, 2, figsize=(7.2, 3.2))
    for ax, r, col, lab, S in [(axes[0], ri, BLUE, C.INDEX_SHORT, R["summary"]["index"]),
                               (axes[1], rs, ORANGE, C.STOCK_SHORT, R["summary"]["stock"])]:
        x = r * 100
        ax.set_axisbelow(True)
        ax.hist(x, bins=120, density=True, color=col, alpha=0.75, edgecolor="none")
        xs = np.linspace(x.min(), x.max(), 400)
        ax.plot(xs, st.norm.pdf(xs, x.mean(), x.std(ddof=1)), color="black", lw=1.2)
        ax.set_title(lab); ax.set_xlabel("daily return (%)")
        ax.text(0.03, 0.95, f"skew = {S['skew']:.2f}\nexcess kurtosis = {S['excess_kurt']:.1f}",
                transform=ax.transAxes, va="top", fontsize=9.5)
    axes[0].set_ylabel("density")
    fig.suptitle("Return distributions (bars) against a normal distribution with "
                 "the same mean and SD (black line)", y=1.03, fontsize=10.5)
    save(fig, "fig3_histograms.png")

    # 4. ACF of returns and squared returns
    fig, axes = plt.subplots(2, 2, figsize=(7.2, 4.8), sharex=True)
    band = 1.96 / np.sqrt(n)
    lags = np.arange(1, 21)
    for j, (r, col, lab) in enumerate([(ri, BLUE, C.INDEX_SHORT), (rs, ORANGE, C.STOCK_SHORT)]):
        for i, (series, ttl) in enumerate([(r, "returns"), (r ** 2, "squared returns")]):
            ax = axes[i, j]
            ax.set_axisbelow(True)
            rho = acf(series, nlags=20, adjusted=False, fft=False)[1:]
            ax.bar(lags, rho, color=col, width=0.6)
            ax.axhline(band, color=GREY, ls="--", lw=0.8); ax.axhline(-band, color=GREY, ls="--", lw=0.8)
            ax.axhline(0, color="black", lw=0.6)
            ax.set_title(f"{lab}: {ttl}", fontsize=10)
            if i == 1: ax.set_xlabel("lag (trading days)")
            if j == 0: ax.set_ylabel("autocorrelation")
    axes[0, 0].set_ylim(-0.2, 0.2); axes[0, 1].set_ylim(-0.2, 0.2)
    axes[1, 0].set_ylim(-0.06, 0.6); axes[1, 1].set_ylim(-0.06, 0.6)
    fig.suptitle("Autocorrelations, lags 1 to 20, with 95% bands (dashed)", y=1.01)
    save(fig, "fig4_acf.png")

    # 5. market model scatter
    mm = R["market_model"]
    fig, ax = plt.subplots(figsize=(6.2, 4.4))
    ax.scatter(ri * 100, rs * 100, s=7, color=ORANGE, alpha=0.45, edgecolor="none")
    xs = np.linspace(ri.min(), ri.max(), 100) * 100
    ax.plot(xs, mm["alpha_daily"] * 100 + mm["beta"] * xs, color="black", lw=1.4, label="OLS fit")
    ax.text(0.98, 0.03, f"alpha = {mm['alpha_daily']*100:.3f}% per day\nbeta = {mm['beta']:.3f}\n"
            f"R-squared = {mm['fit']['r2']:.3f}\nN = {mm['fit']['n']:,}",
            transform=ax.transAxes, ha="right", va="bottom", fontsize=9.5)
    labelled = [(x["date"], (8, -2), "left") for x in R["extreme_days"]["stock"]["worst"][:2]] + \
               [(x["date"], (-8, -2), "right") for x in R["extreme_days"]["stock"]["best"][:1]]
    for d, off, ha in labelled:
        d = pd.Timestamp(d)
        ax.annotate(d.strftime("%b %d, %Y"), (ri[d] * 100, rs[d] * 100), xytext=off,
                    textcoords="offset points", fontsize=8.5, va="center", ha=ha)
    ax.set_xlabel(f"{C.INDEX_SHORT} daily return (%)"); ax.set_ylabel(f"{C.STOCK_SHORT} daily return (%)")
    ax.set_title("Market model: stock return against index return")
    ax.legend(frameon=False, loc="upper left", fontsize=9)
    save(fig, "fig5_market_model_scatter.png")

    # 6. rolling beta
    fig, ax = plt.subplots(figsize=(7.2, 3.2))
    ax.plot(mm_rolling.index, mm_rolling, color=ORANGE, lw=1.4, label="Rolling 252-day beta")
    ax.axhline(mm["beta"], color="black", lw=1, ls="--", label=f"Full-sample beta = {mm['beta']:.2f}")
    ax.axhline(1, color=GREY, lw=0.8, ls=":")
    ax.set_ylabel("beta of Intel on S&P 500 TR")
    ax.set_title("Rolling one-year market-model beta")
    ax.legend(frameon=False, loc="upper left")
    save(fig, "fig6_rolling_beta.png")

    # 7. rolling volatility
    fig, ax = plt.subplots(figsize=(7.2, 3.2))
    ax.plot(vol_rolling.index, vol_rolling["index"] * 100, color=BLUE, lw=1.3, label=C.INDEX_SHORT)
    ax.plot(vol_rolling.index, vol_rolling["stock"] * 100, color=ORANGE, lw=1.3, label=C.STOCK_SHORT)
    ax.set_ylabel("annualised volatility (%)\n(63-day rolling SD x sqrt(252))")
    ax.set_title("Volatility clustering: rolling three-month volatility")
    ax.legend(frameon=False, loc="upper left")
    save(fig, "fig7_rolling_volatility.png")

# --------------------------------------------------------------- tables
def write_tables(R, df):
    T = C.TAB_DIR
    S = R["summary"]
    rows = [("Observations (trading days)", "n", "{:,}"),
            ("First return date", "start", "{}"), ("Last return date", "end", "{}"),
            ("Mean daily return", "mean", "{:.5f}"),
            ("Standard deviation (daily)", "std", "{:.5f}"),
            ("t-statistic, mean = 0", "t_mean_zero", "{:.2f}"),
            ("Median daily return", "median", "{:.5f}"),
            ("Minimum daily return", "min", "{:.4f}"), ("Date of minimum", "min_date", "{}"),
            ("Maximum daily return", "max", "{:.4f}"), ("Date of maximum", "max_date", "{}"),
            ("Skewness", "skew", "{:.3f}"), ("Excess kurtosis", "excess_kurt", "{:.2f}"),
            ("Jarque-Bera statistic", "jb", "{:,.0f}"), ("Jarque-Bera p-value", "jb_p", "{:.4f}"),
            ("Days beyond 3 SD (actual)", "n_beyond_3sd", "{}"),
            ("Days beyond 3 SD (if normal)", "expected_beyond_3sd_normal", "{:.1f}"),
            ("Share of positive days", "pct_positive", "{:.1%}"),
            ("Annualised mean (x252)", "ann_mean", "{:.2%}"),
            ("Annualised volatility (x sqrt 252)", "ann_vol", "{:.2%}"),
            ("Cumulative total return, 10 years", "cum_return", "{:.1%}"),
            ("Compound annual growth rate", "cagr", "{:.2%}")]
    tab = pd.DataFrame([(lab, fmt.format(S["index"][k]), fmt.format(S["stock"][k]))
                        for lab, k, fmt in rows], columns=["Statistic", C.INDEX_SHORT, C.STOCK_SHORT])
    tab.loc[len(tab)] = ["Correlation of daily returns", f"{S['correlation']:.3f}", f"{S['correlation']:.3f}"]
    tab.to_csv(T / "table_summary_stats.csv", index=False)

    ac = []
    for k in range(1, 6):
        ac.append({"lag": k, f"{C.INDEX_SHORT} rho": S["index"]["acf"][k - 1],
                   f"{C.STOCK_SHORT} rho": S["stock"]["acf"][k - 1]})
    acd = pd.DataFrame(ac)
    acd.loc[len(acd)] = ["approx. SE = 1/sqrt(N)", S["index"]["acf_se"], S["stock"]["acf_se"]]
    for L in C.LB_LAGS:
        acd.loc[len(acd)] = [f"Ljung-Box Q({L}) returns, p-value", S["index"]["lb_ret"][L]["p"], S["stock"]["lb_ret"][L]["p"]]
    for L in C.LB_LAGS:
        acd.loc[len(acd)] = [f"Ljung-Box Q({L}) squared returns, p-value", S["index"]["lb_ret_sq"][L]["p"], S["stock"]["lb_ret_sq"][L]["p"]]
    acd.to_csv(T / "table_autocorrelation.csv", index=False)

    for key, name in [("index", "table_ar5_index.csv"), ("stock", "table_ar5_stock.csv")]:
        pd.DataFrame(R["ar5"][key]["table"]).to_csv(T / name, index=False)
    pd.DataFrame(R["market_model"]["table"]).to_csv(T / "table_market_model.csv", index=False)
    pd.DataFrame(R["ar5x"]["table"]).to_csv(T / "table_ar5_with_market.csv", index=False)

    fs = []
    for key, lab in [("index", C.INDEX_SHORT), ("stock", C.STOCK_SHORT)]:
        A = R["ar5"][key]; F = A["fit"]
        fs.append({"series": lab, "n": F["n"], "r2": F["r2"], "adj_r2": F["adj_r2"], "f": F["f"],
                   "f_p": F["f_p"], "f_p_hac": A["f_lags_hac_p"], "resid_std": F["resid_std"],
                   "dw": F["dw"], "lb10_resid_p": F["lb_resid"][10]["p"],
                   "lb10_resid_sq_p": F["lb_resid_sq"][10]["p"], "sum_coefs": A["sum_coefs"],
                   "hit_rate": A["hit_rate"], "naive_hit_rate": A["naive_hit_rate"],
                   "aic": F["aic"], "bic": F["bic"]})
    pd.DataFrame(fs).to_csv(T / "table_ar5_fit.csv", index=False)
    pd.DataFrame(R["subsamples"]).to_csv(T / "table_subsamples.csv", index=False)
    pd.DataFrame(R["beta_by_year"]).to_csv(T / "table_beta_by_year.csv", index=False)
    ex = []
    for key, lab in [("index", C.INDEX_SHORT), ("stock", C.STOCK_SHORT)]:
        for kind in ("best", "worst"):
            for row in R["extreme_days"][key][kind]:
                ex.append({"series": lab, "kind": kind, **row})
    pd.DataFrame(ex).to_csv(T / "table_extreme_days.csv", index=False)

# --------------------------------------------------------------- main
def main():
    tee = Tee(C.RUN_LOG); sys.stdout = tee
    t0 = datetime.now()
    banner("FINE 3310 A, Group Assignment 1: AR(5) and market model, run log")
    print(f"Run started {t0:%Y-%m-%d %H:%M:%S}")
    print(f"Python {platform.python_version()}, pandas {pd.__version__}, numpy {np.__version__}, "
          f"scipy {scipy.__version__}, statsmodels {statsmodels.__version__}")
    df = load_returns()
    ri, rs = df["index_ret"], df["stock_ret"]
    print(f"\nData: {C.RETURNS_CSV.name}, {len(df):,} common trading days, "
          f"{df.index[0].date()} to {df.index[-1].date()}")
    print(f"Index = {C.INDEX_NAME} ({C.INDEX_TICKER}); stock = {C.STOCK_NAME} ({C.STOCK_TICKER})")
    print("Return definition: r_t = AdjClose_t / AdjClose_(t-1) - 1 (simple daily total return)")
    print("\nTrading days per calendar year:", df.groupby(df.index.year).size().to_dict())

    R = {"meta": {"index_ticker": C.INDEX_TICKER, "index_name": C.INDEX_NAME,
                  "stock_ticker": C.STOCK_TICKER, "stock_name": C.STOCK_NAME,
                  "sample_start": str(df.index[0].date()), "sample_end": str(df.index[-1].date()),
                  "n": int(len(df)), "ar_lags": C.AR_LAGS, "run_time": t0.isoformat(timespec="seconds"),
                  "index_level_start": f(df["index_level"].iloc[0]), "index_level_end": f(df["index_level"].iloc[-1]),
                  "stock_adj_start": f(df["stock_adj_close"].iloc[0]), "stock_adj_end": f(df["stock_adj_close"].iloc[-1]),
                  "stock_close_start": f(df["stock_close"].iloc[0]), "stock_close_end": f(df["stock_close"].iloc[-1])}}

    banner("Summary statistics")
    R["summary"] = {"index": describe(ri, C.INDEX_SHORT), "stock": describe(rs, C.STOCK_SHORT),
                    "correlation": f(ri.corr(rs))}
    for k in ("index", "stock"):
        S = R["summary"][k]
        print(f"\n{S['label']}: N={S['n']:,}  mean={S['mean']:.6f}  sd={S['std']:.6f}  "
              f"skew={S['skew']:.3f}  exkurt={S['excess_kurt']:.2f}  min={S['min']:.4f} ({S['min_date']})  "
              f"max={S['max']:.4f} ({S['max_date']})")
        print(f"   annualised mean={S['ann_mean']:.4f}  annualised vol={S['ann_vol']:.4f}  "
              f"cumulative={S['cum_return']:.4f}  CAGR={S['cagr']:.4f}  JB={S['jb']:.0f} (p={S['jb_p']:.3g})")
        print(f"   acf(1..5)=" + ", ".join(f"{v:.4f}" for v in S["acf"][:5]) + f"  (se={S['acf_se']:.4f})")
        print(f"   Ljung-Box returns p: " + ", ".join(f"Q({L})={S['lb_ret'][L]['p']:.4f}" for L in C.LB_LAGS))
        print(f"   Ljung-Box squared p: " + ", ".join(f"Q({L})={S['lb_ret_sq'][L]['p']:.3g}" for L in C.LB_LAGS))
    print(f"\nCorrelation(index, stock) = {R['summary']['correlation']:.4f}")

    R["ar5"] = {"index": fit_ar5(ri, C.INDEX_SHORT), "stock": fit_ar5(rs, C.STOCK_SHORT)}
    R["market_model"] = fit_market_model(rs, ri)
    R["ar5x"] = fit_ar5_with_market(rs, ri)
    R["subsamples"] = subsample_ar5(ri, C.INDEX_SHORT) + subsample_ar5(rs, C.STOCK_SHORT)
    R["beta_by_year"] = beta_by_year(rs, ri)
    R["extreme_days"] = extreme_days(df)

    banner("Sub-sample stability of the AR(5) coefficients")
    sub = pd.DataFrame(R["subsamples"])
    print("Coefficients:")
    print(sub[["series", "period", "n", "r2", "f_p"] + [f"phi{k}" for k in range(1, 6)]]
          .to_string(index=False, float_format=lambda v: f"{v:8.4f}"))
    print("\nt statistics:")
    print(sub[["series", "period"] + [f"t{k}" for k in range(1, 6)]]
          .to_string(index=False, float_format=lambda v: f"{v:8.2f}"))
    banner("Market-model beta by calendar year")
    print(pd.DataFrame(R["beta_by_year"]).to_string(index=False, float_format=lambda v: f"{v:8.4f}"))
    banner("Five best and five worst days")
    for k in ("index", "stock"):
        print(f"\n{R['summary'][k]['label']}")
        for kind in ("best", "worst"):
            for row in R["extreme_days"][k][kind]:
                print(f"   {kind:5s} {row['date']}  {row['ret']*100:7.2f}%   (other series that day {row['other']*100:6.2f}%)")

    # rolling series for the figures
    win = C.TRADING_DAYS
    cov = rs.rolling(win).cov(ri); var = ri.rolling(win).var()
    mm_rolling = (cov / var).dropna()
    vol_rolling = pd.DataFrame({"index": ri.rolling(63).std() * np.sqrt(252),
                                "stock": rs.rolling(63).std() * np.sqrt(252)}).dropna()
    R["rolling_beta"] = {"min": f(mm_rolling.min()), "min_end": str(mm_rolling.idxmin().date()),
                         "max": f(mm_rolling.max()), "max_end": str(mm_rolling.idxmax().date())}
    figures(df, R, mm_rolling, vol_rolling)
    write_tables(R, df)
    with open(C.RESULTS_JSON, "w") as fh:
        json.dump(R, fh, indent=1)
    print(f"\nFigures written to {C.FIG_DIR.relative_to(C.ROOT)}, tables to "
          f"{C.TAB_DIR.relative_to(C.ROOT)}, results to {C.RESULTS_JSON.name}")
    print(f"Run finished {datetime.now():%Y-%m-%d %H:%M:%S} "
          f"({(datetime.now() - t0).total_seconds():.1f} s)")
    sys.stdout = tee.stdout; tee.file.close()

if __name__ == "__main__":
    main()
