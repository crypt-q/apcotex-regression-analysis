"""Run the trend regressions and draw the report figures.

Reads  analysis/Apcotex_Data.xlsx
Writes images/*.png       (figures used in the report and README)
       build/results.json (numbers used by scripts/build_report.js)

Usage:  python scripts/make_charts.py
"""
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from scipy import stats

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "analysis" / "Apcotex_Data.xlsx"
IMG = ROOT / "images"
BUILD = ROOT / "build"
IMG.mkdir(exist_ok=True)
BUILD.mkdir(exist_ok=True)

# ---------------------------------------------------------------- data
inc = pd.read_excel(DATA, sheet_name="Income_Statement", nrows=10)
bal = pd.read_excel(DATA, sheet_name="Balance_Sheet", nrows=10)
cf = pd.read_excel(DATA, sheet_name="Cash_Flow", nrows=10)
bal["Net_Worth"] = bal["Equity_Capital"] + bal["Reserves"]
df = (inc.merge(bal.drop(columns=["t", "FY_End"]), on="Year")
         .merge(cf.drop(columns=["t", "FY_End"]), on="Year"))
years = df["Year"].tolist()
t = df["t"].to_numpy(float)
D = {c: df[c].to_numpy(float) for c in df.columns if c not in ("Year", "FY_End")}


def ols(y, x=t):
    """Simple OLS y = a + b x with the statistics used in the report."""
    y = np.asarray(y, float); x = np.asarray(x, float)
    n = len(y); X = np.column_stack([np.ones(n), x])
    beta, *_ = np.linalg.lstsq(X, y, rcond=None)
    yhat = X @ beta; e = y - yhat
    sse = (e ** 2).sum(); sst = ((y - y.mean()) ** 2).sum(); ssr = sst - sse
    dof = n - 2; mse = sse / dof; se_reg = np.sqrt(mse)
    se = np.sqrt(np.diag(mse * np.linalg.inv(X.T @ X)))
    tv = beta / se; pv = 2 * (1 - stats.t.cdf(np.abs(tv), dof))
    r2 = ssr / sst; tcrit = stats.t.ppf(0.975, dof)
    sxx = ((x - x.mean()) ** 2).sum()

    def fc(x0):
        y0 = beta[0] + beta[1] * x0
        h = tcrit * se_reg * np.sqrt(1 + 1 / n + (x0 - x.mean()) ** 2 / sxx)
        return [y0, y0 - h, y0 + h]

    return dict(a=beta[0], b=beta[1], se_a=se[0], se_b=se[1], t_a=tv[0], t_b=tv[1],
                p_a=pv[0], p_b=pv[1], r=np.corrcoef(x, y)[0, 1], r2=r2,
                adj=1 - (1 - r2) * (n - 1) / dof, se_reg=se_reg, F=ssr / mse,
                pF=1 - stats.f.cdf(ssr / mse, 1, dof), dw=(np.diff(e) ** 2).sum() / sse,
                sst=sst, ssr=ssr, sse=sse, yhat=yhat, e=e, sw_p=stats.shapiro(e).pvalue,
                tcrit=tcrit, fc={"FY27": fc(11), "FY28": fc(12), "FY29": fc(13)})


res = {k: ols(D[k]) for k in ["Sales", "EBITDA", "Net_Profit", "Total_Assets",
                              "Net_Worth", "CFO", "Expenses", "EPS"]}
logres = {}
for k in ["Sales", "Net_Profit", "Total_Assets", "Net_Worth", "EBITDA"]:
    r = ols(np.log(D[k])); r["cagr"] = np.exp(r["b"]) - 1
    r["fc_exp"] = {yr: np.exp(v[0]) for yr, v in r["fc"].items()}
    logres[k] = r

R = {
    "OPM": D["EBITDA"] / D["Sales"] * 100,
    "NPM": D["Net_Profit"] / D["Sales"] * 100,
    "ROE": D["Net_Profit"] / D["Net_Worth"] * 100,
    "ROA": D["Net_Profit"] / D["Total_Assets"] * 100,
    "DE": D["Borrowings"] / D["Net_Worth"],
    "ATO": D["Sales"] / D["Total_Assets"],
    "ICR": (D["PBT"] + D["Interest"]) / D["Interest"],
    "CFO_NP": D["CFO"] / D["Net_Profit"],
    "Growth": np.r_[np.nan, np.diff(D["Sales"]) / D["Sales"][:-1] * 100],
}
y = D["Sales"]; tc = t - t.mean()
work = dict(sum_t=t.sum(), sum_y=y.sum(), sum_t2=(t ** 2).sum(), sum_ty=(t * y).sum(),
            n=10, tbar=t.mean(), ybar=y.mean(), Sxx=(tc ** 2).sum(), Sxy=(tc * (y - y.mean())).sum())
sup = ols(D["Net_Profit"], D["Sales"])

# ---------------------------------------------------------------- charts
BLUE, ORANGE, AQUA = "#2a78d6", "#eb6834", "#1baf7a"
INK, INK2, GRID = "#0b0b0b", "#52514e", "#e4e3df"
plt.rcParams.update({
    "font.family": "DejaVu Sans", "font.size": 10, "axes.edgecolor": "#bdbcb7",
    "axes.labelcolor": INK2, "xtick.color": INK2, "ytick.color": INK2,
    "axes.spines.top": False, "axes.spines.right": False, "axes.grid": True,
    "grid.color": GRID, "grid.linewidth": 0.8, "axes.axisbelow": True, "figure.dpi": 200,
})
title_kw = dict(loc="left", color=INK, fontsize=11, fontweight="bold")
box_kw = dict(fc="white", ec=GRID, boxstyle="round,pad=0.3")


def trend_chart(key, title, fname):
    r = res[key]
    fig, ax = plt.subplots(figsize=(7, 3.8))
    ax.plot(t, D[key], color=BLUE, lw=2, marker="o", ms=6, label="Actual")
    tx = np.arange(1, 13)
    ax.plot(tx, r["a"] + r["b"] * tx, color=ORANGE, lw=2, ls="--", label="Fitted trend")
    mid = np.array([r["fc"][k][0] for k in ("FY27", "FY28")])
    lo = np.array([r["fc"][k][1] for k in ("FY27", "FY28")])
    hi = np.array([r["fc"][k][2] for k in ("FY27", "FY28")])
    ax.errorbar([11, 12], mid, yerr=[mid - lo, hi - mid], fmt="s", color=ORANGE,
                ms=6, capsize=4, lw=1.2, label="Forecast (95% PI)")
    ax.set_xticks(range(1, 13)); ax.set_xticklabels(years + ["FY27", "FY28"])
    ax.set_ylabel("₹ crore"); ax.set_title(title, **title_kw)
    ax.text(0.02, 0.93, f"Ŷ = {r['a']:.2f} + {r['b']:.2f}t     R² = {r['r2']:.3f}",
            transform=ax.transAxes, color=INK, fontsize=9, bbox=box_kw)
    ax.legend(frameon=False, loc="lower right", fontsize=8.5)
    fig.tight_layout(); fig.savefig(IMG / fname); plt.close(fig)


trend_chart("Sales", "Figure 5.1  Revenue from operations: actual vs fitted linear trend", "fig_sales.png")
trend_chart("Net_Profit", "Figure 5.2  Net profit: actual vs fitted linear trend", "fig_np.png")
trend_chart("Total_Assets", "Figure 5.3  Total assets: actual vs fitted linear trend", "fig_ta.png")
trend_chart("Net_Worth", "Figure 5.4  Net worth: actual vs fitted linear trend", "fig_nw.png")

fig, axs = plt.subplots(1, 2, figsize=(7, 3), sharex=True)
for ax, key, ttl in ((axs[0], "Sales", "Sales residuals"), (axs[1], "Net_Profit", "Net profit residuals")):
    e = res[key]["e"]
    ax.bar(t, e, color=[BLUE if v >= 0 else ORANGE for v in e], width=0.6)
    ax.axhline(0, color=INK2, lw=1)
    ax.set_xticks(t); ax.set_xticklabels(years, rotation=45, fontsize=8)
    ax.set_title(ttl, loc="left", color=INK, fontsize=10, fontweight="bold"); ax.set_ylabel("₹ crore")
fig.suptitle("Figure 5.5  Residuals (actual − fitted) of the trend models", x=0.02, ha="left",
             fontsize=11, fontweight="bold", color=INK)
fig.tight_layout(); fig.savefig(IMG / "fig_resid.png"); plt.close(fig)

lr = logres["Sales"]
fig, ax = plt.subplots(figsize=(7, 3.6))
ax.plot(t, np.log(D["Sales"]), color=BLUE, lw=2, marker="o", ms=6, label="ln(Sales) actual")
ax.plot(t, lr["yhat"], color=ORANGE, lw=2, ls="--", label="Fitted log-linear trend")
ax.set_xticks(t); ax.set_xticklabels(years); ax.set_ylabel("ln(₹ crore)")
ax.set_title("Figure 5.6  Log-linear (exponential) trend of revenue", **title_kw)
ax.text(0.02, 0.93, f"ln Ŷ = {lr['a']:.3f} + {lr['b']:.4f}t   R² = {lr['r2']:.3f}   "
        f"growth = {lr['cagr'] * 100:.1f}% p.a.", transform=ax.transAxes, fontsize=9, color=INK, bbox=box_kw)
ax.legend(frameon=False, loc="lower right", fontsize=8.5)
fig.tight_layout(); fig.savefig(IMG / "fig_log.png"); plt.close(fig)

fig, ax = plt.subplots(figsize=(7, 3.4))
for key, c, lab in (("OPM", BLUE, "Operating margin %"), ("NPM", ORANGE, "Net margin %"), ("ROE", AQUA, "ROE %")):
    ax.plot(t, R[key], color=c, lw=2, marker="o", ms=6, label=lab)
ax.set_xticks(t); ax.set_xticklabels(years); ax.set_ylabel("%")
ax.set_title("Figure 4.1  Profitability ratios, FY17–FY26", **title_kw)
ax.legend(frameon=False, ncol=3, loc="upper left", fontsize=8.5)
fig.tight_layout(); fig.savefig(IMG / "fig_ratios.png"); plt.close(fig)

fig, ax = plt.subplots(figsize=(7, 3.4)); w = 0.27
ax.bar(t - w, D["CFO"], w, color=BLUE, label="Operating")
ax.bar(t, D["CFI"], w, color=ORANGE, label="Investing")
ax.bar(t + w, D["CFF"], w, color=AQUA, label="Financing")
ax.axhline(0, color=INK2, lw=1); ax.set_xticks(t); ax.set_xticklabels(years); ax.set_ylabel("₹ crore")
ax.set_title("Figure 4.2  Cash flows by activity, FY17–FY26", **title_kw)
ax.legend(frameon=False, ncol=3, loc="lower left", fontsize=8.5)
fig.tight_layout(); fig.savefig(IMG / "fig_cf.png"); plt.close(fig)


# ---------------------------------------------------------------- export
def clean(o):
    if isinstance(o, dict): return {k: clean(v) for k, v in o.items()}
    if isinstance(o, (list, tuple)): return [clean(v) for v in o]
    if isinstance(o, np.ndarray): return [None if np.isnan(v) else float(v) for v in o]
    if isinstance(o, np.floating): return float(o)
    if isinstance(o, np.integer): return int(o)
    return o


json.dump(clean(dict(years=years, D=D, res=res, logres=logres, R=R, work=work, sup=sup)),
          open(BUILD / "results.json", "w"), indent=1)

for k, r in res.items():
    print(f"{k:13s} b={r['b']:8.2f}  R2={r['r2']:.3f}  p={r['p_b']:.4f}  DW={r['dw']:.2f}")
print("Figures written to images/, numbers to build/results.json")
