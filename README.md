# Trend Regression Analysis of Apcotex Industries Ltd (FY17 – FY26)

A financial statement analysis of **Apcotex Industries Limited** (NSE: APCOTEXIND, BSE: 523694) using **trend regression**. Ten years of balance sheet, profit and loss, and cash flow data are regressed on time to measure growth, test whether the trends are statistically significant, and forecast FY27–FY28.

> Live project for **Financial Statement Analysis (MBA7164)**, MBA, TAPMI School of Business, Manipal University Jaipur.
> Submitted to **Dr. Umesh Solanki** · Submitted by **Chirag Solanki** (Reg. No. 2506120016)

![Revenue trend](images/fig_sales.png)

---

## Key findings

| # | Finding | Evidence |
|---|---|---|
| 1 | **Revenue has a strong, significant upward trend** | b = ₹122.49 cr/year, R² = 0.902, p < 0.001; ≈ 16.0% compound growth |
| 2 | **Net profit has no significant trend.** Profit has been cyclical | b = ₹6.44 cr/year, R² = 0.383, p = 0.056 (EPS is the same) |
| 3 | **Costs grow almost as fast as sales** | Expenses rise ₹107.90 cr/year, which is ≈ 88% of revenue growth. Operating margin stuck at 7–15% |
| 4 | **Balance sheet grew steadily** | Total assets R² = 0.932 (16.5% p.a.); net worth R² = 0.938 (13.0% p.a.) |
| 5 | **Solvency and cash generation are sound** | Debt–equity ≤ 0.36; CFO positive every year with a significant trend (p = 0.023) |
| 6 | **Sales explain only part of profit** | Net Profit = 12.33 + 0.0554 × Sales, R² = 0.472, p = 0.028 |

Profit was above trend in FY22–FY23 (demand for nitrile latex for gloves) and below trend in FY20 (COVID-19) and FY24–FY25. In FY24–FY25 the new Valia and Taloja plants added depreciation and interest costs before they were fully used. FY26 and Q1 FY27 show a recovery.

<p align="center">
  <img src="images/fig_np.png" width="49%" alt="Net profit trend">
  <img src="images/fig_log.png" width="49%" alt="Log-linear revenue trend">
</p>

---

## Repository structure

```
apcotex-regression-analysis/
├── analysis/
│   ├── Apcotex_Data.xlsx                    # Input data: income statement, balance sheet, cash flow (FY17–FY26)
│   ├── Apcotex_Regression_Analysis.ipynb    # Jupyter notebook: every table, test and chart in the report
│   └── Apcotex_Regression_Output.xlsx       # All result tables exported by the notebook
├── report/
│   ├── Apcotex_FSA_Project_Report.docx      # Full project report (Word)
│   └── Apcotex_FSA_Project_Report.pdf       # Same report as PDF
├── images/                                  # Figures used in the report and this README
├── scripts/
│   ├── make_data.py                         # Builds analysis/Apcotex_Data.xlsx
│   ├── make_charts.py                       # Runs the regressions, draws images/*.png
│   └── build_report.js                      # Builds the Word report from the results
├── docs/
│   ├── methodology.md                       # Formulas, hypotheses and tests used
│   └── data_dictionary.md                   # Every column in the data file explained
├── requirements.txt
├── package.json
└── LICENSE
```

---

## Quick start

### 1. Run the notebook

```bash
git clone https://github.com/crypt-q/apcotex-regression-analysis.git
cd apcotex-regression-analysis
pip install -r requirements.txt
jupyter notebook analysis/Apcotex_Regression_Analysis.ipynb
```

Keep `Apcotex_Data.xlsx` in the same folder as the notebook. The notebook loads it by file name only (`file = "Apcotex_Data.xlsx"`). Then run **Kernel → Restart & Run All**. You can also read the notebook directly on GitHub, because it is saved with all its outputs.

### 2. Rebuild everything from scratch (optional)

```bash
python scripts/make_data.py        # data      -> analysis/Apcotex_Data.xlsx
python scripts/make_charts.py      # analysis  -> images/*.png, build/results.json
npm install                        # installs the docx library (once)
node scripts/build_report.js       # report    -> report/Apcotex_FSA_Project_Report.docx
```

---

## What the notebook does

| Section | Method | Report reference |
|---|---|---|
| 2 | Load and display the three financial statements | Tables 4.1 – 4.3 |
| 3 | Ratio analysis: margins, ROE, ROA, debt–equity, asset turnover, interest coverage, CFO/PAT | Table 4.4, Figs 4.1 – 4.2 |
| 4 | Least-squares fit for revenue worked by hand with the normal equations | Table 5.1 |
| 5 | Linear trend regression `Y = a + b·t` for 8 variables, with t-test, R², adjusted R² and 95% CI | Table 5.2 |
| 6 | ANOVA and F-test | Table 5.3 |
| 7 | Trend charts with FY27–FY28 forecasts | Figs 5.1 – 5.4 |
| 8 | Log-linear trend `ln Y = α + β·t` and compound growth `g = e^β − 1` | Table 5.4, Fig 5.6 |
| 9 | Forecasts with 95% prediction intervals | Table 5.5 |
| 10 | Residual diagnostics: Durbin–Watson, Shapiro–Wilk, residual and Q-Q plots | Table 5.6, Fig 5.5 |
| 11 | Supplementary regression of net profit on sales | Eq. 5.2 |
| 12 | Cross-check against `statsmodels` OLS output | – |
| 13 | Export all result tables to Excel | – |

The regressions are coded directly in NumPy and SciPy so that each formula is visible. `statsmodels` is used only as a cross-check. The method is described in [docs/methodology.md](docs/methodology.md).

---

## Summary of results

**Linear trend regressions** (`Y = a + b·t`, n = 10, df = 8, critical t = 2.306)

| Variable | a | b (slope) | t-stat | p-value | R² | Result at 5% |
|---|---:|---:|---:|---:|---:|---|
| Revenue | 183.60 | 122.49 | 8.56 | < 0.0001 | 0.902 | Significant |
| Total expenses | 165.33 | 107.90 | 8.39 | < 0.0001 | 0.898 | Significant |
| Operating profit (EBITDA) | 18.20 | 14.58 | 4.63 | 0.0017 | 0.729 | Significant |
| Net profit (PAT) | 24.40 | 6.44 | 2.23 | 0.0563 | 0.383 | Not significant |
| EPS (₹) | 4.64 | 1.25 | 2.24 | 0.0550 | 0.386 | Not significant |
| Total assets | 122.13 | 90.19 | 10.48 | < 0.0001 | 0.932 | Significant |
| Net worth | 129.67 | 46.77 | 11.01 | < 0.0001 | 0.938 | Significant |
| Cash from operations | 2.67 | 12.64 | 2.81 | 0.0230 | 0.496 | Significant |

**Forecasts** (linear trend, ₹ crore): revenue is about **1,531** in FY27 (95% PI 1,168 – 1,894) and **1,653** in FY28. Net profit is about **95** in FY27, but its interval (22 – 168) is too wide to be useful.

---

## Data source

Standalone audited financial statements of Apcotex Industries Ltd, FY2016-17 to FY2025-26, compiled from [Screener.in](https://www.screener.in/company/APCOTEXIND/) (accessed 23 October 2026). The company background comes from the [company website](https://apcotex.com/corporate-history), its annual reports and BSE filings, and ICRA rating rationales. All amounts are in ₹ crore, rounded as published.

## Limitations

- There are only 10 annual observations, so the tests have limited power and the forecast intervals are wide.
- A time trend shows *how* a variable moved, not *why* it moved.
- Total assets and net worth accumulate over time. Their residuals are autocorrelated (Durbin–Watson below dL), so their high R² should be read with caution.

## Tech stack

Python (pandas, NumPy, SciPy, Matplotlib, Seaborn, statsmodels, openpyxl) · Jupyter · Node.js (`docx`) for the report.

## Author

**Chirag Solanki** – MBA (Business Analytics & Finance), TAPMI School of Business, Manipal University Jaipur · GitHub: [@crypt-q](https://github.com/crypt-q)

## License

The code is released under the [MIT License](LICENSE). This is an academic project and not investment advice.
