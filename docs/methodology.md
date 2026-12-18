# Methodology

## Research design
This is a descriptive and analytical study based on secondary data. It covers ten financial years, FY2016-17 (FY17) to FY2025-26 (FY26), so n = 10. The time variable **t** is coded 1 for FY17 through 10 for FY26. For forecasting, t = 11 is FY27 and t = 12 is FY28.

## Variables (dependent variable Y)
| Variable | Statement | Why it is included |
|---|---|---|
| Revenue from operations (Sales) | Profit & Loss | Growth in the scale of the business |
| Total expenses | Profit & Loss | Whether costs grow faster or slower than sales |
| Operating profit (EBITDA) | Profit & Loss | Core earnings |
| Net profit (PAT) | Profit & Loss | Final return to shareholders |
| EPS | Profit & Loss | Profitability per share |
| Total assets | Balance Sheet | Growth in investment and the asset base |
| Net worth | Balance Sheet | Growth in shareholders' funds |
| Cash flow from operations | Cash Flow | Quality of earnings |

## 1. Linear trend regression (OLS)

$$Y_t = a + b\,t + e_t$$

The normal equations are:

$$\sum Y = n a + b \sum t \qquad \sum tY = a \sum t + b \sum t^2$$

Solving them gives:

$$b = \frac{n\sum tY - \sum t \sum Y}{n\sum t^2 - (\sum t)^2} \qquad a = \bar{Y} - b\,\bar{t}$$

`b` is the average change per year in ₹ crore. `a` is the trend value at t = 0.

## 2. Log-linear (exponential) trend

$$\ln Y_t = \alpha + \beta\,t + e_t \qquad g = (e^{\beta} - 1) \times 100$$

`g` is the trend compound annual growth rate.

## 3. Goodness of fit and significance

| Statistic | Formula |
|---|---|
| R² | SSR / SST = 1 − SSE / SST |
| Adjusted R² | 1 − (1 − R²)(n − 1)/(n − 2) |
| Standard error of regression | √[SSE / (n − 2)] |
| t-statistic of slope | b / SE(b), with df = n − 2 = 8 |
| F-statistic | SSR / [SSE / (n − 2)] |

**Hypotheses** for each variable:

- H₀: b = 0 (no linear trend)
- H₁: b ≠ 0 (significant linear trend)

H₀ is rejected when p < 0.05. The critical t(0.025, 8) is 2.306, and the critical F(1, 8) at 5% is 5.32.

## 4. Forecasting

The 95% prediction interval at time t₀ is:

$$\hat{Y}_0 \pm t_{0.025,\,8}\; SE \sqrt{1 + \frac{1}{n} + \frac{(t_0 - \bar{t})^2}{\sum (t - \bar{t})^2}}$$

## 5. Residual diagnostics

- **Durbin–Watson:** $d = \sum (e_t - e_{t-1})^2 / \sum e_t^2$. The 5% bounds for n = 10 with one regressor are dL = 0.879 and dU = 1.320.
  - d < dL means positive autocorrelation.
  - dL ≤ d ≤ dU is inconclusive.
  - dU < d < 4 − dU means no autocorrelation.
- **Shapiro–Wilk test** of residual normality: p < 0.05 means the residuals are not normal.

## 6. Supporting ratio analysis

| Ratio | Formula |
|---|---|
| Operating margin | EBITDA / Sales |
| Net profit margin | PAT / Sales |
| ROE | PAT / Net worth |
| ROA | PAT / Total assets |
| Debt–equity | Borrowings / Net worth |
| Asset turnover | Sales / Total assets |
| Interest coverage | (PBT + Interest) / Interest |
| Earnings quality | CFO / PAT |

## 7. Replicating in MS Excel

- Slope and intercept: `=SLOPE(B2:B11, A2:A11)` and `=INTERCEPT(B2:B11, A2:A11)`
- R²: `=RSQ(B2:B11, A2:A11)`
- Full output with standard errors and ANOVA: **Data → Data Analysis → Regression**
- Growth rate: regress `=LN(B2:B11)` on t, then compute `=EXP(slope) − 1`
- Forecast: `=FORECAST.LINEAR(11, B2:B11, A2:A11)`
