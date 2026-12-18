# Data dictionary: `analysis/Apcotex_Data.xlsx`

Each data sheet has one row per financial year, FY17 to FY26. All amounts are in **₹ crore** except EPS, which is in **₹**. The figures are standalone, from the audited annual reports, compiled from [Screener.in](https://www.screener.in/company/APCOTEXIND/).

## Common columns
| Column | Meaning |
|---|---|
| `Year` | Financial year label (FY17 = April 2016 – March 2017) |
| `t` | Time index used in the regressions: 1 = FY17 … 10 = FY26 |
| `FY_End` | Balance-sheet date (31 March) |

## Sheet `Income_Statement`
| Column | Meaning |
|---|---|
| `Sales` | Revenue from operations |
| `Expenses` | Total operating expenses |
| `EBITDA` | Operating profit = Sales − Expenses |
| `Other_Income` | Non-operating income |
| `Interest` | Finance costs |
| `Depreciation` | Depreciation and amortisation |
| `PBT` | Profit before tax |
| `Net_Profit` | Profit after tax (PAT) |
| `EPS` | Earnings per share (₹) |

## Sheet `Balance_Sheet`
| Column | Meaning |
|---|---|
| `Equity_Capital` | Paid-up equity share capital |
| `Reserves` | Reserves and surplus |
| `Net_Worth` | Equity_Capital + Reserves (Excel formula) |
| `Borrowings` | Short-term and long-term borrowings |
| `Other_Liabilities` | Trade payables, provisions and other liabilities |
| `Total_Liabilities` | Total equity and liabilities |
| `Fixed_Assets` | Net block of property, plant and equipment |
| `CWIP` | Capital work-in-progress |
| `Investments` | Non-current and current investments |
| `Other_Assets` | Inventories, receivables, cash and other assets |
| `Total_Assets` | Total assets (equals Total_Liabilities) |

## Sheet `Cash_Flow`
| Column | Meaning |
|---|---|
| `CFO` | Net cash from operating activities |
| `CFI` | Net cash from investing activities (negative = outflow) |
| `CFF` | Net cash from financing activities (negative = outflow) |
| `Net_Cash_Flow` | CFO + CFI + CFF |

> The notebook reads these columns by name, so do not rename the headers.
