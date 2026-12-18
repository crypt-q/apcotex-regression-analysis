// Build the Word project report: report/Apcotex_FSA_Project_Report.docx
// Needs build/results.json and images/*.png from scripts/make_charts.py.
// Usage:  npm install docx   (once)   then   node scripts/build_report.js
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell,
  WidthType, ShadingType, BorderStyle, ImageRun, TableOfContents, Footer, PageNumber,
  LevelFormat, Header, VerticalAlign,
} = require("docx");

const ROOT = path.resolve(__dirname, "..");
const J = JSON.parse(fs.readFileSync(path.join(ROOT, "build", "results.json")));
const { years, D, res, logres, R, work, sup } = J;
const OUT = path.join(ROOT, "report", "Apcotex_FSA_Project_Report.docx");

const f = (x, d = 2) => Number(x).toLocaleString("en-IN", { minimumFractionDigits: d, maximumFractionDigits: d });
const f0 = (x) => f(x, 0);
const pfmt = (p) => (p < 0.0001 ? "< 0.0001" : f(p, 4));
const FONT = "Times New Roman";
const ACCENT = "1F3864";
const W = 9026; // A4 text width (DXA) with 1-inch margins

// ---------------------------------------------------------------- helpers
const run = (text, o = {}) => new TextRun({ text, font: FONT, size: o.size || 24, bold: o.bold, italics: o.italics, color: o.color });
const runs = (content, o = {}) => (Array.isArray(content)
  ? content.map((c) => (typeof c === "string" ? run(c, o) : run(c.t, { ...o, ...c })))
  : [run(content, o)]);
function P(content, o = {}) {
  return new Paragraph({
    children: runs(content, o), alignment: o.align || AlignmentType.JUSTIFIED,
    spacing: { after: o.after ?? 140, before: o.before ?? 0, line: o.line || 320 }, keepNext: o.keepNext,
  });
}
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, children: [new TextRun({ text: t })] });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: t })] });
const B = (content) => new Paragraph({ numbering: { reference: "bullets", level: 0 }, children: runs(content), alignment: AlignmentType.JUSTIFIED, spacing: { after: 80, line: 300 } });
let LIST = 1;
const newList = () => { LIST++; return []; };
const N = (content) => new Paragraph({ numbering: { reference: "nums", level: 0, instance: LIST }, children: runs(content), alignment: AlignmentType.JUSTIFIED, spacing: { after: 100, line: 300 } });
const EQ = (t, label) => new Paragraph({
  alignment: AlignmentType.CENTER, spacing: { before: 60, after: 120 },
  children: [new TextRun({ text: t, font: FONT, size: 24, italics: true }),
    ...(label ? [new TextRun({ text: "     " + label, font: FONT, size: 22, color: "555555" })] : [])],
});
const caption = (t) => new Paragraph({ keepNext: true, spacing: { before: 160, after: 80 }, children: [new TextRun({ text: t, font: FONT, size: 22, bold: true, color: ACCENT })] });
const note = (t) => new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: t, font: FONT, size: 18, italics: true, color: "555555" })] });
const spacer = () => new Paragraph({ children: [], spacing: { after: 80 } });
const img = (file, h) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: 40 },
  children: [new ImageRun({ type: "png", data: fs.readFileSync(path.join(ROOT, "images", file)), transformation: { width: 600, height: h } })] });

const border = { style: BorderStyle.SINGLE, size: 4, color: "A6A6A6" };
const borders = { top: border, bottom: border, left: border, right: border };
const NONE = { style: BorderStyle.NONE };
function table(headers, rows, widths, o = {}) {
  const total = widths.reduce((a, b) => a + b, 0);
  const shade = (fill) => ({ fill, type: ShadingType.CLEAR, color: "auto" });
  const cell = (txt, w, hdr, ri, first, last) => new TableCell({
    width: { size: w, type: WidthType.DXA }, borders, verticalAlign: VerticalAlign.CENTER,
    shading: hdr ? shade(ACCENT) : last && o.boldLast ? shade("E8EDF5") : ri % 2 ? shade("F5F7FA") : undefined,
    margins: { top: 50, bottom: 50, left: 80, right: 80 },
    children: [new Paragraph({ alignment: (first && !hdr) || o.leftAll ? AlignmentType.LEFT : AlignmentType.CENTER,
      children: [new TextRun({ text: String(txt), font: FONT, size: o.size || 19, bold: hdr || (last && o.boldLast), color: hdr ? "FFFFFF" : "000000" })] })],
  });
  const mk = (r, hdr, ri) => new TableRow({ tableHeader: hdr, cantSplit: true,
    children: r.map((c, ci) => cell(c, widths[ci], hdr, ri, ci === 0, !hdr && ri === rows.length - 1)) });
  return new Table({ width: { size: total, type: WidthType.DXA }, columnWidths: widths,
    rows: [mk(headers, true, 0), ...rows.map((r, ri) => mk(r, false, ri))] });
}
const yw = [1626, ...Array(10).fill(740)];
const yrow = (label, arr, d = 0) => [label, ...arr.map((v) => (v === null ? "–" : f(v, d)))];
const yhdr = ["₹ crore", ...years];

const S = res.Sales, NP = res.Net_Profit, TA = res.Total_Assets, NW = res.Net_Worth,
  EB = res.EBITDA, CF = res.CFO, EX = res.Expenses, EPS = res.EPS, LS = logres.Sales;

// ---------------------------------------------------------------- front matter
const center = (children, after) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after }, children });
const noBorderCell = (children) => new TableCell({ width: { size: 4513, type: WidthType.DXA }, borders: { top: NONE, bottom: NONE, left: NONE, right: NONE }, children });
const titlePage = [
  new Paragraph({ spacing: { before: 600, after: 120 }, alignment: AlignmentType.CENTER, children: [run("MANIPAL UNIVERSITY JAIPUR", { size: 32, bold: true, color: ACCENT })] }),
  center([run("TAPMI School of Business", { size: 26 })], 600),
  center([run("A LIVE PROJECT REPORT ON", { size: 26, bold: true })], 160),
  center([run("TREND REGRESSION ANALYSIS OF THE FINANCIAL STATEMENTS OF", { size: 30, bold: true, color: ACCENT })], 160),
  center([run("APCOTEX INDUSTRIES LIMITED", { size: 40, bold: true, color: ACCENT })], 160),
  center([run("(Financial Years 2016-17 to 2025-26)", { size: 24, italics: true })], 700),
  center([run("Subject: ", { bold: true }), run("Financial Statement Analysis")], 80),
  center([run("Course Code: ", { bold: true }), run("MBA7164")], 80),
  center([run("Programme: ", { bold: true }), run("Master of Business Administration (MBA)")], 700),
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [4513, 4513], rows: [new TableRow({ children: [
    noBorderCell([P([{ t: "Submitted To:", bold: true }], { align: AlignmentType.LEFT, after: 60 }), P("Dr. Umesh Solanki", { align: AlignmentType.LEFT, after: 40 }), P("Faculty, Financial Statement Analysis", { align: AlignmentType.LEFT, size: 22 })]),
    noBorderCell([P([{ t: "Submitted By:", bold: true }], { align: AlignmentType.RIGHT, after: 60 }), P("Chirag Solanki", { align: AlignmentType.RIGHT, after: 40 }), P("Registration No.: 2506120016", { align: AlignmentType.RIGHT, size: 22 })]),
  ] })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 700 }, children: [run("Academic Year 2026-27  |  October 2026", { size: 22 })] }),
];

const declaration = [
  new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, children: [new TextRun("DECLARATION")] }),
  P("I, Chirag Solanki (Registration No. 2506120016), hereby declare that the live project report titled “Trend Regression Analysis of the Financial Statements of Apcotex Industries Limited” submitted in partial fulfilment of the requirements of the course Financial Statement Analysis (MBA7164) is a record of my own work carried out under the guidance of Dr. Umesh Solanki."),
  P("The financial data used in this report has been taken from the published annual reports of the company and other publicly available secondary sources, which are acknowledged in the References. The report has not been submitted, in part or in full, to any other university or institution for the award of any degree or diploma."),
  P("Place: ____________________", { align: AlignmentType.LEFT, before: 600, after: 60 }),
  P("Date:  ____________________", { align: AlignmentType.LEFT, after: 400 }),
  P([{ t: "Chirag Solanki", bold: true }], { align: AlignmentType.RIGHT, after: 40 }),
  P("Registration No.: 2506120016", { align: AlignmentType.RIGHT }),
];

const ack = [
  new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, children: [new TextRun("ACKNOWLEDGEMENT")] }),
  P("I would like to express my sincere gratitude to Dr. Umesh Solanki, faculty for Financial Statement Analysis (MBA7164), for giving me the opportunity to work on this live project and for his valuable guidance, encouragement and constructive feedback throughout the study. His lectures on the analysis and interpretation of financial statements formed the foundation of this report."),
  P("I am thankful to the faculty members of TAPMI School of Business, Manipal University Jaipur, for providing the academic environment and resources required to complete this project."),
  P("I also acknowledge the management of Apcotex Industries Limited, whose annual reports, investor presentations and stock exchange disclosures made the data for this study publicly available, and the financial data platforms that compile these figures in an accessible form."),
  P("Finally, I am grateful to my family and friends for their constant support and motivation during the preparation of this report."),
  P([{ t: "Chirag Solanki", bold: true }], { align: AlignmentType.RIGHT, before: 400, after: 40 }),
  P("Registration No.: 2506120016", { align: AlignmentType.RIGHT }),
];

const listLine = (t) => P(t, { after: 20, size: 22, align: AlignmentType.LEFT });
const toc = [
  new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, children: [new TextRun("TABLE OF CONTENTS")] }),
  new TableOfContents("Table of Contents", { hyperlink: true, headingStyleRange: "1-2" }),
  P("(If page numbers do not appear, right-click the table above in Word and choose “Update Field”.)", { size: 18, italics: true, before: 120 }),
  caption("List of Tables"),
  ...["4.1 Income statement summary", "4.2 Balance sheet summary", "4.3 Cash flow statement summary", "4.4 Key financial ratios",
    "5.1 Least-squares computation for revenue", "5.2 Summary of linear trend regressions", "5.3 ANOVA – revenue and net profit models",
    "5.4 Log-linear (exponential) growth rates", "5.5 Trend forecasts for FY27 and FY28", "5.6 Residual diagnostics"].map((t) => listLine("Table " + t)),
  caption("List of Figures"),
  ...["4.1 Profitability ratios", "4.2 Cash flows by activity", "5.1 Revenue – actual vs fitted trend", "5.2 Net profit – actual vs fitted trend",
    "5.3 Total assets – actual vs fitted trend", "5.4 Net worth – actual vs fitted trend", "5.5 Residuals of the trend models", "5.6 Log-linear trend of revenue"].map((t) => listLine("Figure " + t)),
];

// ---------------------------------------------------------------- chapters
const execSummary = [
  H1("EXECUTIVE SUMMARY"),
  P("This project applies trend regression analysis to ten years (FY2016-17 to FY2025-26) of the published financial statements of Apcotex Industries Limited, an Indian manufacturer of synthetic latex and synthetic rubber. Each key financial variable is regressed on time using the ordinary least squares (OLS) method to measure the average annual change, test whether the trend is statistically significant, and project values for FY2026-27 and FY2027-28."),
  P([`Revenue shows a strong and significant upward trend: it has increased by about `, { t: `₹${f(S.b)} crore per year`, bold: true }, ` on average (R² = ${f(S.r2, 3)}, p < 0.001), equivalent to a compound growth rate of `, { t: `${f(LS.cagr * 100, 1)}% per year`, bold: true }, `. Total assets and net worth also grew steadily (R² above 0.93). In contrast, net profit has a weak trend (R² = ${f(NP.r2, 3)}) that is `, { t: "not significant at the 5% level", bold: true }, ` (p = ${f(NP.p_b, 3)}), because profits fell sharply in FY20 and again in FY24–FY25 even as sales kept rising.`]),
  P("The central finding is that Apcotex has been very successful at growing its scale, but this growth has not translated into an equally steady growth in profit. Expenses have grown almost as fast as sales, and the large capacity expansion of FY23–FY24 raised depreciation and interest costs before the new plants were fully utilised. The recovery in FY26 and the strong first quarter of FY27 suggest that the expansion is now beginning to pay off. The report recommends improving capacity utilisation, protecting margins against raw-material price swings, keeping debt low, and diversifying export markets."),
];

const ch1 = [
  H1("CHAPTER 1: INTRODUCTION"),
  H2("1.1 Background of the Study"),
  P("Financial statements – the balance sheet, the statement of profit and loss and the cash flow statement – are the primary source of information about a company’s financial position and performance. Financial statement analysis is the process of examining these statements to evaluate past performance, judge current financial health and estimate future prospects. Investors, lenders, managers and regulators all rely on such analysis to make decisions."),
  P("Traditional tools such as comparative statements, common-size statements and ratio analysis describe what has happened in each year. Statistical tools such as regression analysis add a further dimension: they summarise the direction and speed of change over many years in a single equation, test whether the pattern is statistically reliable, and allow reasoned projections. Trend regression, in which a financial variable is regressed on time, is one of the simplest and most widely used of these tools."),
  H2("1.2 Need and Significance of the Study"),
  P("Apcotex Industries Limited has gone through a period of major change over the last decade – the acquisition of the Valia plant in 2016, the COVID-19 disruption, a boom in demand for nitrile latex used in medical gloves, and a large capacity expansion completed around FY2023-24. A year-by-year reading of the statements makes it difficult to see the underlying trend through these shocks. Fitting trend lines helps separate the long-term trajectory from temporary fluctuations and provides an objective basis for evaluating management’s growth strategy."),
  H2("1.3 Objectives of the Study"),
  N("To collect and present the balance sheet, profit and loss statement and cash flow statement of Apcotex Industries Limited for FY2016-17 to FY2025-26."),
  N("To evaluate the company’s profitability, solvency and cash-generation through key financial ratios."),
  N("To fit linear and log-linear trend regression models to revenue, expenses, operating profit, net profit, EPS, total assets, net worth and operating cash flow."),
  N("To test the statistical significance and goodness of fit of these trends and to estimate the annual growth rate of each variable."),
  N("To forecast key financial variables for FY2026-27 and FY2027-28."),
  N("To present findings and offer suggestions for improving the company’s financial performance."),
  H2("1.4 Scope of the Study"),
  P("The study covers one listed company, Apcotex Industries Limited, for a period of ten financial years ending 31 March 2026. It is based on the standalone financial statements, which represent the entire operations of the company since its acquired subsidiary was merged into it in December 2016. The analysis is limited to secondary data and to the regression of financial variables on time."),
];

const ch2 = [
  H1("CHAPTER 2: COMPANY OVERVIEW"),
  H2("2.1 Profile of Apcotex Industries Limited"),
  table(["Particular", "Details"], [
    ["Name", "Apcotex Industries Limited"],
    ["Incorporated", "12 March 1986 (business started in 1980 as a division of Asian Paints)"],
    ["Former name", "Apcotex Lattices Ltd. (renamed Apcotex Industries Ltd. in 2005)"],
    ["Industry", "Specialty chemicals – emulsion polymers (synthetic latex and synthetic rubber)"],
    ["Plants", "Taloja (Maharashtra) and Valia (Gujarat)"],
    ["Chairman", "Mr. Atul Choksey"],
    ["Managing Director", "Mr. Abhiraj Choksey"],
    ["Listing", "BSE: 523694; NSE: APCOTEXIND"],
    ["Face value of share", "₹2 per share"],
    ["Promoter holding", "58.23% (September 2026)"],
    ["Market capitalisation", "About ₹2,779 crore (22 October 2026)"],
    ["Employees", "Over 550 full-time employees"],
  ], [2600, 6426], { leftAll: true }),
  spacer(),
  H2("2.2 History and Milestones"),
  P("Apcotex began in 1980 as the synthetic latex division of Asian Paints at Taloja, where it pioneered the manufacture of vinyl pyridine latex and carboxylated styrene-butadiene latex in India. In 1991 the division was separated into an independent company, Apcotex Lattices Limited, under the leadership of Mr. Atul Choksey, and the name was changed to Apcotex Industries Limited in 2005."),
  B([{ t: "1991: ", bold: true }, "Spun off from Asian Paints as a separate listed company."]),
  B([{ t: "February 2016: ", bold: true }, "Acquired 100% of Omnova Solutions India Pvt. Ltd., the owner of a nitrile rubber (NBR) and high styrene rubber plant at Valia, Gujarat. The acquisition was funded from internal accruals and was merged into the company with effect from 1 December 2016."]),
  B([{ t: "2018–2020: ", bold: true }, "Holding company amalgamated (2018); SAP S/4HANA implemented (FY19); co-generation power plant commissioned at Valia (FY20)."]),
  B([{ t: "FY2023-24: ", bold: true }, "Commissioned a new 50,000 MTPA nitrile latex plant at Valia and a 35,000 MTPA multi-purpose latex plant at Taloja – the largest expansion in the company’s history, visible in the jump in fixed assets from ₹157 crore (FY22) to ₹385 crore (FY23)."]),
  H2("2.3 Products and Applications"),
  table(["Segment", "Products", "Key end-use industries"], [
    ["Synthetic Latex", "XSB latex, VP latex, styrene-acrylics, nitrile latex", "Paper and paperboard coating, carpets, construction chemicals, tyre cord dipping, nitrile gloves"],
    ["Synthetic Rubber", "Nitrile rubber (NBR), high styrene rubber (HSR), nitrile polyblends, nitrile powder", "Automotive components, footwear, hoses, belting, LPG tubing, wires and cables"],
  ], [1800, 3400, 3826], { leftAll: true }),
  spacer(),
  P("The company’s customers include well-known Indian companies in tyres, paper, adhesives and industrial products, and a significant share of sales is exported. Its main raw materials – styrene, butadiene and acrylonitrile – are petrochemical derivatives. Styrene is imported, while butadiene has only a few domestic producers, which makes input costs sensitive to crude-oil prices and global petrochemical cycles."),
  H2("2.4 Industry Outlook"),
  P("Demand for synthetic latex and rubber in India is linked to the growth of automobiles, packaging, construction and healthcare. Nitrile latex demand rose sharply during the pandemic because of medical glove usage, then fell back as global glove inventories normalised. Credit rating agency ICRA has noted the company’s healthy financial profile and low gearing along with its sizeable market share in most end-user industries in India. In October 2026 the company informed the stock exchanges that it had executed an agreement relating to an acquisition, indicating continued interest in inorganic growth."),
];

const ch3 = [
  H1("CHAPTER 3: RESEARCH METHODOLOGY"),
  H2("3.1 Research Design"),
  P("The study follows a descriptive and analytical research design. It describes the financial position of the company through its statements and ratios, and analyses the long-term behaviour of key variables using trend regression."),
  H2("3.2 Sources of Data"),
  P("The study is entirely based on secondary data. Figures were taken from the audited standalone financial statements in the annual reports of Apcotex Industries Limited (FY2016-17 to FY2025-26) as compiled on Screener.in, supplemented by company presentations, the corporate website, stock-exchange filings and the ICRA rating rationale. All amounts are in ₹ crore unless otherwise stated."),
  H2("3.3 Period of Study"),
  P("Ten financial years from FY2016-17 (FY17) to FY2025-26 (FY26), giving n = 10 annual observations. The time variable t is coded 1 for FY17 through 10 for FY26; t = 11 and t = 12 represent FY27 and FY28 for forecasting."),
  H2("3.4 Variables Studied"),
  table(["Dependent variable (Y)", "Statement", "Reason for inclusion"], [
    ["Revenue from operations (Sales)", "Profit & Loss", "Measures growth in scale of business"],
    ["Total expenses", "Profit & Loss", "Compares cost growth with sales growth"],
    ["Operating profit (EBITDA)", "Profit & Loss", "Core earnings before financing and depreciation"],
    ["Net profit (PAT)", "Profit & Loss", "Final return to shareholders"],
    ["Earnings per share (EPS)", "Profit & Loss", "Per-share profitability"],
    ["Total assets", "Balance Sheet", "Growth in the asset base / investment"],
    ["Net worth", "Balance Sheet", "Growth in shareholders’ funds"],
    ["Cash flow from operations", "Cash Flow", "Quality of earnings and cash generation"],
  ], [3000, 1800, 4226], { leftAll: true }),
  spacer(),
  H2("3.5 Tools and Techniques"),
  P([{ t: "(a) Linear trend regression. ", bold: true }, "Each variable is regressed on time by OLS:"]),
  EQ("Yₜ = a + b·t + eₜ", "(3.1)"),
  P("where Yₜ is the value of the variable in year t, a is the intercept (estimated value at t = 0), b is the slope (average change per year, in ₹ crore) and eₜ is the random error. The least-squares estimates are obtained by solving the normal equations:"),
  EQ("ΣY = n·a + b·Σt          ΣtY = a·Σt + b·Σt²", "(3.2)"),
  EQ("b = [nΣtY − ΣtΣY] / [nΣt² − (Σt)²]          a = Ȳ − b·t̄", "(3.3)"),
  P([{ t: "(b) Log-linear (exponential) trend. ", bold: true }, "To estimate the compound annual growth rate, the natural logarithm of Y is regressed on time:"]),
  EQ("ln Yₜ = α + β·t + eₜ        Growth rate g = (e^β − 1) × 100", "(3.4)"),
  P([{ t: "(c) Goodness of fit and significance tests.", bold: true }]),
  EQ("R² = SSR / SST = 1 − SSE / SST", "(3.5)"),
  EQ("Adjusted R² = 1 − (1 − R²)(n − 1)/(n − 2)", "(3.6)"),
  EQ("SE of regression = √[SSE / (n − 2)]", "(3.7)"),
  EQ("t = b / SE(b)          F = SSR / [SSE / (n − 2)]", "(3.8)"),
  EQ("Durbin–Watson d = Σ(eₜ − eₜ₋₁)² / Σeₜ²", "(3.9)"),
  P("The 95% prediction interval for a forecast at time t₀ is:", { keepNext: true }),
  EQ("Ŷ₀ ± t(0.025, 8) × SE × √[1 + 1/n + (t₀ − t̄)² / Σ(t − t̄)²]", "(3.10)"),
  P(`The critical t-value at 8 degrees of freedom and 5% significance (two-tailed) is ${f(S.tcrit, 3)}. For n = 10 and one regressor, the Durbin–Watson bounds at 5% are dL = 0.879 and dU = 1.320. Normality of residuals is checked with the Shapiro–Wilk test.`),
  P([{ t: "(d) Ratio analysis ", bold: true }, "(operating margin, net margin, ROE, ROA, debt–equity, asset turnover, interest coverage and CFO-to-profit) is used to support interpretation of the regression results."]),
  H2("3.6 Hypotheses"),
  P([{ t: "H₀: ", bold: true }, "There is no significant linear trend in the variable over time (b = 0)."], { after: 60 }),
  P([{ t: "H₁: ", bold: true }, "There is a significant linear trend in the variable over time (b ≠ 0)."]),
  P("H₀ is rejected when the p-value of the slope is below 0.05. The same hypothesis is tested separately for each of the eight variables."),
  H2("3.7 Software Used"),
  P("Calculations were carried out in Python (pandas, NumPy, SciPy, Matplotlib and Seaborn) and cross-checked manually for revenue using the normal equations (Table 5.1). The same results can be reproduced in MS Excel using the Data Analysis → Regression tool or the LINEST function."),
  H2("3.8 Limitations of the Study"),
  B("Only ten annual observations are available, so statistical tests have limited power and forecasts carry wide confidence bands."),
  B("A time trend is a descriptive model: it shows how a variable has moved but does not explain why. Causes such as raw-material prices, demand cycles and capacity additions are discussed qualitatively."),
  B("The study relies on secondary data rounded to the nearest ₹ crore; small rounding differences may exist."),
  B("Stock variables such as total assets and net worth accumulate over time, which can cause autocorrelated residuals and overstate R²."),
];

const ch4 = [
  H1("CHAPTER 4: FINANCIAL STATEMENTS AND RATIO ANALYSIS"),
  P("This chapter presents the condensed financial statements used for the regression analysis, followed by key ratios that help interpret the trends."),
  H2("4.1 Statement of Profit and Loss"),
  caption("Table 4.1: Income statement summary, FY17–FY26 (₹ crore)"),
  table(yhdr, [
    yrow("Revenue from operations", D.Sales), yrow("Less: Total expenses", D.Expenses), yrow("Operating profit (EBITDA)", D.EBITDA),
    yrow("Add: Other income", D.Other_Income), yrow("Less: Interest", D.Interest), yrow("Less: Depreciation", D.Depreciation),
    yrow("Profit before tax", D.PBT), yrow("Net profit (PAT)", D.Net_Profit), yrow("EPS (₹)", D.EPS, 2),
  ], yw, { size: 17 }),
  note("Source: Annual reports of Apcotex Industries Ltd. (standalone), compiled from Screener.in."),
  P("Revenue increased from ₹388 crore in FY17 to ₹1,442 crore in FY26 – almost 3.7 times. Net profit, however, followed an uneven path: it peaked at ₹108 crore in FY23, halved to ₹54 crore in FY24 and FY25, and recovered to ₹101 crore in FY26. Depreciation rose from ₹15 crore to ₹50 crore and interest from ₹5 crore to ₹17 crore after the new plants were capitalised, which explains much of the profit decline in FY24–FY25."),
  H2("4.2 Balance Sheet"),
  caption("Table 4.2: Balance sheet summary as at 31 March (₹ crore)"),
  table(yhdr, [
    yrow("Equity share capital", D.Equity_Capital), yrow("Reserves & surplus", D.Reserves), yrow("Net worth", D.Net_Worth), yrow("Borrowings", D.Borrowings),
    yrow("Other liabilities", D.Other_Liabilities), yrow("Total liabilities", D.Total_Liabilities),
    yrow("Fixed assets (net)", D.Fixed_Assets), yrow("Capital WIP", D.CWIP), yrow("Investments", D.Investments), yrow("Other assets", D.Other_Assets), yrow("Total assets", D.Total_Assets),
  ], yw, { size: 17 }),
  note("Source: Annual reports of Apcotex Industries Ltd. (standalone), compiled from Screener.in."),
  P("Total assets more than tripled from ₹297 crore to ₹986 crore. Net worth rose steadily from ₹223 crore to ₹621 crore, financed by retained profits. Borrowings rose to about ₹190 crore during the expansion (FY23–FY25) but were cut to ₹96 crore in FY26, showing that the company used strong FY26 cash flows to deleverage."),
  H2("4.3 Cash Flow Statement"),
  caption("Table 4.3: Cash flow statement summary (₹ crore)"),
  table(yhdr, [yrow("Operating activities", D.CFO), yrow("Investing activities", D.CFI), yrow("Financing activities", D.CFF), yrow("Net cash flow", D.Net_Cash_Flow)], yw, { size: 17 }),
  note("Source: Annual reports of Apcotex Industries Ltd. (standalone), compiled from Screener.in."),
  P("Operating cash flow was positive in every year, which is a sign of a fundamentally sound business. Investing outflows peaked at ₹179 crore in FY23, the main capex year, funded partly by borrowings (financing inflow of ₹71 crore). In FY26, operating cash flow reached a record ₹203 crore, which allowed the company to repay debt and pay dividends (financing outflow of ₹141 crore)."),
  img("fig_cf.png", 291),
  note("Source: Table 4.3."),
  H2("4.4 Key Financial Ratios"),
  caption("Table 4.4: Key financial ratios"),
  table(["Ratio", ...years], [
    yrow("Sales growth (%)", R.Growth, 1), yrow("Operating margin (%)", R.OPM, 1), yrow("Net profit margin (%)", R.NPM, 1),
    yrow("Return on equity (%)", R.ROE, 1), yrow("Return on assets (%)", R.ROA, 1), yrow("Debt–equity (x)", R.DE, 2),
    yrow("Asset turnover (x)", R.ATO, 2), yrow("Interest coverage (x)", R.ICR, 1), yrow("CFO / Net profit (x)", R.CFO_NP, 2),
  ], yw, { size: 17 }),
  note("Computed by the author. ROE = PAT / Net worth; ROA = PAT / Total assets; Debt–equity = Borrowings / Net worth; Interest coverage = (PBT + Interest) / Interest."),
  img("fig_ratios.png", 291),
  note("Source: Table 4.4."),
  P("Operating margins have stayed in a band of roughly 7% to 15% without a clear upward trend, and ROE has swung between 7% and 25%. Solvency is strong: the debt–equity ratio never exceeded 0.36 and interest coverage stayed above 5 times even at the peak of borrowing. CFO exceeded net profit in six of ten years, indicating good earnings quality."),
];

// ---- chapter 5 tables
const workRows = D.Sales.map((y, i) => { const tt = i + 1; return [years[i], tt, f0(y), tt * tt, f0(tt * y), f(S.yhat[i], 1), f(S.e[i], 1)]; });
workRows.push(["Total (Σ)", f0(work.sum_t), f0(work.sum_y), f0(work.sum_t2), f0(work.sum_ty), f(S.yhat.reduce((a, b) => a + b, 0), 1), "0.0"]);
const order = [["Sales", "Revenue"], ["Expenses", "Total expenses"], ["EBITDA", "Operating profit"], ["Net_Profit", "Net profit (PAT)"], ["EPS", "EPS (₹)"], ["Total_Assets", "Total assets"], ["Net_Worth", "Net worth"], ["CFO", "Cash from operations"]];
const sumRows = order.map(([k, l]) => { const r = res[k]; return [l, f(r.a), f(r.b), f(r.se_b), f(r.t_b), pfmt(r.p_b), f(r.r2, 3), f(r.adj, 3), r.p_b < 0.05 ? "Significant" : "Not sig."]; });
const anovaRows = [];
for (const [k, l] of [["Sales", "Revenue"], ["Net_Profit", "Net profit"]]) {
  const r = res[k];
  anovaRows.push([l + " – Regression", f(r.ssr), "1", f(r.ssr), f(r.F), pfmt(r.pF)]);
  anovaRows.push([l + " – Residual", f(r.sse), "8", f(r.sse / 8), "", ""]);
  anovaRows.push([l + " – Total", f(r.sst), "9", "", "", ""]);
}
const logRows = [["Sales", "Revenue"], ["EBITDA", "Operating profit"], ["Net_Profit", "Net profit"], ["Total_Assets", "Total assets"], ["Net_Worth", "Net worth"]].map(([k, l]) => {
  const r = logres[k]; return [l, f(r.a, 3), f(r.b, 4), f(r.r2, 3), pfmt(r.p_b), f(r.cagr * 100, 1) + "%"];
});
const fcRows = [["Sales", "Revenue"], ["EBITDA", "Operating profit"], ["Net_Profit", "Net profit"], ["EPS", "EPS (₹)"], ["Total_Assets", "Total assets"], ["Net_Worth", "Net worth"], ["CFO", "Cash from operations"]].map(([k, l]) => {
  const r = res[k], d = k === "EPS" ? 2 : 0;
  return [l, f(D[k][9], d), f(r.fc.FY27[0], d), `${f(r.fc.FY27[1], d)} – ${f(r.fc.FY27[2], d)}`, f(r.fc.FY28[0], d), `${f(r.fc.FY28[1], d)} – ${f(r.fc.FY28[2], d)}`];
});
const dwVerdict = (d) => (d < 0.879 ? "Positive autocorrelation" : d < 1.32 ? "Inconclusive" : d <= 4 - 1.32 ? "No autocorrelation" : d <= 4 - 0.879 ? "Inconclusive" : "Negative autocorrelation");
const diagRows = order.map(([k, l]) => { const r = res[k]; return [l, f(r.dw), dwVerdict(r.dw), f(r.sw_p, 3), r.sw_p < 0.05 ? "Not normal" : "Normal"]; });

const ch5 = [
  H1("CHAPTER 5: REGRESSION ANALYSIS AND RESULTS"),
  H2("5.1 Fitting the Revenue Trend – Worked Computation"),
  P("To show how the least-squares line is obtained, the computation for revenue is presented in full. With t = 1 for FY17 and t = 10 for FY26:"),
  caption("Table 5.1: Least-squares computation for revenue (₹ crore)"),
  table(["Year", "t", "Sales (Y)", "t²", "tY", "Fitted Ŷ", "Residual e"], workRows, [1200, 900, 1300, 1000, 1500, 1500, 1626], { boldLast: true }),
  note("Fitted values and residuals computed by the author."),
  P("Substituting the totals into equation (3.3):"),
  EQ(`b = [10 × ${f0(work.sum_ty)} − 55 × ${f0(work.sum_y)}] / [10 × 385 − 55²] = ${f0(10 * work.sum_ty - 55 * work.sum_y)} / 825 = ${f(S.b)}`),
  EQ(`a = Ȳ − b·t̄ = ${f(work.ybar, 1)} − ${f(S.b)} × 5.5 = ${f(S.a)}`),
  P("The fitted revenue trend equation is therefore:", { keepNext: true }),
  EQ(`Ŷ(Sales) = ${f(S.a)} + ${f(S.b)}·t`, "(5.1)"),
  P(`This means that revenue has increased, on average, by ₹${f(S.b)} crore every year over the ten-year period. The intercept of ₹${f(S.a)} crore is the trend value at t = 0 (FY16); it is a mathematical starting point of the line rather than a value with direct economic meaning.`),
  img("fig_sales.png", 326),
  note("Source: Author’s computation. The square markers for FY27–FY28 show point forecasts with 95% prediction intervals."),

  H2("5.2 Summary of Linear Trend Regressions"),
  P("The same procedure was applied to all eight variables. The results are summarised below."),
  caption("Table 5.2: Linear trend regression results  (Y = a + b·t,  n = 10,  df = 8)"),
  table(["Variable (Y)", "a", "b (slope)", "SE(b)", "t-stat", "p-value", "R²", "Adj. R²", "Result at 5%"], sumRows, [1700, 850, 900, 800, 800, 950, 700, 800, 1526], { size: 17 }),
  note("Critical t (0.025, 8) = 2.306. ‘Significant’ means H₀: b = 0 is rejected."),
  P([{ t: "Interpretation. ", bold: true }, `Six of the eight variables show a statistically significant upward trend. Revenue (b = ${f(S.b)}, R² = ${f(S.r2, 3)}) and total expenses (b = ${f(EX.b)}, R² = ${f(EX.r2, 3)}) both rise strongly, but expenses absorb about ${f(EX.b / S.b * 100, 0)}% of the annual increase in revenue. Operating profit rises by ₹${f(EB.b)} crore a year (R² = ${f(EB.r2, 3)}). Total assets (R² = ${f(TA.r2, 3)}) and net worth (R² = ${f(NW.r2, 3)}) have the best fit, reflecting continuous reinvestment of profits. Operating cash flow also has a significant positive trend (p = ${f(CF.p_b, 3)}).`]),
  P(`In contrast, the trends in net profit (b = ${f(NP.b)}, p = ${f(NP.p_b, 3)}) and EPS (p = ${f(EPS.p_b, 3)}) are not significant at 5% and explain less than 40% of the variation. H₀ cannot be rejected for these two variables: profit has risen over the decade, but too irregularly for the upward trend to be statistically reliable.`),

  H2("5.3 Analysis of Variance (ANOVA)"),
  caption("Table 5.3: ANOVA for the revenue and net profit trend models"),
  table(["Source", "Sum of squares", "df", "Mean square", "F", "Sig. (p)"], anovaRows, [2626, 1600, 600, 1600, 1100, 1500], { size: 18 }),
  note("F critical (1, 8) at 5% = 5.32."),
  P(`For revenue, F = ${f(S.F)} far exceeds the critical value of 5.32, so the model is highly significant. For net profit, F = ${f(NP.F)} is below 5.32, confirming that the linear time trend does not significantly explain profit movements.`),
  img("fig_np.png", 326),
  note("Source: Author’s computation."),
  P(`Figure 5.2 shows why: actual profit is above the trend line in FY22–FY23 (the nitrile glove boom) and well below it in FY20 (COVID-19) and FY24–FY25 (new plants under-utilised and higher depreciation). The standard error of the profit regression (₹${f(NP.se_reg)} crore) is large relative to the average profit of about ₹60 crore.`),

  H2("5.4 Trend in Total Assets and Net Worth"),
  img("fig_ta.png", 326),
  note("Source: Author’s computation."),
  img("fig_nw.png", 326),
  note("Source: Author’s computation."),
  P(`Total assets grew by ₹${f(TA.b)} crore a year and net worth by ₹${f(NW.b)} crore a year. Since net worth grows by roughly half the rate of total assets, the balance is funded by current liabilities and, during FY23–FY25, by borrowings. Both series lie close to their trend lines, but their low Durbin–Watson statistics (Table 5.6) indicate positive autocorrelation, which is typical of cumulative balance-sheet items; the very high R² values should therefore be read with some caution.`),

  H2("5.5 Log-linear Trend and Compound Growth Rates"),
  caption("Table 5.4: Log-linear (exponential) trend results  (ln Y = α + β·t)"),
  table(["Variable", "α", "β", "R²", "p-value", "Annual growth rate"], logRows, [2400, 1200, 1200, 1100, 1300, 1826]),
  note("Growth rate = (e^β − 1) × 100."),
  img("fig_log.png", 309),
  note("Source: Author’s computation."),
  P(`The exponential model gives a trend growth rate of ${f(LS.cagr * 100, 1)}% per year for revenue, ${f(logres.EBITDA.cagr * 100, 1)}% for operating profit, ${f(logres.Total_Assets.cagr * 100, 1)}% for total assets and ${f(logres.Net_Worth.cagr * 100, 1)}% for net worth. Net profit grows at ${f(logres.Net_Profit.cagr * 100, 1)}% but, again, this estimate is not statistically significant (p = ${f(logres.Net_Profit.p_b, 3)}). The fit of the linear (R² = ${f(S.r2, 3)}) and exponential (R² = ${f(LS.r2, 3)}) revenue models is almost identical, so both are reasonable descriptions of the past.`),

  H2("5.6 Forecasts for FY27 and FY28"),
  caption("Table 5.5: Linear trend forecasts with 95% prediction intervals (₹ crore)"),
  table(["Variable", "FY26 actual", "FY27 forecast", "FY27 95% PI", "FY28 forecast", "FY28 95% PI"], fcRows, [2026, 1200, 1300, 1500, 1300, 1700], { size: 18 }),
  P(`On the linear trend, revenue is projected at about ₹${f0(S.fc.FY27[0])} crore in FY27 and ₹${f0(S.fc.FY28[0])} crore in FY28; the exponential model gives a higher FY27 estimate of about ₹${f0(LS.fc_exp.FY27)} crore. Net profit is projected at about ₹${f0(NP.fc.FY27[0])} crore for FY27, but its prediction interval (₹${f0(NP.fc.FY27[1])}–${f0(NP.fc.FY27[2])} crore) is so wide that the forecast has little practical value – a direct consequence of the weak R².`),
  P([{ t: "Reality check: ", bold: true }, "For the first quarter of FY27 (April–June 2026) the company reported revenue of ₹526 crore and net profit of ₹79 crore, with an operating margin of 22%, and trailing-twelve-month revenue of ₹1,591 crore. Revenue is therefore already running above the linear trend, closer to the exponential path, and profit is running well above its trend forecast. This illustrates the main weakness of time-trend models: they extrapolate the past and cannot anticipate turning points such as a recovery in plant utilisation."]),

  H2("5.7 Residual Diagnostics"),
  caption("Table 5.6: Residual diagnostics for the linear trend models"),
  table(["Variable", "Durbin–Watson d", "Autocorrelation (dL = 0.879, dU = 1.320)", "Shapiro–Wilk p", "Residuals"], diagRows, [2026, 1400, 2800, 1400, 1400], { size: 18 }),
  img("fig_resid.png", 257),
  note("Source: Author’s computation."),
  P(`The flow variables – revenue, expenses, operating profit, net profit, EPS and CFO – show no serious autocorrelation (d above or near dU). Total assets and net worth show positive autocorrelation, as explained in Section 5.4. The revenue residuals fail the normality test (p = ${f(S.sw_p, 3)}) because of the single large jump in FY22, when revenue grew 77%; the residual chart shows revenue below trend until FY21 and above it from FY22 onward, suggesting a structural shift in the scale of the business after FY21 rather than purely random variation.`),

  H2("5.8 Supplementary Analysis: Net Profit on Revenue"),
  P("Because profit does not follow time closely, a simple regression of net profit on revenue was also estimated to check whether higher sales lead to higher profit:"),
  EQ(`Net Profit = ${f(sup.a)} + ${f(sup.b, 4)} × Sales        R² = ${f(sup.r2, 3)},  p = ${f(sup.p_b, 3)}`, "(5.2)"),
  P(`The relationship is significant at 5%: on average, every additional ₹100 crore of revenue has been associated with about ₹${f(sup.b * 100, 1)} crore of additional net profit. However, revenue explains less than half of the variation in profit, showing that margins – driven by raw-material prices, product mix and fixed costs – matter as much as volume.`),
];

const ch6 = [
  H1("CHAPTER 6: FINDINGS"), ...newList(),
  N([{ t: "Strong and significant revenue growth. ", bold: true }, `Revenue grew by ₹${f(S.b)} crore a year on average (R² = ${f(S.r2, 3)}, p < 0.001), a trend compound growth rate of ${f(LS.cagr * 100, 1)}% per year. The company has nearly quadrupled its scale in ten years.`]),
  N([{ t: "Profit growth is weak and not statistically significant. ", bold: true }, `The net profit trend explains only ${f(NP.r2 * 100, 0)}% of profit variation and is not significant at 5% (p = ${f(NP.p_b, 3)}). The same is true of EPS. Growth in scale has not produced steady growth in earnings.`]),
  N([{ t: "Costs grow almost as fast as sales. ", bold: true }, `Total expenses rise by ₹${f(EX.b)} crore a year against revenue growth of ₹${f(S.b)} crore, so about ${f(EX.b / S.b * 100, 0)}% of every additional rupee of sales is consumed by costs. Operating margins have stayed within 7–15% without improving.`]),
  N([{ t: "Profits are cyclical. ", bold: true }, "Actual profit was far above trend in FY22–FY23 (glove-related nitrile latex demand) and far below trend in FY20 (COVID-19) and FY24–FY25 (new capacity, higher depreciation and interest). The business is exposed to raw-material and demand cycles."]),
  N([{ t: "Heavy, steady investment. ", bold: true }, `Total assets grew by ₹${f(TA.b)} crore a year (${f(logres.Total_Assets.cagr * 100, 1)}% p.a.), slightly faster than revenue. Fixed assets more than doubled in FY23, which temporarily lowered ROA from 16.4% (FY22) to about 5.4% (FY25).`]),
  N([{ t: "Shareholders’ funds grow consistently. ", bold: true }, `Net worth increased by ₹${f(NW.b)} crore a year (R² = ${f(NW.r2, 3)}), funded by retained earnings, while the company still maintained a healthy dividend payout.`]),
  N([{ t: "Sound solvency and cash generation. ", bold: true }, `Debt–equity never exceeded 0.36 and fell to 0.15 in FY26; interest coverage stayed above 5 times. Operating cash flow was positive every year and has a significant upward trend (₹${f(CF.b)} crore a year), reaching a record ₹203 crore in FY26.`]),
  N([{ t: "Sales drive profit, but only partly. ", bold: true }, `Regressing profit on revenue gives a significant slope of ${f(sup.b, 3)} (about ₹${f(sup.b * 100, 1)} crore of profit per ₹100 crore of sales), but revenue explains only ${f(sup.r2 * 100, 0)}% of profit variation.`]),
  N([{ t: "A turnaround is under way. ", bold: true }, "FY26 profit nearly doubled to ₹101 crore and Q1 FY27 showed a 22% operating margin, both well above the profit trend, suggesting the FY23–FY24 expansion is starting to deliver returns."]),
  N([{ t: "Limits of trend forecasting. ", bold: true }, "Forecasts for revenue and the balance sheet are reasonably precise, but profit forecasts have very wide prediction intervals, so time-trend models should not be used alone to forecast Apcotex’s earnings."]),
];

const ch7 = [
  H1("CHAPTER 7: SUGGESTIONS"), ...newList(),
  N([{ t: "Raise capacity utilisation of the new plants. ", bold: true }, "Since depreciation and interest on the new nitrile latex and multi-purpose latex plants are largely fixed, faster ramp-up through new customers, export orders and product approvals will have the largest effect on profit."]),
  N([{ t: "Protect margins against raw-material swings. ", bold: true }, "Styrene, butadiene and acrylonitrile prices move with crude oil. The company should strengthen price-pass-through clauses in customer contracts, consider longer-term supply agreements, and use hedging for imported inputs and foreign-exchange exposure."]),
  N([{ t: "Improve the product mix. ", bold: true }, "A greater share of specialty, high-value grades (e.g. nitrile powders, specialty latexes for construction chemicals and paper) would reduce dependence on commodity-like volumes and lift operating margins above the 7–15% range seen so far."]),
  N([{ t: "Reduce dependence on cyclical glove demand. ", bold: true }, "The FY22–FY25 swing shows the risk of concentration in nitrile latex for gloves. Diversifying across end-use industries and export geographies will make earnings more stable and predictable."]),
  N([{ t: "Keep leverage low and evaluate acquisitions carefully. ", bold: true }, "The company did well to reduce borrowings to ₹96 crore in FY26. Any new acquisition, such as the agreement announced in October 2026, should be funded prudently and evaluated on its expected return on capital employed."]),
  N([{ t: "Manage working capital tightly. ", bold: true }, "Receivable days of 60–70 days tie up cash as sales grow. Better credit control and the use of channel financing can release cash for growth."]),
  N([{ t: "Phase future capex with demand. ", bold: true }, "The FY24–FY25 profit dip shows the cost of adding large capacity ahead of demand. Future expansion (such as the planned increase of nitrile latex capacity) should be phased in line with confirmed demand."]),
  N([{ t: "For investors and analysts: ", bold: true }, "use revenue and balance-sheet trends to judge scale, but rely on margin, utilisation and raw-material indicators – rather than a simple time trend – to assess future earnings."]),
];

const ch8 = [
  H1("CHAPTER 8: CONCLUSION"),
  P("This study applied linear and log-linear trend regression to ten years of financial statements of Apcotex Industries Limited. The analysis shows a company that has grown its scale strongly and consistently: revenue, expenses, operating profit, total assets, net worth and operating cash flow all have statistically significant upward trends, with revenue growing at about 16% a year and the asset base at about 16.5% a year."),
  P("The most important result, however, is that net profit and EPS do not show a statistically significant trend. Earnings have moved in cycles driven by raw-material prices, the pandemic-era glove boom and the timing of a large capacity expansion. Costs have grown almost in step with revenue, so margins have not expanded with scale."),
  P("Financially, the company remains sound, with low debt, comfortable interest coverage and positive operating cash flow every year. The record cash flow of FY26, the recovery in profit and the strong start to FY27 suggest that the recent investments are beginning to pay off. If Apcotex can raise utilisation of its new plants, improve its product mix and protect margins against input-cost volatility, it has the potential to convert its proven revenue growth into steadier and higher profit growth in the coming years."),
  P("From a methodological point of view, the study demonstrates both the value and the limits of trend regression in financial statement analysis: it is an excellent tool for summarising long-term growth and testing its reliability, but it must be combined with ratio analysis and an understanding of the business to interpret and forecast profitability."),
];

const refs = [
  H1("REFERENCES"),
  ...[
    "Apcotex Industries Ltd. (2017–2026). Annual Reports, FY2016-17 to FY2025-26. Retrieved from https://www.bseindia.com and https://www.apcotex.com",
    "Apcotex Industries Ltd. (2026). Corporate history – Apcotex over the years. https://apcotex.com/corporate-history",
    "Apcotex Industries Ltd. Investor presentations and stock exchange filings, 2020–2026. BSE India (Scrip code 523694).",
    "Screener.in (2026). Apcotex Industries Ltd – standalone financial statements, ratios and shareholding. https://www.screener.in/company/APCOTEXIND/ (accessed 23 October 2026).",
    "ICRA Limited. Rating rationale – Apcotex Industries Limited. https://www.icra.in",
    "Arihant Capital Markets. Apcotex Industries Ltd – About the company. https://www.arihantcapital.com/company-information/about-company/2706",
    "StockEdge Blog. Apcotex Industries – company analysis. https://blog.stockedge.com",
    "Gujarati, D. N., & Porter, D. C. (2009). Basic Econometrics (5th ed.). McGraw-Hill.",
    "Gupta, S. P. (2021). Statistical Methods (46th ed.). Sultan Chand & Sons.",
    "Khan, M. Y., & Jain, P. K. (2018). Financial Management: Text, Problems and Cases (8th ed.). McGraw-Hill Education.",
    "Subramanyam, K. R. (2014). Financial Statement Analysis (11th ed.). McGraw-Hill Education.",
    "Durbin, J., & Watson, G. S. (1951). Testing for serial correlation in least squares regression II. Biometrika, 38(1/2), 159–177.",
  ].map((t) => new Paragraph({ numbering: { reference: "refs", level: 0 }, alignment: AlignmentType.LEFT, spacing: { after: 100, line: 280 }, children: [run(t, { size: 22 })] })),
];

const annex = [
  H1("ANNEXURE: DATA AND MS EXCEL REPLICATION"), ...newList(),
  P("The regression results in Chapter 5 can be reproduced in MS Excel as follows:"),
  N("Enter t = 1 to 10 in column A and the variable (e.g. Sales) in column B."),
  N("For slope and intercept use =SLOPE(B2:B11, A2:A11) and =INTERCEPT(B2:B11, A2:A11); for R² use =RSQ(B2:B11, A2:A11)."),
  N("For the full output (standard errors, t-statistics, ANOVA), use Data → Data Analysis → Regression with Input Y = B2:B11 and Input X = A2:A11."),
  N("For the growth rate, regress =LN(B2:B11) on t and compute =EXP(slope) − 1."),
  N("For a forecast use =FORECAST.LINEAR(11, B2:B11, A2:A11)."),
  caption("Table A.1: Regression input data (₹ crore)"),
  table(["Year", "t", "Sales", "Expenses", "EBITDA", "PAT", "EPS (₹)", "Total assets", "Net worth", "CFO"],
    years.map((y, i) => [y, i + 1, f0(D.Sales[i]), f0(D.Expenses[i]), f0(D.EBITDA[i]), f0(D.Net_Profit[i]), f(D.EPS[i]), f0(D.Total_Assets[i]), f0(D.Net_Worth[i]), f0(D.CFO[i])]),
    [800, 500, 900, 1000, 900, 800, 900, 1100, 1026, 1100], { size: 18 }),
];

// ---------------------------------------------------------------- document
const page = { size: { width: 11906, height: 16838 } };
const doc = new Document({
  features: { updateFields: true },
  creator: "Chirag Solanki",
  title: "Trend Regression Analysis of Apcotex Industries Ltd",
  styles: {
    default: { document: { run: { font: FONT, size: 24 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 30, bold: true, font: FONT, color: ACCENT }, paragraph: { spacing: { before: 120, after: 280 }, alignment: AlignmentType.CENTER, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 25, bold: true, font: FONT, color: ACCENT }, paragraph: { spacing: { before: 240, after: 120 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
    { reference: "nums", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
    { reference: "refs", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "[%1]", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 540 } } } }] },
  ] },
  sections: [
    { properties: { page: { ...page, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } }, children: titlePage },
    { properties: { page: { ...page, margin: { top: 1440, bottom: 1300, left: 1440, right: 1440 }, pageNumbers: { start: 1 } } },
      headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: "Financial Statement Analysis (MBA7164) – Apcotex Industries Ltd.", font: FONT, size: 18, italics: true, color: "777777" })] })] }) },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 20 })] })] }) },
      children: [...declaration, ...ack, ...toc, ...execSummary, ...ch1, ...ch2, ...ch3, ...ch4, ...ch5, ...ch6, ...ch7, ...ch8, ...refs, ...annex] },
  ],
});

fs.mkdirSync(path.dirname(OUT), { recursive: true });
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(OUT, buf); console.log("Saved " + path.relative(ROOT, OUT)); });
