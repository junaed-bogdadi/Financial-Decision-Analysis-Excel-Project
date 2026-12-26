
<div align="center">

# Financial Decision Analysis in Excel

### Risk & Return Analysis | Sales Forecasting | Financial Ratio Analysis

![Excel](https://img.shields.io/badge/Microsoft_Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Finance](https://img.shields.io/badge/Financial_Analytics-0F172A?style=for-the-badge)
![Forecasting](https://img.shields.io/badge/Predictive_Analysis-2563EB?style=for-the-badge)

**Transforming financial data into actionable business insights.**

[Explore the Workbook](./Financial_Analysis_Solved.xlsx) · [Key Findings](#key-findings) · [Methodology](#analytical-methodology)

</div>

---

## Executive Summary

This Microsoft Excel project demonstrates a structured approach to financial decision-making through investment risk assessment, statistical sales forecasting, financial performance evaluation, and data reconciliation.

The project combines three analytical case studies to evaluate investment alternatives, measure forecasting accuracy, identify financial risks, and support informed business decisions.

## Project Highlights

<div align="center">

| Alpha Expected Return | Beta Expected Return | Year 6 Forecast | Forecast Shortfall |
| :---: | :---: | :---: | :---: |
| **7.50%** | **17.50%** | **$169,100** | **61.56%** |

</div>

![Financial Decision Summary](./01-financial-decision-summary.png)

---

## Business Objectives

- Evaluate investment opportunities based on expected return and risk.
- Measure volatility under different economic scenarios.
- Develop a statistical sales forecasting model.
- Assess the impact of an unexpected market shock.
- Evaluate profitability, liquidity, leverage, and operational efficiency.
- Validate financial data through reconciliation checks.
- Translate quantitative findings into business recommendations.

---

## 1. Investment Risk & Return Analysis

Two investment alternatives, Alpha and Beta, were evaluated under recession, normal growth, and economic boom scenarios.

![Risk and Return Analysis](./02-risk-and-return-analysis.png)

### Investment Comparison

| Financial Metric | Alpha | Beta |
| :--- | ---: | ---: |
| Expected Return | 7.50% | 17.50% |
| Sample Standard Deviation | 10.15% | 50.08% |
| Probability-Weighted Volatility | 6.95% | 34.73% |
| Probability of Loss | 20.00% | 20.00% |
| Worst-Case Return | -5.00% | -40.00% |

**Business Insight:** Beta offers a higher expected return but carries substantially greater volatility and downside exposure. Alpha is comparatively suitable for the case study's downside-sensitive investment mandate.

---

## 2. Sales Forecasting & Variance Analysis

A linear regression model was developed using five years of historical sales data to estimate Year 6 performance.

![Sales Forecast and Variance Analysis](./03-sales-forecast-and-variance.png)

### Forecast Performance

| Metric | Result |
| :--- | ---: |
| Annual Trend Slope | $13,700 |
| Regression Intercept | $86,900 |
| Historical R-Squared | 99.94% |
| Year 6 Forecast | $169,100 |
| Year 6 Actual Sales | $65,000 |
| Forecast Variance | -$104,100 |
| Percentage Variance | -61.56% |

**Business Insight:** Despite a strong historical regression fit, actual sales fell significantly below expectations following a market shock. This demonstrates the limitations of relying exclusively on historical trends.

---

## 3. Financial Ratio Analysis

Seventeen financial metrics were evaluated across the 2018–2020 reporting period to assess financial health and operational performance.

![Financial Ratio Analysis](./04-financial-ratio-analysis.png)

### Key Performance Indicators

| Financial KPI | 2018 | 2019 | 2020 |
| :--- | ---: | ---: | ---: |
| Gross Profit Margin | 66.66% | 69.65% | 68.17% |
| Net Profit Margin | 17.45% | 22.87% | 16.46% |
| Current Ratio | 5.17x | 14.64x | 7.49x |
| Quick Ratio | 4.99x | 13.13x | 3.03x |
| Inventory Turnover | N/A | 8.66x | 5.26x |
| Inventory Days | N/A | 42.2 | 69.4 |
| Return on Assets | 16.10% | 24.30% | 41.86% |
| Return on Equity | 20.58% | 27.27% | 50.82% |
| Interest Coverage | 49.07x | 70.50x | 62.76x |

The analysis covers:

- Profitability Analysis
- Liquidity Analysis
- Operational Efficiency
- Leverage Analysis
- Revenue and Profit Growth
- Inventory Management
- Asset Utilization

---

## 4. Financial Data Validation & Reconciliation

The underlying financial data was consolidated and checked for internal consistency across all three reporting years.

![Financial Data and Reconciliation](./05-financial-data-reconciliation.png)

| Validation Check | 2018 | 2019 | 2020 |
| :--- | ---: | ---: | ---: |
| Balance Sheet Difference | 0 | 0 | 0 |
| Net Profit Bridge Difference | 0 | 0 | 0 |

Both reconciliation checks returned zero differences across all three years, confirming that the tested financial relationships reconcile within the supplied dataset.

---

## Analytical Methodology

The project applies formula-driven financial and statistical analysis using Microsoft Excel.

| Excel Function / Technique | Application |
| :--- | :--- |
| `SUMPRODUCT()` | Probability-weighted expected return |
| `STDEV()` | Sample standard deviation |
| `SQRT()` | Probability-weighted volatility |
| `SUMIF()` | Probability of investment loss |
| `SLOPE()` | Linear regression slope |
| `INTERCEPT()` | Regression intercept |
| `RSQ()` | Historical regression fit |
| `AVERAGE()` | Average inventory and ratio calculations |
| `IF()` / `IFERROR()` | Conditional logic and error handling |
| Cross-sheet References | Integrated financial reporting |
| Line Chart | Actual versus forecast visualization |

### Core Financial Calculations

- Expected Return = Sum of Probability × Scenario Return
- Gross Margin = Gross Profit / Revenue
- Net Profit Margin = Net Profit / Revenue
- Current Ratio = Current Assets / Current Liabilities
- Quick Ratio = (Current Assets − Inventory) / Current Liabilities
- Inventory Days = 365 / Inventory Turnover
- Forecast Variance = Actual Sales − Forecast Sales
- Variance (%) = Forecast Variance / Forecast Sales × 100

---

## Key Findings

- Beta generated a higher expected return but carried significantly greater investment risk.
- Actual sales fell 61.56% below the Year 6 forecast.
- Revenue increased by 37.51% in 2020, while net profit declined by 1.01%.
- Net profit margin decreased from 22.87% to 16.46% between 2019 and 2020.
- Inventory days increased from 42.2 to 69.4 days, indicating slower inventory turnover.
- Short-term liquidity ratios weakened in 2020 compared with 2019.
- All balance sheet and net profit bridge reconciliation differences were zero.

---

## Business Recommendations

- Align investment selection with risk tolerance and return objectives.
- Incorporate downside scenarios into financial planning and forecasting.
- Investigate rising costs and declining net profit margins.
- Review inventory management practices to improve operational efficiency.
- Monitor liquidity indicators and working capital performance regularly.
- Update forecasting assumptions when market conditions change.

---

## Data Source & Analytical Limitations

This project uses classroom case-study data from Data Solution 360, Data Analyst Batch 2625, Class 22.

- The financial ratio analysis covers 2018–2020.
- Metrics requiring unavailable 2017 data are marked as N/A.
- ROA, ROE, and asset turnover use closing balances.
- Inventory turnover follows the case-study methodology using COGS plus depreciation and amortization.
- Historical regression fit does not guarantee future forecasting accuracy.

---

## Tools & Skills Demonstrated

- Microsoft Excel
- Financial Modeling
- Financial Statement Analysis
- Risk and Return Assessment
- Statistical Analysis
- Linear Regression
- Sales Forecasting
- Variance Analysis
- Financial Ratio Analysis
- Data Visualization
- Financial Data Reconciliation
- Business Intelligence
- Analytical Thinking

---

## Project Workbook

[Download the Excel Workbook](./Financial_Analysis_Solved.xlsx)

Open the workbook in Microsoft Excel to explore the underlying calculations, financial models, scenario inputs, and analytical outputs.

---

<div align="center">

### Developed by Junaed Bogdadi

**Financial Analytics | Data Analysis | Microsoft Excel**

[GitHub Portfolio](https://github.com/junaed-bogdadi)

*Data-driven analysis. Evidence-based decisions.*

</div>
