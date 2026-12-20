# Automated Retail Profit & Discount Leak Analysis

![Dashboard Preview](dashboard.png)

> **Portfolio Project:** An end-to-end automated retail reporting pipeline built with Microsoft Excel, Power Query, and VBA.

## Project Overview

This project transforms the Kaggle **Sample Superstore** dataset (~10,000 rows) into a decision-ready executive reporting system. It replaces repetitive manual reporting with a repeatable, automated workflow that identifies hidden profit leaks and enables one-click executive PDF reporting.

**Primary goals**

- Eliminate manual reporting bottlenecks.
- Identify hidden profit leaks across discount tiers, regions, categories, and shipping performance.
- Deliver a clean, executive-ready dashboard with one-click PDF export.

## Key Business Insights & Findings

### The 20% Discount Cliff

- Every discount tier from **21% to 80%** turns negative on average.
- These tiers drain **over P135,000 in total profit**.
- The **61%–70% tier loses P40,075.36**, while the **71%–80% tier loses P30,539.04**.
- The findings show that aggressive discounting—not ordinary pricing—is the dominant profit-leak driver.

### Top 3 Regional & Category Underperformers

| Regional & Category Combination | Profit Loss |
|---|---:|
| East Tables | -P11,025.38 |
| South Tables | -P4,623.06 |
| Central Furnishings | -P3,906.22 |
| **Combined Loss** | **-P19,554.66** |

### Shipping Impact

- Both **Delayed** and **Fast** shipping categories remain net profitable.
- Shipping delays are **not the primary profit leak** compared with excessive discounting and unprofitable sub-categories.
- Shipping performance should therefore be monitored, but it should not be treated as the first-order profit problem.

### Executive Recommendation

- **Cap discounts at 20% next quarter.**
- **Halt aggressive promotions** on the top three regional underperformers.
- Focus on **core pricing and promotion discipline** before treating shipping delays as a primary profit driver.

## Technical Architecture & Features

### Power Query (ETL)

- Automates ingestion from raw CSV files.
- Enforces consistent data types.
- Engineers:
  - `Ship Days`
  - `Profit Margin %`
- Applies conditional standardization for:
  - `Shipping Performance`: **Fast / Standard / Delayed**

### Excel Analytics & Dashboard

- Uses dynamic formulas, PivotTables, and PivotCharts.
- Keeps all dashboard values formula-driven with **zero hardcoded numbers**.
- Provides a clean, gridline-free `Dashboard` tab for executive reporting.
- Separates supporting analysis into:
  - `Pivot_Staging`
  - `Raw_Exceptions`

### VBA Automation (`.xlsm`)

- **`ExportDashboardToPDF`**
  - One-click macro that exports only the Executive Summary dashboard tab.
  - Produces a **landscape, 1x1 page PDF**.
  - Saves the file as `Executive_Report_YYYY-MM-DD.pdf` in the same folder as the workbook.
- **Refresh & Timestamp**
  - One-click refresh workflow with a timestamp update.
- **Exception Highlighter**
  - Highlights Profit Margins below **-20%** for rapid exception review.

## Repository Contents

| File | Purpose |
|---|---|
| [`Book1.xlsm`](Book1.xlsm) | Main macro-enabled workbook containing the Dashboard, PivotTables, Power Query, and VBA automation. |
| [`Executive_Report_2026-12-20.pdf`](Executive_Report_2026-12-20.pdf) | Sample one-page landscape executive report exported through the VBA automation. |

## How to Use

1. Download [`Book1.xlsm`](Book1.xlsm) locally.
   - A local download avoids OneDrive URL path issues during PDF export.
2. Open the workbook in Microsoft Excel and **enable macros** when prompted.
3. Use **Data → Refresh All** to update the report from the source CSV files.
4. Click the **Export** button to generate a dated PDF report.

> The generated PDF is saved beside the workbook as `Executive_Report_YYYY-MM-DD.pdf`.
