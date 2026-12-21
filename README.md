# Automated Retail Profit & Discount Leak Analysis
![Architecture Preview](PANDD.jpg)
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
| [`drop_the_raw_files_here/`](drop_the_raw_files_here/) | Source folder used by the workbook's Power Query. |

## How to Use

### 1. Prepare the project

1. Download or clone the entire project folder, not only `Book1.xlsm`.
2. Keep `Book1.xlsm` beside the `drop_the_raw_files_here` folder.
3. Save the workbook to a normal local folder. Avoid opening it directly from a browser or a OneDrive URL, because the export macro requires a saved local workbook path.

### 2. Open and enable the workbook

1. Open [`Book1.xlsm`](Book1.xlsm) in desktop Microsoft Excel for Windows.
2. If Excel shows a security warning, choose **Enable Content** only if you trust this project.
3. Confirm that the workbook contains these tabs:
   - `Dashboard`
   - `Pivot_Staging`
   - `Raw_Exceptions`

### 3. Load or update the source data

The Power Query reads CSV files from `drop_the_raw_files_here`.

- The folder currently contains:
  - `Sample_ Superstore.csv` — the full Sample Superstore dataset.
  - `superstore_sample_20_rows.csv` — a 20-row test sample.
- Because the query loads every CSV in the folder, both files are currently included. Remove or move the 20-row file if you want the dashboard to use only the full dataset.
- When adding your own CSV, keep the original column headers and place the file inside `drop_the_raw_files_here`.

To refresh the dashboard:

1. In Excel, select **Data → Refresh All**.
2. Wait until Excel finishes refreshing the Power Query, tables, and PivotTables.
3. The dashboard should update with the latest source data.

For the workbook's one-click refresh workflow, press **Alt+F8**, select **RefreshAndTimestamp**, and click **Run**. This refreshes the workbook and writes the update time to `Dashboard!A2`.

### 4. Review the dashboard

Open the `Dashboard` tab to review the executive summary, discount-tier profit leakage, regional/category underperformers, and shipping analysis.

Use `Pivot_Staging` for supporting PivotTables and `Raw_Exceptions` for the detailed transformed records.

### 5. Export the executive report

1. Save the workbook.
2. Press **Alt+F8**.
3. Select **ExportDashboardToPDF** and click **Run**.
4. Close the generated PDF before exporting the same date again.

The macro exports only the `Dashboard` sheet as a landscape, one-page PDF. The file is saved beside the workbook as:

```text
Executive_Report_YYYY-MM-DD.pdf
```

### 6. Highlight high-risk rows

To flag rows with a profit margin below -20%:

1. Open the `Raw_Exceptions` tab.
2. Press **Alt+F8**.
3. Select **HighlightLowMarginExceptions** and click **Run**.

The macro clears previous highlights, finds the `Profit Margin %` column, and colors matching rows in red.

### Troubleshooting

- **Refresh fails or Excel cannot find the source:** In Excel, open **Data → Queries & Connections**, edit the `drop_the_raw_files_here` query, and update its source to the project folder's `drop_the_raw_files_here` directory.
- **Macros are unavailable:** Use desktop Excel for Windows and enable macros for this workbook in the security warning or Excel Trust Center.
- **The PDF export fails:** Save the workbook locally, close an existing PDF with the same date, and run `ExportDashboardToPDF` again.
- **The data has unexpected duplicates:** Check that only the intended CSV files are in `drop_the_raw_files_here`. The query combines all CSV files in that folder.
