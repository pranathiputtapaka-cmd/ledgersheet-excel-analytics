# LedgerSheet

**Excel Data Analysis & Reporting**

## Overview

LedgerSheet is an interactive web application built to analyze structured business data using Excel workflows. It takes raw business transaction records through a complete reporting pipeline—from data cleaning and formula building to PivotTables, visual charts, documented insights, and real `.xlsx` workbook export.

## What You Can Do

- **Explore or Upload Data:** Start with built-in business datasets (Northwind Retail Sales and Horizon SaaS Renewals) or upload your own `.csv`, `.xls`, or `.xlsx` spreadsheet.
- **Clean Messy Data:** Detect and fix common data issues including extra spaces, inconsistent casing, mixed date formats, currency/percentage text, missing values, and duplicate IDs, with a full Before/After audit log.
- **Analyze in a Structured Table:** Sort, search, and filter records, inspect Excel formulas in a live formula bar, and apply conditional formatting (revenue data bars, margin alerts, high-discount flags, and top 10% highlights).
- **Use Excel Formulas:** Build live `SUMIFS`, `COUNTIFS`, and `AVERAGEIFS` queries, inspect `IF`/`IFS` classification tiers, and explore text and date functions (`TRIM`, `PROPER`, `LEFT`, `LEN`, `YEAR`, `MONTH`, `TEXT`, `DAYS`).
- **Build PivotTables & PivotCharts:** Cross-tabulate metrics by any row and column, slice by quarter, click cells to drill down into underlying rows, and switch between bar, stacked bar, line, and donut charts.
- **Report Business Insights:** View executive KPIs, trend charts, a sales rep leaderboard, automatically generated insights with recommendations, and printable custom analyst notes.
- **Export Real Excel Workbooks:** Download a 5-sheet `.xlsx` file (`01_Raw_Data`, `02_Cleaned_Data`, `03_Formula_Summary`, `04_Pivot_Analysis`, and `05_Executive_Insights`) containing live Excel formulas.

## Built With

- React 19, TypeScript, and Vite
- Tailwind CSS
- Recharts
- SheetJS (`xlsx`)
- Lucide React

## Running Locally

```bash
npm install
npm run dev
```

Then open `http://localhost:3000` in your browser.

## License

Apache-2.0
