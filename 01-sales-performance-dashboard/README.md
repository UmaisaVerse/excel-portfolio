# Sales Performance Dashboard (Excel)

An end-to-end Excel project that takes raw, messy sales data and turns it into a clean, interactive dashboard — covering data cleaning, formulas, pivot tables, Power Query, and automation.

## 📊 Overview

This project uses the [Sample Superstore dataset](https://www.kaggle.com/datasets/vivek468/superstore-dataset-final) (Kaggle) — ~10,000 rows of retail order data including Sales, Profit, Region, Category, and Discount — to simulate a real business reporting task: **clean the raw export, analyze performance, and build a dashboard stakeholders can filter themselves.**

## 🛠 Tools Used

- Microsoft Excel 2016
- Power Query
- Pivot Tables & PivotCharts
- Excel formulas (IF, SUMIFS, COUNTIFS)
- Basic VBA (recorded macro)

## ✅ Skills Demonstrated

| Skill | What I Did |
|---|---|
| **Data Cleaning** | Removed duplicates, checked for blanks, used TRIM/CLEAN to strip whitespace and hidden characters, fixed number formatting (Currency) |
| **Formulas & Functions** | Built IF and nested IF logic (Profit Flag, Discount Tier, Region Priority), SUMIFS and COUNTIFS for conditional aggregation |
| **Pivot Tables** | Multi-level pivots (Region → Category → Year → Quarter), grouped dates, added filters and slicers for interactive filtering |
| **Charts & Visualization** | Built a PivotChart (clustered bar) comparing Sales by Region and Category |
| **Conditional Formatting** | Applied a red-yellow-green color scale to the Profit column to visually flag losses vs. high performers |
| **Data Validation** | Created a dropdown list for Region to prevent invalid manual entry |
| **Named Ranges & Tables** | Converted raw data into a structured Table (`SalesData`) and used structured references (`=SUM(SalesData[Sales])`); created a named range for dropdown source lists |
| **What-If Analysis** | Used Goal Seek to calculate orders needed to hit a sales target; built a 3-scenario comparison (Low/Current/High Discount) with Scenario Manager to show impact on profit |
| **Macros/VBA** | Recorded a macro (with relative references) to auto-format cells with one keyboard shortcut |
| **Power Query** | Imported the raw CSV via Power Query, removed unneeded columns, deduplicated correctly (learned the hard way — see note below), fixed a date locale bug, and used Group By to reshape data into a Region-level summary table |

## 🔍 Key Insight

Comparing discount scenarios showed a clear trade-off: dropping the discount rate from 30% to 5% increased estimated profit from ~$241K to ~$327K — a reminder that discount strategy directly trades off against margin, not just sales volume.

## 🐛 A Mistake Worth Mentioning

While deduplicating in Power Query, I initially removed duplicates based on Order ID alone — which silently deleted legitimate rows (a single order can contain multiple different products under the same Order ID). This cut regional sales totals nearly in half. I caught it by cross-checking Power Query's output against my Pivot Table numbers, which didn't match, and fixed it by deduplicating on the full row instead. Lesson: always reconcile your numbers against a second source before trusting them.

## 📁 Files

- `Superstore_Dashboard.xlsx` — the full working file (raw data, cleaning steps, formulas, pivot tables, charts, Power Query)

## 🚧 What's Next

This is part of a broader data analytics learning path — SQL, Python, and Tableau/Power BI versions of similar analysis are planned next.

---
*Built by Umaisa Shujaat as part of a self-directed data analytics learning path.*
