# Budget Tracker & Forecasting Model

An end-to-end Excel project that cleans, analyzes, visualizes, and forecasts personal budget data — built to demonstrate the full range of practical Excel skills used in real analyst roles, from data cleaning through VBA automation.

This is part of a growing data analytics portfolio built by [Umaisa Shujaat](https://github.com/UmaisaVerse), an Electronics Engineer transitioning into data analytics.

---

## 📊 Dataset

- **Source:** [Personal Finance Data](https://www.kaggle.com/datasets/ramyapintchy/personal-finance-data) (Kaggle)
- **Size:** 1,500 transactions spanning 2020–2024
- **Columns:** Date, Transaction Description, Category, Amount, Type (Income/Expense)
- **Categories:** Food & Drink, Utilities, Rent, Investment, Shopping, Entertainment, Health & Fitness, Salary, Travel, Other

---

## 🛠️ Tools Used

- Microsoft Excel 2016
- Google Sheets (for XLOOKUP demonstration only — see limitation note below)
- Power Query (native to Excel)

---

## ✅ Skills Demonstrated

| Skill | What was built |
|---|---|
| **Data Cleaning** | Blank cell checks, duplicate detection, TRIM/CLEAN for hidden characters, data type validation |
| **Formulas & Functions** | VLOOKUP, XLOOKUP (Google Sheets), INDEX-MATCH, IF, SUMIFS, COUNTIFS |
| **Pivot Tables** | Category/date summaries, Year→Month→Category grouping, slicers |
| **Charts** | Bar (spend by category), Line (spending trend over time), Pie (expense breakdown), Combo (budget vs. actual spend, dual-axis) |
| **Conditional Formatting** | Color scales, data bars, rule-based highlighting for over-budget transactions |
| **Data Validation** | Dropdown lists for Category (linked to a range) and Type (static list) to prevent future data-entry errors |
| **Power Query** | Imported raw CSV, applied Trim, data type conversion, and column-matched deduplication |
| **Named Ranges & Tables** | Structured Excel Table (`BudgetData`) with self-documenting formula references |
| **What-If Analysis** | Goal Seek (break-even expense target), Scenario Manager (3 spending scenarios) |
| **Macros/VBA** | Recorded macro to apply "Over Budget" conditional formatting in one click |

---

## 🔍 Key Findings

- **Total Income:** $883,140.55 | **Total Expense:** $1,078,140.82 | **Net Savings:** –$195,000.27 across the dataset period.
- Using **Goal Seek**, expenses would need to drop by roughly **$195,000** (from $1,078,140.82 to $883,140.55) to break even with income.
- **Rent** and **Travel** were consistently among the highest-spend categories relative to budget limits.

---

## 🐛 Data Quality Issues Found & Fixed

Real datasets are messy — these are documented deliberately rather than hidden, since catching and explaining them is part of the analysis itself.

1. **Mislabeled transaction type:** 146 "Salary" transactions were incorrectly tagged as `Expense` instead of `Income`. Identified via COUNTIFS cross-check, corrected using filters + bulk edit.
2. **Hidden trailing space:** The category "Entertainment " (14 characters instead of 13) caused a silent VLOOKUP `#N/A` failure. Found using `LEN()` comparison between the lookup table and source data — a single invisible space, not a spelling error.
3. **Category name mismatch:** "Food & Drinks" (reference table) vs. "Food & Drink" (source data) — corrected during table setup, before it could break any lookups.
4. **Power Query deduplication error:** An initial "Remove Duplicates" step in Power Query only checked the Date column, incorrectly deleting a legitimate transaction that happened to share a date with another. Fixed by selecting all five columns before deduplication, restoring the missing row.
5. **Chart series/axis mismatches:** While building the combo chart, series data and axis labels were repeatedly pointing to the wrong columns (values plotted where labels should be, and vice versa). Resolved by manually verifying each series' range in Select Data rather than trusting the visual output alone.

---

## ⚠️ Tool Limitations & Workarounds

- **XLOOKUP is not supported in Excel 2016** (introduced in Excel 2019/365). To demonstrate the skill, the same formula was tested in Google Sheets on identical data and returned results identical to the VLOOKUP formula used in the live Excel file:
  `=XLOOKUP(C2,'Budget Limits'!$A$2:$A$11,'Budget Limits'!$B$2:$B$11)`
  INDEX-MATCH was used in the actual workbook as the Excel-2016-compatible equivalent.
- **IFS is also unavailable in Excel 2016** — nested IF statements were used where multi-condition logic was needed.
- The color scale applied to the raw Amount column mixes Income and Expense values on one gradient, which isn't a fully meaningful comparison — noted here for transparency rather than presented as a polished insight.

---

## 📁 Project Structure

```
Budget Tracker & Forecasting Model.xlsx
├── Intro              → Project overview
├── Raw Data           → Original unmodified dataset
├── Working Sheet      → Cleaned data + all formulas, flags, conditional formatting
├── Budget Limits      → Category budget reference table, totals, What-If cells
├── Pivot Tables        → Category-based pivot table + bar/pie charts
├── Pivot Table 02      → Date-based pivot table + line/combo charts
└── Power Query output → Cleaned data reimported via Power Query
```

Supporting file: `xlookup_test_googlesheets.png` — screenshot proof of the XLOOKUP test in Google Sheets.

---

## 🚀 What I'd Do Next

- Rebuild this in Excel 2019/365 to natively include XLOOKUP and IFS
- Separate Income and Expense into distinct conditional formatting rules for cleaner visual comparisons
- Extend the forecasting model with a rolling 3-month average trendline

---

*Built as part of a self-directed data analytics learning path (Excel → SQL → Python → Data Visualization → Statistics → Portfolio Projects). See [github.com/UmaisaVerse](https://github.com/UmaisaVerse) for the full portfolio.*
