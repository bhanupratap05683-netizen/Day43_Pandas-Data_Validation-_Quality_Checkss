# Day 43 — Data Validation & Quality Checks

**Phase 3 | 84-Day Python & Advanced Excel Roadmap**
**Date:** May 17, 2026

---

## Objective

Build a reusable data validation and quality-check pipeline for financial transaction data. Detect nulls, outliers, formatting violations, duplicates, and business-rule breaches — then export a color-coded quality report to Excel.

---

## Files

| File | Purpose |
|---|---|
| `day43_input.xlsx` | Practice dataset — 20 raw transactions with intentional data issues |
| `day43_data_validation.py` | Main validation script |
| `day43_quality_report_<timestamp>.xlsx` | Output — 3-sheet quality report |

---

## Concepts Covered

- **Data Profiling** — shape, dtypes, null counts, describe()
- **Null Detection** — `isnull()`, null % per column
- **Business Rule Validation** — currency, amount range, sector format
- **Outlier Detection** — Z-score method (`|z| > 3`)
- **Duplicate Detection** — `duplicated()` on key column subsets
- **String Quality Checks** — whitespace, case formatting
- **Flag Aggregation** — `groupby` + `apply` to merge all issues per row
- **Conditional Excel Output** — color-coded PASS/GREEN and FAIL/RED rows

---

## Output Sheets

1. **Quality_Report** — all rows with issues flagged inline; red = fail, green = pass
2. **Issue_Summary** — count and % of each issue type
3. **Data_Profile** — null counts and data types per column

---

## Portfolio Connection

This script is the **data quality gate** for the Financial Dashboard (Day 78) and Expense Tracker (Day 80). Any raw data ingested into those projects should pass through a validation pipeline like this before analysis or visualization.

---

## Key Functions Reference

```python
df.isnull().sum()                    # null count per column
df.duplicated(subset=[...])          # find duplicate rows
df["col"].str.istitle()              # check title-case formatting
(df["col"] - mean) / std             # z-score for outlier detection
pd.merge(df, flags, how="left")      # attach flags back to original data
```

---

*Next: Day 44 — Multi-Source Data Combining (Excel + CSV + API)*
