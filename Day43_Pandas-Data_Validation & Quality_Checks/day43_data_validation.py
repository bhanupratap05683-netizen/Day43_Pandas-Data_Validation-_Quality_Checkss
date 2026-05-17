"""
Day 43 — Data Validation & Quality Checks
Roadmap Phase 3 | Topic: Verify data integrity, flag issues, data profiling
"""

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import datetime

# ─────────────────────────────────────────────────────────────
# SECTION 1: LOAD DATA
# ─────────────────────────────────────────────────────────────
df = pd.read_excel("day43_input.xlsx", sheet_name="Raw_Transactions")
print("=" * 60)
print("DATA PROFILE — RAW TRANSACTIONS")
print("=" * 60)
print(f"Shape         : {df.shape[0]} rows × {df.shape[1]} columns")
print(f"Columns       : {list(df.columns)}")
print()

# ─────────────────────────────────────────────────────────────
# SECTION 2: DATA PROFILING
# New concept: Profiling = summarise your data BEFORE cleaning.
# Tells you: what's missing, what type each column is,
# and basic stats — so you know WHERE the problems are.
# ─────────────────────────────────────────────────────────────
print("── NULL COUNTS ──────────────────────────────────────────")
null_counts = df.isnull().sum()          # count nulls per column
null_pct    = (null_counts / len(df) * 100).round(1)   # as percentage
profile = pd.DataFrame({"Null Count": null_counts, "Null %": null_pct})
print(profile[profile["Null Count"] > 0])
print()

print("── DTYPE PROFILE ────────────────────────────────────────")
print(df.dtypes)                          # data type of each column
print()

print("── NUMERIC SUMMARY ──────────────────────────────────────")
print(df[["Amount","Units"]].describe())  # min, max, mean, std
print()

# ─────────────────────────────────────────────────────────────
# SECTION 3: VALIDATION CHECKS
# New concept: Each check produces a boolean Series (True/False
# per row). We collect flagged rows with their reason.
# ─────────────────────────────────────────────────────────────
issues = []    # list of dicts; each dict = one flagged row

def flag(rows_bool_series, reason):
    """Helper: collect all rows where condition is True."""
    flagged = df[rows_bool_series].copy()
    flagged["Issue"] = reason
    issues.append(flagged[["Txn_ID","Company","Issue"]])

# Check 1: Missing critical values (null)
# isnull() returns True where value is NaN/None
flag(df["Amount"].isnull(), "Missing Amount")
flag(df["Units"].isnull(),  "Missing Units")
flag(df["Company"].isnull() | (df["Company"].astype(str).str.strip() == ""),
     "Missing or blank Company name")

# Check 2: Negative amounts — business rule violation
# In a buy-transaction sheet, negative amounts are suspicious
flag(df["Amount"].fillna(0) < 0, "Negative Amount (suspect)")

# Check 3: Outlier detection — amounts > 3 standard deviations from mean
# New concept: Z-score method
# z = (value - mean) / std_dev
# |z| > 3 means the value is extremely far from average
amt_mean = df["Amount"].mean()
amt_std  = df["Amount"].std()
z_scores = ((df["Amount"] - amt_mean) / amt_std).abs()
flag(z_scores > 3, "Outlier: Amount > 3 std deviations")

# Check 4: Currency constraint — must be INR only
VALID_CURRENCIES = ["INR"]
flag(~df["Currency"].isin(VALID_CURRENCIES), "Invalid Currency (not INR)")

# Check 5: Sector formatting — must be Title Case
# New concept: str.istitle() → True if "Banking", False if "banking"
flag(~df["Sector"].astype(str).str.istitle(), "Sector not Title Case")

# Check 6: Whitespace in Company name (extra spaces)
# New concept: str.strip() removes leading/trailing spaces;
# if strip() changes the value, it had whitespace
flag(df["Company"].astype(str) != df["Company"].astype(str).str.strip(),
     "Whitespace in Company name")

# Check 7: Duplicate transactions — same Txn_ID or same Company+Date+Amount
flag(df.duplicated(subset=["Date","Company","Amount","Units"], keep=False),
     "Possible Duplicate Transaction")

# ─────────────────────────────────────────────────────────────
# SECTION 4: COMBINE ALL FLAGS
# ─────────────────────────────────────────────────────────────
issue_df = pd.concat(issues, ignore_index=True)
print("=" * 60)
print(f"TOTAL ISSUES FLAGGED: {len(issue_df)}")
print("=" * 60)
print(issue_df.to_string(index=False))
print()

# Summary: issues per Txn_ID
issue_summary = issue_df.groupby("Txn_ID")["Issue"].apply(
    lambda x: " | ".join(x)
).reset_index()
issue_summary.columns = ["Txn_ID", "All Issues"]

# ─────────────────────────────────────────────────────────────
# SECTION 5: MERGE FLAGS BACK TO ORIGINAL & EXPORT
# New concept: pd.merge with how="left" keeps ALL original rows
# and attaches issue text only where a flag was raised.
# ─────────────────────────────────────────────────────────────
df_out = pd.merge(df, issue_summary, on="Txn_ID", how="left")
df_out["Quality_Status"] = df_out["All Issues"].apply(
    lambda x: "FAIL" if pd.notna(x) else "PASS"
)

# ─────────────────────────────────────────────────────────────
# SECTION 6: WRITE REPORT TO EXCEL WITH COLOR CODING
# ─────────────────────────────────────────────────────────────
wb = openpyxl.Workbook()

# ── Sheet 1: Quality Report ──
ws1 = wb.active
ws1.title = "Quality_Report"

# Headers
cols_to_write = list(df.columns) + ["All Issues", "Quality_Status"]
for c_idx, header in enumerate(cols_to_write, 1):
    cell = ws1.cell(row=1, column=c_idx, value=header)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", start_color="1F3864")
    cell.alignment = Alignment(horizontal="center")

# Data rows with conditional color
RED   = PatternFill("solid", start_color="FFD7D7")
GREEN = PatternFill("solid", start_color="D7FFD7")

for r_idx, row in df_out.iterrows():
    status = row["Quality_Status"]
    for c_idx, col in enumerate(cols_to_write, 1):
        cell = ws1.cell(row=r_idx+2, column=c_idx, value=row[col])
        cell.fill = RED if status == "FAIL" else GREEN
        cell.alignment = Alignment(horizontal="left")

for col_letter in "ABCDEFGHI":
    ws1.column_dimensions[col_letter].width = 22
ws1.column_dimensions["J"].width = 45
ws1.column_dimensions["K"].width = 15

# ── Sheet 2: Issue Summary ──
ws2 = wb.create_sheet("Issue_Summary")
ws2.append(["Issue Type", "Count", "% of Records"])
ws2["A1"].font = Font(bold=True)
ws2["B1"].font = Font(bold=True)
ws2["C1"].font = Font(bold=True)

issue_counts = issue_df["Issue"].value_counts()
total = len(df)
for issue, count in issue_counts.items():
    ws2.append([issue, count, round(count/total*100, 1)])

for col in ["A","B","C"]:
    ws2.column_dimensions[col].width = 38

# ── Sheet 3: Profiling Stats ──
ws3 = wb.create_sheet("Data_Profile")
ws3["A1"] = "Data Quality Profile"
ws3["A1"].font = Font(bold=True, size=14)
ws3.append([])
ws3.append(["Column", "Null Count", "Null %", "Data Type"])
ws3["A3"].font = ws3["B3"].font = ws3["C3"].font = ws3["D3"].font = Font(bold=True)

for col in df.columns:
    nc = int(df[col].isnull().sum())
    pct = round(nc / len(df) * 100, 1)
    ws3.append([col, nc, pct, str(df[col].dtype)])

for col_letter in ["A","B","C","D"]:
    ws3.column_dimensions[col_letter].width = 22

ts = datetime.now().strftime("%Y-%m-%d")
output_path = f"day43_quality_report_{ts}.xlsx"
wb.save(output_path)
print(f"\nReport saved → {output_path}")
print(f"Sheets: Quality_Report | Issue_Summary | Data_Profile")
