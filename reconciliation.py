import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ============================================================
# FINANCIAL DATA RECONCILIATION TOOL
# Author: Ganesh Kumar
# Description: Reconciles financial transaction data, identifies
# discrepancies, and generates automated variance reports
# ============================================================

print("Loading dataset...")
df = pd.read_csv("PS_20174392719_1491204439457_log.csv", nrows=10000)

# ============================================================
# STEP 1 — DATA CLEANING & PREPARATION
# ============================================================
df = df.rename(columns={
    'type': 'Transaction_Type',
    'amount': 'Amount',
    'oldbalanceOrg': 'Opening_Balance',
    'newbalanceOrig': 'Closing_Balance',
    'oldbalanceDest': 'Dest_Opening_Balance',
    'newbalanceDest': 'Dest_Closing_Balance',
    'isFraud': 'Is_Fraud'
})

# ============================================================
# STEP 2 — RECONCILIATION LOGIC
# Calculate expected closing balance
# Flag discrepancies where balance doesn't match
# ============================================================
print("Running reconciliation checks...")

df['Expected_Closing_Balance'] = df['Opening_Balance'] - df['Amount']
df['Variance'] = df['Closing_Balance'] - df['Expected_Closing_Balance']
df['Variance'] = df['Variance'].round(2)

# Flag discrepancies
df['Discrepancy_Flag'] = df['Variance'].apply(
    lambda x: 'DISCREPANCY' if abs(x) > 0.01 else 'MATCHED'
)

# ============================================================
# STEP 3 — SEPARATE MATCHED VS DISCREPANCY RECORDS
# ============================================================
discrepancies = df[df['Discrepancy_Flag'] == 'DISCREPANCY'].copy()
matched = df[df['Discrepancy_Flag'] == 'MATCHED'].copy()

print(f"Total Records: {len(df):,}")
print(f"Matched Records: {len(matched):,}")
print(f"Discrepancy Records: {len(discrepancies):,}")

# ============================================================
# STEP 4 — VARIANCE ANALYSIS BY TRANSACTION TYPE
# ============================================================
variance_summary = df.groupby('Transaction_Type').agg(
    Total_Records=('Amount', 'count'),
    Total_Amount=('Amount', 'sum'),
    Matched_Records=('Discrepancy_Flag', lambda x: (x == 'MATCHED').sum()),
    Discrepancy_Records=('Discrepancy_Flag', lambda x: (x == 'DISCREPANCY').sum()),
    Total_Variance=('Variance', 'sum'),
    Avg_Variance=('Variance', 'mean')
).reset_index()

variance_summary['Total_Amount'] = variance_summary['Total_Amount'].round(2)
variance_summary['Total_Variance'] = variance_summary['Total_Variance'].round(2)
variance_summary['Avg_Variance'] = variance_summary['Avg_Variance'].round(2)
variance_summary['Discrepancy_Rate_%'] = (
    variance_summary['Discrepancy_Records'] / variance_summary['Total_Records'] * 100
).round(2)

# ============================================================
# STEP 5 — OVERALL SUMMARY
# ============================================================
overall_summary = pd.DataFrame({
    'Metric': [
        'Total Records Processed',
        'Total Matched Records',
        'Total Discrepancy Records',
        'Discrepancy Rate %',
        'Total Transaction Amount',
        'Total Variance Amount',
        'Fraud Records Identified'
    ],
    'Value': [
        f"{len(df):,}",
        f"{len(matched):,}",
        f"{len(discrepancies):,}",
        f"{round(len(discrepancies)/len(df)*100, 2)}%",
        f"${df['Amount'].sum():,.2f}",
        f"${df['Variance'].sum():,.2f}",
        f"{df['Is_Fraud'].sum():,}"
    ]
})

# ============================================================
# STEP 6 — EXPORT TO EXCEL
# ============================================================
print("Generating Excel report...")
output_file = "reconciliation_report.xlsx"

with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    overall_summary.to_excel(writer, sheet_name='Summary', index=False)
    variance_summary.to_excel(writer, sheet_name='Variance Analysis', index=False)
    discrepancies.to_excel(writer, sheet_name='Discrepancies', index=False)
    matched.head(1000).to_excel(writer, sheet_name='Matched Records', index=False)

# ============================================================
# STEP 7 — FORMAT EXCEL
# ============================================================
wb = load_workbook(output_file)

header_fill = PatternFill(start_color="1A5276", end_color="1A5276", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=11)
red_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
green_fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
yellow_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

def format_sheet(ws):
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(horizontal='left')
    for col in ws.columns:
        max_len = max(len(str(cell.value)) if cell.value else 0 for cell in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 30)

for sheet_name in wb.sheetnames:
    format_sheet(wb[sheet_name])

# Highlight discrepancies in red
ws_disc = wb['Discrepancies']
for row in ws_disc.iter_rows(min_row=2):
    for cell in row:
        cell.fill = red_fill

# Highlight matched in green
ws_match = wb['Matched Records']
for row in ws_match.iter_rows(min_row=2):
    for cell in row:
        cell.fill = green_fill

# Highlight summary
ws_summary = wb['Summary']
for row in ws_summary.iter_rows(min_row=2):
    for cell in row:
        cell.fill = yellow_fill
        cell.font = Font(bold=True, size=10)

wb.save(output_file)

print("============================================================")
print("RECONCILIATION REPORT GENERATED SUCCESSFULLY")
print(f"Output file: {output_file}")
print("Sheets created:")
print("  1. Summary — Overall reconciliation metrics")
print("  2. Variance Analysis — Breakdown by transaction type")
print("  3. Discrepancies — All flagged records highlighted in red")
print("  4. Matched Records — Verified records highlighted in green")
print("============================================================")

