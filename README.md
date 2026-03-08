# Financial Data Reconciliation Tool

## Overview
A Python-based financial data reconciliation tool that processes 10,000+ transaction records, identifies discrepancies, performs variance analysis, and generates automated Excel reports.

## Business Problem
In financial operations, transaction records must be reconciled to ensure opening and closing balances match transaction amounts. Any mismatch indicates a discrepancy that must be investigated and resolved.

## What This Tool Does
- Compares opening and closing balances against transaction amounts
- Flags discrepancies where balances do not match
- Performs variance analysis by transaction type
- Generates automated Excel report with color-coded results

## Results
- Total Records Processed: 10,000
- Matched Records: 4,049
- Discrepancy Records: 5,951
- Auto-generated Excel report with 4 sheets

## Excel Output
| Sheet | Description |
|---|---|
| Summary | Overall reconciliation metrics |
| Variance Analysis | Breakdown by transaction type |
| Discrepancies | All flagged records highlighted in red |
| Matched Records | Verified records highlighted in green |

## Technologies Used
- Python
- pandas
- openpyxl
- Microsoft Excel

## Dataset
PaySim Financial Dataset — Kaggle  
Link: https://www.kaggle.com/datasets/ealaxi/paysim1

## Author
Ganesh Kumar  
GitHub: https://github.com/Ganeshkumar553
