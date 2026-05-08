# ClaimExeLog — Requirements & Setup

## Overview
Automates scraping of Airwave claim account transactions and tax summary data,
then writes results into a formatted Excel output based on the Claims_ExecutionLog.xlsx template.

## Prerequisites

### Python
Python 3.10 or later — https://www.python.org/downloads/

### Browser
Microsoft Edge (Chromium) — must be installed. The script uses Selenium Manager
(bundled with Selenium 4.6+) to locate the matching EdgeDriver automatically.

### Python Packages
Install all dependencies with:
```
pip install -r requirements.txt
```

Contents of requirements.txt:
```
selenium>=4.6.0
openpyxl>=3.1.0
pandas>=2.0.0
xlrd>=2.0.0
```

## Configuration
Edit the constants at the top of `ClaimExeLog.py`:

| Constant      | Description                          | Default                          |
|---------------|--------------------------------------|----------------------------------|
| AIRWAVE_URL   | Base URL of the Airwave application  | preprod URL                      |
| USERNAME      | Airwave login username               | testall                          |
| PASSWORD      | Airwave login password               | *(set before running)*           |
| INPUT_XLSX    | Input/template Excel workbook        | Claims_ExecutionLog.xlsx         |
| INPUT_SHEET   | Sheet name containing claim list     | Test exe Log - Claims            |
| OUTPUT_XLSX   | Output file (auto-timestamped)       | Claims_Output_YYYYMMDD_HHMMSS.xlsx |
| WAIT_TIMEOUT  | Selenium element wait timeout (sec)  | 20                               |

## Input File Format
The input Excel sheet (`Claims_ExecutionLog.xlsx`, sheet `Test exe Log - Claims`) must follow this layout:

| Col A         | Col B           | Col C–I     |
|---------------|-----------------|-------------|
| Row 1: Claim number (header) | Claims file (header) | |
| Row 2: *(merged header)* | Claim Type/Code | Description / Amount / GST / ITC / IAM / DAM / Transaction Date |
| Row 3+: `YYYY XXXXXXXX` | Type/Code | *(existing data — will be cleared on output)* |

- Column A contains the claim identifier in the format `YEAR CLAIMNUMBER` (e.g. `2026 26012644`)
- Only the first row of each claim group has a value in Column A
- The script reads all unique claim entries from Column A to build the claim list

## Running the Script
```
cd ClaimExecutionLog
python ClaimExeLog.py
```

The script will:
1. Read all claim numbers from `Claims_ExecutionLog.xlsx`
2. Open Microsoft Edge and log into Airwave
3. For each claim:
   - Search via Advanced Search using Claim Year + Claim Number
   - Read the **Class** value from the search results table (before opening the file)
   - Open the claim file
   - Navigate to Account > List — scrape all booking transactions
   - Navigate to Account > Claim Tax Summary — scrape tax lines
   - Match tax lines to transactions by Date + Amount (one-to-one, in order)
4. Write output to a timestamped `Claims_Output_YYYYMMDD_HHMMSS.xlsx`

## Output File Format
Uses `Claims_ExecutionLog.xlsx` as a template (headers, formatting, column widths preserved).
Data rows start from row 3:

| Col | Field            | Notes                              |
|-----|------------------|------------------------------------|
| A   | Claim number     | Populated on first row of claim only |
| B   | Claim Type/Code  | Class value read from the Advanced Search results table (e.g. KK, HH) — first row only |
| C   | Description      | Transaction type from Airwave      |
| D   | Amount           | Booking amount                     |
| E   | GST              | From Claim Tax Summary             |
| F   | ITC              | From Claim Tax Summary             |
| G   | IAM              | From Claim Tax Summary             |
| H   | DAM              | From Claim Tax Summary             |
| I   | Transaction Date | Date from booking (DD/MM/YYYY)     |

## Tax Merge Logic
Tax summary rows are matched to account transactions by **Date + Amount**.
When multiple transactions share the same Date and Amount, they are matched
one-to-one in sequence — the first tax line matches the first unmatched transaction,
the second tax line matches the next unmatched transaction, and so on.

## Files
```
ClaimExecutionLog/
├── ClaimExeLog.py              # Main automation script
├── Claims_ExecutionLog.xlsx    # Input claim list + output template
├── requirements.txt            # Python package dependencies
└── REQUIREMENTS.md             # This file
```
