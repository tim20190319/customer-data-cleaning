# Multiple CSV Files Merge & Deduplication

## Project Overview

This project combines multiple customer CSV files into one clean dataset, identifies duplicate records, standardizes inconsistent data, and generates an Excel quality report.

**Note:** This project uses synthetic sample data for demonstration purposes.

## Key Features

- Automatically reads multiple CSV files.
- Standardizes names, emails, phone numbers, and cities.
- Detects duplicates using email or name and phone combinations.
- Merges duplicate records and fills missing information when possible.
- Tracks source files.
- Exports a cleaned CSV and an Excel quality report.

## Processing Results

| Metric | Result |
|---|---:|
| Source CSV Files | 2 |
| Original Records | 16 |
| Unique Customer Records | 13 |
| Duplicate Records Merged | 3 |
| Duplicate Customer Groups | 3 |
| Invalid or Missing Emails | 2 |
| Missing Phone Numbers | 2 |

## Deliverables

- `output/merged_customers_cleaned.csv` - Consolidated customer dataset.
- `output/merge_quality_report.xlsx` - Excel report with three worksheets:
  - Summary
  - Cleaned Records
  - Duplicate Audit

## Project Structure

```text
case-02-csv-merge/
|-- data/raw/
|   |-- customers_january.csv
|   |-- customers_february.csv
|-- output/
|   |-- merged_customers_cleaned.csv
|   |-- merge_quality_report.xlsx
|-- src/main.py
|-- screenshots/
|-- README.md
```

## How to Run

Install dependencies:

```bash
pip install pandas openpyxl
```

Run from the project root:

```powershell
python .\case-02-csv-merge\src\main.py
```

## Deduplication Logic

Duplicate customers are identified using:

1. Matching valid email addresses.
2. Matching customer names and phone numbers.

Available information is combined when duplicate records are found, and source information is retained for auditing.

## Business Applications

- E-commerce customer database consolidation.
- Marketing lead list cleanup.
- CRM data preparation.
- Customer database migration.
- Combining monthly customer exports.

## Privacy

This demonstration uses synthetic sample data. Real customer data should only be processed with appropriate authorization and handled securely.
