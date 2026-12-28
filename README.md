# Customer Data Cleaning & Quality Reporting

A Python-based data cleaning solution that helps businesses transform inconsistent customer records into clean, standardized, and structured datasets.

**Demo project:** All data in this repository is synthetic sample data. This is not a real client engagement.

## Project Overview

This project demonstrates an automated customer data cleaning workflow built with Python, Pandas, and OpenPyXL.

It identifies duplicate records, standardizes inconsistent fields, validates email formats, detects missing information, and generates an Excel data quality report.

## Key Features

- Standardize customer names and city names
- Normalize email addresses
- Validate email formats
- Clean and standardize phone numbers
- Standardize signup dates
- Identify missing information
- Detect duplicate customer records
- Export cleaned data to CSV
- Generate formatted Excel quality reports

## Sample Results

| Metric | Result |
|---|---:|
| Original records | 10 |
| Cleaned records | 9 |
| Duplicates removed | 1 |
| Invalid or missing emails | 2 |
| Missing phone numbers | 2 |

Results are based on the synthetic sample dataset included in this repository.

## Screenshots

### Before Cleaning

![Before Cleaning](screenshots/01-before-cleaning.png)

### After Cleaning

![After Cleaning](screenshots/02-after-cleaning.png)

### Excel Quality Summary

![Quality Summary](screenshots/03-quality-summary.png)

### Excel Record Details

![Record Details](screenshots/04-record-details.png)

## Deliverables

- `cleaned_customers.csv` — standardized customer records
- `data_quality_report.xlsx` — Excel quality summary and record-level details

## Project Structure

```text
Customer-Data-Cleaning/
├── data/
│   └── raw/
│       └── customers.csv
├── output/
│   ├── cleaned_customers.csv
│   └── data_quality_report.xlsx
├── screenshots/
│   ├── 01-before-cleaning.png
│   ├── 02-after-cleaning.png
│   ├── 03-quality-summary.png
│   └── 04-record-details.png
├── src/
│   ├── main.py
│   └── format_report.py
├── requirements.txt
├── .gitignore
└── README.md
```

## How to Run

### 1. Clone the repository

```bash
git clone https://github.com/tim20190319/customer-data-cleaning.git
cd customer-data-cleaning
```

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

### 3. Run data cleaning

```bash
python src/main.py
```

### 4. Format the Excel report

```bash
python src/format_report.py
```

## Potential Business Applications

This workflow can be adapted for:

- Customer database cleanup
- CRM data deduplication
- Email list cleanup and validation
- Spreadsheet standardization
- Merging multiple CSV or Excel files
- Data quality reporting

Custom workflows can be adapted to a client's data structure and requirements.

## Data Privacy

Real client data should only be processed with proper authorization. Sensitive customer information should be handled securely and must not be published in this repository.

## Technologies

- Python
- Pandas
- OpenPyXL
- CSV
- Microsoft Excel
## Case Study 02: Multiple CSV Files Merge & Deduplication

A Python automation workflow that combines multiple customer CSV files, standardizes records, identifies duplicate customers, and merges missing information.

**Demo project:** All data is synthetic sample data, not real client data.

| Metric | Result |
|---|---:|
| Source CSV files | 2 |
| Original records | 16 |
| Unique customer records | 13 |
| Duplicate records merged | 3 |

**Features:** CSV merging, customer deduplication, field standardization, missing-data recovery, source tracking, and Excel quality reporting.

[View Case Study 02](case-02-csv-merge/README.md)

## Case Study 03: Excel Data Quality Audit & Reporting

An automated Excel auditing tool that analyzes sales records, detects data quality issues, classifies findings by severity, and generates a formatted Excel report with a dashboard.

**Demo project:** 100 synthetic sales records. No real customer data is included.

| Metric | Result |
|---|---:|
| Total records | 100 |
| Issue occurrences | 88 |
| Custom quality score | 90.22% |
| High severity | 17 |
| Medium severity | 0 |
| Low severity | 71 |

**Features:** Required field validation, email validation, duplicate order ID detection, date validation, quantity and price checks, country and payment status consistency checks, severity classification, and automated Excel dashboard reporting.

[View Case Study 03](case-03-excel-quality-audit/README.md)

---

## Portfolio Summary

| Project | Main Capabilities |
|---|---|
| Case 01 | Customer data cleaning and standardization |
| Case 02 | Multiple CSV merging and customer deduplication |
| Case 03 | Excel data quality auditing and reporting |

All three projects use synthetic demonstration data.