# Excel Data Quality Audit & Reporting

An automated Excel data quality auditing tool built with Python. It analyzes sales records, identifies common data quality issues, classifies findings by severity, and generates a formatted Excel report with a dashboard.

This project demonstrates how structured data validation and automated reporting can help businesses identify data issues before using their spreadsheets for analysis or operations.

## Features

- **Required Field Validation** — Checks required sales fields for missing values.
- **Email Validation** — Detects invalid email formats.
- **Duplicate Detection** — Identifies duplicate order IDs.
- **Date Validation** — Checks order date values.
- **Numeric Validation** — Detects invalid quantities and unit prices.
- **Data Consistency Checks** — Identifies inconsistent country names and payment status capitalization.
- **Severity Classification** — Categorizes detected issues as High, Medium, or Low.
- **Automated Excel Reporting** — Generates a multi-sheet Excel report with a dashboard and chart.
- **Source Data Preservation** — Audits a copy of the source data without modifying the original workbook.

## Demo Dataset

The project uses 100 synthetic sales records created specifically for demonstration and testing.

No real customer or business data is included.

## Audit Results

| Metric | Result |
|---|---:|
| Total Records | 100 |
| Issue Occurrences | 88 |
| Custom Quality Score | 90.22% |
| High Severity | 17 |
| Medium Severity | 0 |
| Low Severity | 71 |

### Detailed Quality Checks

| Quality Check | Issue Count |
|---|---:|
| Missing Values | 8 |
| Duplicate Order IDs | 4 |
| Invalid Email Formats | 2 |
| Invalid Dates | 0 |
| Invalid Quantities | 2 |
| Invalid Unit Prices | 1 |
| Country Inconsistencies | 37 |
| Unrecognized Country Values | 0 |
| Payment Status Inconsistencies | 34 |
| Unrecognized Payment Statuses | 0 |

**Note:** Issue counts represent issue occurrences, not necessarily unique affected orders. Duplicate Order IDs counts records involved in duplicate IDs.

The 90.22% score is a custom demonstration metric calculated as:

`(1 - 88 / 900) × 100 = 90.22%`

The denominator represents 100 records multiplied by 9 required fields. This is a project-specific scoring formula, not an industry-standard accuracy or completeness measurement.

## Generated Excel Report

Output file:

`output/data_quality_report.xlsx`

The report contains four worksheets:

| Worksheet | Description |
|---|---|
| Dashboard | Summary metrics and a data quality chart |
| Audited Data | Source records with audit results |
| Issue Details | Individual issue findings and severity levels |
| Quality Checks | Issue counts for each validation category |

## Screenshots

### 1. Source Sales Data

![Source Sales Data](screenshots/01-source-sales-data.png)

### 2. Audit Dashboard

![Audit Dashboard](screenshots/02-dashboard.png)

### 3. Audited Data

![Audited Data](screenshots/03-audited-data.png)

### 4. Issue Details

![Issue Details](screenshots/04-issue-details.png)

### 5. Quality Checks

![Quality Checks](screenshots/05-quality-checks.png)

## Technology Stack

- Python 3
- pandas
- openpyxl
- Excel

## Project Structure

```text
case-03-excel-quality-audit/
├── data/
│   └── raw/
│       └── sales_data.xlsx
├── output/
│   └── data_quality_report.xlsx
├── screenshots/
│   ├── 01-source-sales-data.png
│   ├── 02-dashboard.png
│   ├── 03-audited-data.png
│   ├── 04-issue-details.png
│   └── 05-quality-checks.png
├── src/
│   ├── generate_sample_data.py
│   └── main.py
└── README.md
```

## How to Run

Run the following commands from the repository root directory.

Install dependencies:

```bash
pip install -r requirements.txt
```

Generate the synthetic sample dataset:

```bash
python case-03-excel-quality-audit/src/generate_sample_data.py
```

Run the audit:

```bash
python case-03-excel-quality-audit/src/main.py
```

The generated Excel report will be saved in:

```text
case-03-excel-quality-audit/output/data_quality_report.xlsx
```

## Potential Business Applications

This type of automated audit can help businesses:

- Review sales spreadsheets before importing them into business systems.
- Identify missing or inconsistent customer and order information.
- Detect duplicate order identifiers.
- Check data quality before reporting and analysis.
- Produce repeatable data quality reports for operational teams.

## Data Privacy

The included dataset is synthetic and contains no real customer information.

The auditing process reads the source workbook and performs checks on a working copy. The original source workbook remains unchanged.

For real client projects, source files should only be processed with the client's authorization and handled according to agreed data privacy requirements.

---

**Part of the Customer Data Cleaning Portfolio**

See the other projects in the repository:

- [Case 01 — Customer Data Cleaning](../README.md)
- [Case 02 — Multiple CSV Files Merge & Deduplication](../case-02-csv-merge/README.md)