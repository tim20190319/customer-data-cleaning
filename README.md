# Customer Data Cleaning & Quality Report

## Project Overview

This project demonstrates an automated customer data cleaning workflow using Python and Pandas.

It uses synthetic sample data to demonstrate how inconsistent customer records can be standardized, validated, and deduplicated.

## Features

- Standardize customer names and city names
- Normalize email addresses
- Validate email formats
- Clean phone numbers
- Standardize signup dates
- Identify missing information
- Detect duplicate customer records
- Export cleaned customer data to CSV
- Generate an Excel data quality report

## Project Structure

```text
Customer-Data-Cleaning/
├── data/
│   └── raw/
│       └── customers.csv
├── output/
│   ├── cleaned_customers.csv
│   └── data_quality_report.xlsx
├── src/
│   └── main.py
├── requirements.txt
└── README.md
