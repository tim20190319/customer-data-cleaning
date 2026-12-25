from pathlib import Path
import re
import pandas as pd

# Project paths
BASE_DIR = Path(__file__).resolve().parent.parent
INPUT_FILE = BASE_DIR / "data" / "raw" / "customers.csv"
OUTPUT_DIR = BASE_DIR / "output"

OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

CLEANED_FILE = OUTPUT_DIR / "cleaned_customers.csv"
REPORT_FILE = OUTPUT_DIR / "data_quality_report.xlsx"


def clean_data():
    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"Input file not found: {INPUT_FILE}")

    df = pd.read_csv(INPUT_FILE, dtype=str, keep_default_na=False)

    required_columns = [
        "customer_id", "name", "email",
        "phone", "city", "signup_date"
    ]

    missing_columns = [
        col for col in required_columns if col not in df.columns
    ]

    if missing_columns:
        raise ValueError(f"Missing columns: {missing_columns}")

    df = df[required_columns].copy()

    # Remove surrounding spaces
    for col in required_columns:
        df[col] = df[col].astype("string").str.strip()

    # Standardize names and cities
    df["name"] = df["name"].str.title()
    df["city"] = df["city"].str.title()

    # Normalize email addresses
    df["email"] = df["email"].str.lower().str.strip()
    df["email"] = df["email"].replace("", pd.NA)

    # Validate email format
    email_pattern = r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$"
    df["email_valid"] = df["email"].str.match(
        email_pattern, na=False
    )

    # Normalize phone numbers: keep digits only
    df["phone"] = df["phone"].str.replace(
        r"\D", "", regex=True
    )
    df["phone"] = df["phone"].replace("", pd.NA)

    # Standardize dates
    df["signup_date"] = pd.to_datetime(
        df["signup_date"], errors="coerce"
    ).dt.strftime("%Y-%m-%d")

    # Identify missing fields
    check_columns = [
        "name", "email", "phone", "city", "signup_date"
    ]

    df["missing_fields"] = df[check_columns].apply(
        lambda row: ", ".join(
            col for col in check_columns
            if pd.isna(row[col]) or str(row[col]).strip() == ""
        ),
        axis=1
    )

    # Identify duplicate records by normalized email
    df["is_duplicate"] = (
        df["email"].notna()
        & df["email"].duplicated(keep="first")
    )

    # Keep the first occurrence of each email
    cleaned = df.loc[~df["is_duplicate"]].copy()

    # Export cleaned customer data
    cleaned.to_csv(
        CLEANED_FILE,
        index=False,
        encoding="utf-8-sig"
    )

    # Build quality summary
    total_records = len(df)
    duplicate_count = int(df["is_duplicate"].sum())
    invalid_email_count = int((~df["email_valid"]).sum())
    missing_email_count = int(df["email"].isna().sum())
    missing_phone_count = int(df["phone"].isna().sum())

    summary = pd.DataFrame({
        "Metric": [
            "Total input records",
            "Records after deduplication",
            "Duplicate records removed",
            "Invalid or missing emails",
            "Missing emails",
            "Missing phone numbers",
        ],
        "Value": [
            total_records,
            len(cleaned),
            duplicate_count,
            invalid_email_count,
            missing_email_count,
            missing_phone_count,
        ]
    })

    # Export Excel quality report
    with pd.ExcelWriter(REPORT_FILE, engine="openpyxl") as writer:
        summary.to_excel(
            writer, sheet_name="Summary", index=False
        )
        df.to_excel(
            writer, sheet_name="Record Details", index=False
        )

        for sheet in writer.sheets.values():
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions

            for column_cells in sheet.columns:
                max_length = max(
                    len(str(cell.value or ""))
                    for cell in column_cells
                )
                column_letter = column_cells[0].column_letter
                sheet.column_dimensions[column_letter].width = min(
                    max(max_length + 2, 12), 35
                )

    print("=" * 50)
    print("CUSTOMER DATA CLEANING COMPLETED")
    print("=" * 50)
    print(f"Input records: {total_records}")
    print(f"Cleaned records: {len(cleaned)}")
    print(f"Duplicates removed: {duplicate_count}")
    print(f"Invalid or missing emails: {invalid_email_count}")
    print(f"Missing phone numbers: {missing_phone_count}")
    print("-" * 50)
    print(f"Cleaned CSV: {CLEANED_FILE}")
    print(f"Excel report: {REPORT_FILE}")
    print("=" * 50)


if __name__ == "__main__":
    clean_data()
