from pathlib import Path
import re

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent.parent
RAW_DIR = BASE_DIR / "data" / "raw"
OUTPUT_DIR = BASE_DIR / "output"

OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

REQUIRED_COLUMNS = [
    "customer_id",
    "name",
    "email",
    "phone",
    "city",
    "signup_date",
]


def clean_text(value):
    if pd.isna(value):
        return ""
    return str(value).strip()


def normalize_email(value):
    return clean_text(value).lower()


def is_valid_email(value):
    email = normalize_email(value)
    return bool(re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email))


def normalize_phone(value):
    return re.sub(r"\D", "", clean_text(value))


def normalize_name(value):
    return clean_text(value).title()


def normalize_city(value):
    return clean_text(value).title()


def same_customer(first, second):
    first_email = first["email"]
    second_email = second["email"]

    # Match by email only when both email addresses are valid.
    if (
        is_valid_email(first_email)
        and is_valid_email(second_email)
        and first_email == second_email
    ):
        return True

    # Fallback: match by the same normalized name and phone.
    first_phone = normalize_phone(first["phone"])
    second_phone = normalize_phone(second["phone"])

    return (
        bool(first["name"])
        and first["name"].casefold() == second["name"].casefold()
        and bool(first_phone)
        and first_phone == second_phone
    )


def merge_record(existing, incoming):
    # Keep the first customer ID, but fill missing or invalid fields.
    for column in REQUIRED_COLUMNS:
        old_value = clean_text(existing.get(column, ""))
        new_value = clean_text(incoming.get(column, ""))

        if not new_value:
            continue

        if not old_value:
            existing[column] = new_value
        elif column == "email" and not is_valid_email(old_value):
            if is_valid_email(new_value):
                existing[column] = new_value
        elif column == "phone" and not normalize_phone(old_value):
            existing[column] = new_value

    existing["source_files"].append(incoming["source_file"])
    existing["records_merged"] += 1


def main():
    csv_files = sorted(RAW_DIR.glob("*.csv"))

    if not csv_files:
        raise FileNotFoundError(f"No CSV files found in: {RAW_DIR}")

    all_records = []

    for file_path in csv_files:
        df = pd.read_csv(file_path, dtype=str, encoding="utf-8-sig")
        df.columns = [column.strip() for column in df.columns]

        missing_columns = [
            column for column in REQUIRED_COLUMNS
            if column not in df.columns
        ]

        if missing_columns:
            raise ValueError(
                f"{file_path.name} is missing columns: {missing_columns}"
            )

        for _, row in df.iterrows():
            record = {
                column: clean_text(row[column])
                for column in REQUIRED_COLUMNS
            }

            record["name"] = normalize_name(record["name"])
            record["email"] = normalize_email(record["email"])
            record["phone"] = normalize_phone(record["phone"])
            record["city"] = normalize_city(record["city"])
            record["signup_date"] = clean_text(record["signup_date"])
            record["source_file"] = file_path.name

            all_records.append(record)

    original_count = len(all_records)
    merged_records = []

    for record in all_records:
        matched_record = None

        for existing in merged_records:
            if same_customer(existing, record):
                matched_record = existing
                break

        if matched_record is not None:
            merge_record(matched_record, record)
        else:
            new_record = record.copy()
            new_record["source_files"] = [record["source_file"]]
            new_record["records_merged"] = 1
            merged_records.append(new_record)

    cleaned_rows = []

    for record in merged_records:
        email_valid = is_valid_email(record["email"])

        missing_fields = []
        if not record["email"]:
            missing_fields.append("email")
        elif not email_valid:
            missing_fields.append("invalid_email")

        if not record["phone"]:
            missing_fields.append("phone")

        if not record["name"]:
            missing_fields.append("name")

        cleaned_rows.append({
            "customer_id": record["customer_id"],
            "name": record["name"],
            "email": record["email"],
            "phone": record["phone"],
            "city": record["city"],
            "signup_date": record["signup_date"],
            "email_valid": email_valid,
            "missing_fields": ", ".join(missing_fields),
            "records_merged": record["records_merged"],
            "source_files": ", ".join(sorted(set(record["source_files"]))),
        })

    cleaned_df = pd.DataFrame(cleaned_rows)

    duplicate_rows = [
        {
            "customer_id": record["customer_id"],
            "name": record["name"],
            "email": record["email"],
            "phone": record["phone"],
            "records_merged": record["records_merged"],
            "source_files": ", ".join(sorted(set(record["source_files"]))),
        }
        for record in merged_records
        if record["records_merged"] > 1
    ]

    duplicate_df = pd.DataFrame(
        duplicate_rows,
        columns=[
            "customer_id",
            "name",
            "email",
            "phone",
            "records_merged",
            "source_files",
        ],
    )

    cleaned_count = len(cleaned_df)
    duplicate_count = original_count - cleaned_count
    invalid_or_missing_emails = int((~cleaned_df["email_valid"]).sum())
    missing_phones = int(
        cleaned_df["phone"].fillna("").eq("").sum()
    )

    cleaned_csv = OUTPUT_DIR / "merged_customers_cleaned.csv"
    report_xlsx = OUTPUT_DIR / "merge_quality_report.xlsx"

    cleaned_df.to_csv(cleaned_csv, index=False, encoding="utf-8-sig")

    summary_rows = [
        ["Metric", "Result"],
        ["Source CSV files", len(csv_files)],
        ["Original records", original_count],
        ["Unique customer records", cleaned_count],
        ["Duplicate records merged", duplicate_count],
        ["Duplicate customer groups", len(duplicate_df)],
        ["Invalid or missing emails", invalid_or_missing_emails],
        ["Missing phone numbers", missing_phones],
    ]

    summary_df = pd.DataFrame(summary_rows[1:], columns=summary_rows[0])

    with pd.ExcelWriter(report_xlsx, engine="openpyxl") as writer:
        summary_df.to_excel(
            writer, sheet_name="Summary", index=False
        )
        cleaned_df.to_excel(
            writer, sheet_name="Cleaned Records", index=False
        )
        duplicate_df.to_excel(
            writer, sheet_name="Duplicate Audit", index=False
        )

    # Apply consistent formatting to all report worksheets.
    workbook = load_workbook(report_xlsx)

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="17365D",
    )
    header_font = Font(
        name="Aptos",
        bold=True,
        color="FFFFFF",
        size=10,
    )
    body_font = Font(name="Aptos", size=10)
    warning_fill = PatternFill(
        fill_type="solid",
        fgColor="FFF2CC",
    )

    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
            )

        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                cell.font = body_font
                cell.alignment = Alignment(
                    vertical="center",
                    wrap_text=True,
                )

        for column_cells in worksheet.columns:
            max_length = max(
                len(str(cell.value or ""))
                for cell in column_cells
            )
            column_letter = get_column_letter(
                column_cells[0].column
            )
            worksheet.column_dimensions[column_letter].width = min(
                max(max_length + 3, 14),
                42,
            )

        worksheet.row_dimensions[1].height = 24

    # Highlight records that still have email or phone issues.
    details_ws = workbook["Cleaned Records"]
    headers = {
        cell.value: cell.column
        for cell in details_ws[1]
    }

    for row_index in range(2, details_ws.max_row + 1):
        email_valid = details_ws.cell(
            row_index, headers["email_valid"]
        ).value
        missing_fields = details_ws.cell(
            row_index, headers["missing_fields"]
        ).value

        if not email_valid or missing_fields:
            for cell in details_ws[row_index]:
                cell.fill = warning_fill

    workbook.save(report_xlsx)

    print("=" * 48)
    print("CSV MERGE AND DEDUPLICATION COMPLETED")
    print("=" * 48)
    print(f"Source files: {len(csv_files)}")
    print(f"Original records: {original_count}")
    print(f"Unique customer records: {cleaned_count}")
    print(f"Duplicate records merged: {duplicate_count}")
    print(f"Duplicate customer groups: {len(duplicate_df)}")
    print(f"Invalid or missing emails: {invalid_or_missing_emails}")
    print(f"Missing phone numbers: {missing_phones}")
    print("-" * 48)
    print(f"Cleaned CSV: {cleaned_csv}")
    print(f"Excel report: {report_xlsx}")


if __name__ == "__main__":
    main()
