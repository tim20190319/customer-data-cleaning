
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter


# ============================================================
# Configuration
# ============================================================

BASE_DIR = Path(__file__).resolve().parents[1]

INPUT_FILE = BASE_DIR / "data" / "raw" / "sales_data.xlsx"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_FILE = OUTPUT_DIR / "data_quality_report.xlsx"

REQUIRED_FIELDS = [
    "order_id",
    "customer_name",
    "email",
    "order_date",
    "product",
    "quantity",
    "unit_price",
    "country",
    "payment_status",
]

VALID_STATUSES = {"paid", "pending", "refunded"}

COUNTRY_ALIASES = {
    "usa": "United States",
    "united states": "United States",
    "canada": "Canada",
    "united kingdom": "United Kingdom",
}


# ============================================================
# Issue Management
# ============================================================

def add_issue(issue_list, row_number, order_id, field, issue, severity):
    issue_list.append({
        "excel_row": row_number,
        "order_id": order_id,
        "field": field,
        "issue": issue,
        "severity": severity,
    })


# ============================================================
# Data Audit
# ============================================================

def audit_data(df):
    issues = []

    # Reset index to ensure reliable row-based checks.
    audited = df.copy().reset_index(drop=True)

    # Calculate duplicate order IDs once.
    duplicate_order_mask = audited["order_id"].duplicated(keep=False)

    for index, row in audited.iterrows():
        excel_row = index + 2
        order_id = row.get("order_id")

        # ----------------------------------------------------
        # 1. Missing required values
        # ----------------------------------------------------

        for field in REQUIRED_FIELDS:
            value = row.get(field)

            if pd.isna(value) or str(value).strip() == "":
                add_issue(
                    issues,
                    excel_row,
                    order_id,
                    field,
                    "Missing value",
                    "High",
                )

        # ----------------------------------------------------
        # 2. Invalid email
        # ----------------------------------------------------

        email = row.get("email")

        if pd.notna(email):
            email = str(email).strip()

            if not (
                "@" in email
                and "." in email.split("@")[-1]
                and " " not in email
                and email.count("@") == 1
            ):
                add_issue(
                    issues,
                    excel_row,
                    order_id,
                    "email",
                    "Invalid email format",
                    "High",
                )

        # ----------------------------------------------------
        # 3. Duplicate order ID
        # ----------------------------------------------------

        if pd.notna(order_id) and duplicate_order_mask.iloc[index]:
            add_issue(
                issues,
                excel_row,
                order_id,
                "order_id",
                "Duplicate order ID",
                "High",
            )

        # ----------------------------------------------------
        # 4. Invalid quantity
        # ----------------------------------------------------

        quantity = row.get("quantity")

        if pd.notna(quantity):
            try:
                if float(quantity) <= 0:
                    add_issue(
                        issues,
                        excel_row,
                        order_id,
                        "quantity",
                        "Quantity must be greater than zero",
                        "High",
                    )
            except (TypeError, ValueError):
                add_issue(
                    issues,
                    excel_row,
                    order_id,
                    "quantity",
                    "Invalid quantity value",
                    "High",
                )

        # ----------------------------------------------------
        # 5. Invalid unit price
        # ----------------------------------------------------

        price = row.get("unit_price")

        if pd.notna(price):
            try:
                if float(price) <= 0:
                    add_issue(
                        issues,
                        excel_row,
                        order_id,
                        "unit_price",
                        "Unit price must be greater than zero",
                        "High",
                    )
            except (TypeError, ValueError):
                add_issue(
                    issues,
                    excel_row,
                    order_id,
                    "unit_price",
                    "Invalid unit price value",
                    "High",
                )

        # ----------------------------------------------------
        # 6. Invalid date
        # ----------------------------------------------------

        date_value = row.get("order_date")

        if pd.notna(date_value):
            parsed_date = pd.to_datetime(
                date_value,
                errors="coerce",
            )

            if pd.isna(parsed_date):
                add_issue(
                    issues,
                    excel_row,
                    order_id,
                    "order_date",
                    "Invalid date format",
                    "Medium",
                )

        # ----------------------------------------------------
        # 7. Inconsistent country naming
        # ----------------------------------------------------

        country = row.get("country")

        if pd.notna(country):
            country_text = str(country).strip()

            normalized_country = COUNTRY_ALIASES.get(
                country_text.lower()
            )

            if (
                normalized_country
                and country_text != normalized_country
            ):
                add_issue(
                    issues,
                    excel_row,
                    order_id,
                    "country",
                    f"Inconsistent country format: {country_text}",
                    "Low",
                )

            elif not normalized_country:
                add_issue(
                    issues,
                    excel_row,
                    order_id,
                    "country",
                    "Unrecognized country value",
                    "Medium",
                )

        # ----------------------------------------------------
        # 8. Inconsistent payment status
        # ----------------------------------------------------

        status = row.get("payment_status")

        if pd.notna(status):
            status_text = str(status).strip()

            if status_text.lower() not in VALID_STATUSES:
                add_issue(
                    issues,
                    excel_row,
                    order_id,
                    "payment_status",
                    "Unrecognized payment status",
                    "Medium",
                )

            elif status_text != status_text.lower().capitalize():
                add_issue(
                    issues,
                    excel_row,
                    order_id,
                    "payment_status",
                    f"Inconsistent status capitalization: {status_text}",
                    "Low",
                )

    issue_columns = [
        "excel_row",
        "order_id",
        "field",
        "issue",
        "severity",
    ]

    issue_df = pd.DataFrame(
        issues,
        columns=issue_columns,
    )

    return audited, issue_df


# ============================================================
# Quality Summary
# ============================================================

def build_quality_summary(df, issue_df):
    total_records = len(df)
    total_cells = total_records * len(REQUIRED_FIELDS)

    missing_count = sum(
        df[field].isna().sum()
        + (
            df[field]
            .astype("string")
            .str.strip()
            .eq("")
            .sum()
        )
        for field in REQUIRED_FIELDS
    )

    duplicate_records = (
        df["order_id"].duplicated(keep=False).sum()
    )

    if issue_df.empty:
        invalid_emails = 0
        high_issues = 0
        medium_issues = 0
        low_issues = 0
    else:
        invalid_emails = (
            (
                (issue_df["field"] == "email")
                & (issue_df["issue"] == "Invalid email format")
            ).sum()
        )

        high_issues = (
            issue_df["severity"] == "High"
        ).sum()

        medium_issues = (
            issue_df["severity"] == "Medium"
        ).sum()

        low_issues = (
            issue_df["severity"] == "Low"
        ).sum()

    issue_count = len(issue_df)

    # This is a project-defined audit score,
    # not an industry-standard accuracy percentage.
    if total_cells > 0:
        score = max(
            0,
            round(
                (1 - issue_count / total_cells) * 100,
                2,
            ),
        )
    else:
        score = 100.0

    summary = [
        ("Total records", total_records),
        ("Total required data cells", total_cells),
        ("Total issue occurrences", issue_count),
        ("Records with duplicate order IDs", int(duplicate_records)),
        ("Missing required values", int(missing_count)),
        ("Invalid email formats", int(invalid_emails)),
        ("High severity issues", int(high_issues)),
        ("Medium severity issues", int(medium_issues)),
        ("Low severity issues", int(low_issues)),
        ("Data quality score (%)", score),
    ]

    return pd.DataFrame(
        summary,
        columns=["Metric", "Result"],
    )


# ============================================================
# Quality Checks
# ============================================================

def build_quality_checks(issue_df):
    checks = [
        ("Missing values", "Missing value"),
        ("Duplicate order IDs", "Duplicate order ID"),
        ("Invalid email formats", "Invalid email format"),
        ("Invalid dates", "Invalid date format"),
        (
            "Invalid quantities",
            "Quantity must be greater than zero",
        ),
        (
            "Invalid unit prices",
            "Unit price must be greater than zero",
        ),
        (
            "Country inconsistencies",
            "Inconsistent country format",
        ),
        (
            "Unrecognized country values",
            "Unrecognized country value",
        ),
        (
            "Payment status inconsistencies",
            "Inconsistent status capitalization",
        ),
        (
            "Unrecognized payment statuses",
            "Unrecognized payment status",
        ),
    ]

    results = []

    for label, issue_text in checks:
        if issue_df.empty:
            count = 0
        else:
            if issue_text.startswith("Inconsistent"):
                mask = issue_df["issue"].apply(
                    lambda value: str(value).startswith(issue_text)
                )
            else:
                mask = issue_df["issue"] == issue_text

            count = int(mask.sum())

        results.append({
            "Quality Check": label,
            "Issue Count": count,
            "Status": "Passed" if count == 0 else "Issues Found",
        })

    return pd.DataFrame(results)


# ============================================================
# Excel Formatting
# ============================================================

def format_workbook(file_path):
    workbook = load_workbook(file_path)

    # Theme colors
    navy = "17365D"
    blue = "D9EAF7"
    white = "FFFFFF"
    red = "FCE4D6"
    green = "E2F0D9"
    yellow = "FFF2CC"
    light_gray = "F2F2F2"

    thin_gray = Side(
        style="thin",
        color="D9E1F2",
    )

    # --------------------------------------------------------
    # General worksheet formatting
    # --------------------------------------------------------

    for ws in workbook.worksheets:
        ws.sheet_view.showGridLines = False

        if ws.title == "Dashboard":
            header_row = 3
            ws.freeze_panes = "A4"
            ws.auto_filter.ref = f"A3:B{ws.max_row}"
        else:
            header_row = 1
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

        # Format actual header row.
        for cell in ws[header_row]:
            cell.fill = PatternFill(
                "solid",
                fgColor=navy,
            )

            cell.font = Font(
                color=white,
                bold=True,
            )

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
            )

        ws.row_dimensions[header_row].height = 25

        # Format body cells.
        for row in ws.iter_rows(min_row=header_row + 1):
            for cell in row:
                cell.alignment = Alignment(
                    vertical="center",
                )

                cell.border = Border(
                    bottom=thin_gray,
                )

        # Automatic column widths.
        for column_cells in ws.columns:
            max_length = max(
                (
                    len(str(cell.value))
                    if cell.value is not None
                    else 0
                )
                for cell in column_cells
            )

            column_letter = get_column_letter(
                column_cells[0].column
            )

            ws.column_dimensions[column_letter].width = min(
                max(max_length + 4, 12),
                42,
            )

    # --------------------------------------------------------
    # Dashboard formatting
    # --------------------------------------------------------

    if "Dashboard" in workbook.sheetnames:
        ws = workbook["Dashboard"]

        ws.merge_cells("A1:B1")

        title = ws["A1"]
        title.value = "SALES DATA QUALITY AUDIT"

        title.font = Font(
            name="Arial",
            size=16,
            bold=True,
            color=white,
        )

        title.fill = PatternFill(
            "solid",
            fgColor=navy,
        )

        title.alignment = Alignment(
            horizontal="center",
            vertical="center",
        )

        ws.row_dimensions[1].height = 34
        ws.row_dimensions[2].height = 10

        ws.column_dimensions["A"].width = 38
        ws.column_dimensions["B"].width = 23

        # Style dashboard metrics.
        for row in range(4, ws.max_row + 1):
            metric_cell = ws.cell(row, 1)
            result_cell = ws.cell(row, 2)

            metric_cell.font = Font(
                bold=True,
                color=navy,
            )

            result_cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
            )

            # Highlight key indicators.
            if metric_cell.value == "Total issue occurrences":
                metric_cell.fill = PatternFill(
                    "solid",
                    fgColor=yellow,
                )
                result_cell.fill = PatternFill(
                    "solid",
                    fgColor=yellow,
                )

            elif metric_cell.value == "Data quality score (%)":
                metric_cell.fill = PatternFill(
                    "solid",
                    fgColor=green,
                )
                result_cell.fill = PatternFill(
                    "solid",
                    fgColor=green,
                )

                result_cell.number_format = '0.00"%"'

            elif metric_cell.value == "High severity issues":
                metric_cell.fill = PatternFill(
                    "solid",
                    fgColor=red,
                )
                result_cell.fill = PatternFill(
                    "solid",
                    fgColor=red,
                )

        # Dashboard chart.
        chart = BarChart()
        chart.type = "bar"
        chart.style = 10
        chart.title = "Issues by Quality Check"
        chart.y_axis.title = "Quality Check"
        chart.x_axis.title = "Issue Count"
        chart.height = 9
        chart.width = 17
        chart.legend = None

        checks_ws = workbook["Quality Checks"]

        data = Reference(
            checks_ws,
            min_col=2,
            min_row=1,
            max_row=checks_ws.max_row,
        )

        categories = Reference(
            checks_ws,
            min_col=1,
            min_row=2,
            max_row=checks_ws.max_row,
        )

        chart.add_data(
            data,
            titles_from_data=True,
        )

        chart.set_categories(categories)

        ws.add_chart(chart, "D3")

    # --------------------------------------------------------
    # Issue severity formatting
    # --------------------------------------------------------

    if "Issue Details" in workbook.sheetnames:
        ws = workbook["Issue Details"]

        headers = {
            cell.value: cell.column
            for cell in ws[1]
        }

        severity_col = headers.get("severity")

        if severity_col:
            for row in range(2, ws.max_row + 1):
                cell = ws.cell(
                    row,
                    severity_col,
                )

                if cell.value == "High":
                    cell.fill = PatternFill(
                        "solid",
                        fgColor=red,
                    )

                    cell.font = Font(
                        bold=True,
                        color="9C0006",
                    )

                elif cell.value == "Medium":
                    cell.fill = PatternFill(
                        "solid",
                        fgColor=yellow,
                    )

                elif cell.value == "Low":
                    cell.fill = PatternFill(
                        "solid",
                        fgColor=green,
                    )

    # --------------------------------------------------------
    # Quality Checks formatting
    # --------------------------------------------------------

    if "Quality Checks" in workbook.sheetnames:
        ws = workbook["Quality Checks"]

        ws.column_dimensions["A"].width = 36
        ws.column_dimensions["B"].width = 18
        ws.column_dimensions["C"].width = 20

        for row in range(2, ws.max_row + 1):
            status_cell = ws.cell(row, 3)

            if status_cell.value == "Passed":
                status_cell.fill = PatternFill(
                    "solid",
                    fgColor=green,
                )

            else:
                status_cell.fill = PatternFill(
                    "solid",
                    fgColor=yellow,
                )

    # --------------------------------------------------------
    # Audited Data formatting
    # --------------------------------------------------------

    if "Audited Data" in workbook.sheetnames:
        ws = workbook["Audited Data"]

        headers = {
            cell.value: cell.column
            for cell in ws[1]
        }

        for field in ["unit_price", "sales_amount"]:
            col = headers.get(field)

            if col:
                for row in range(2, ws.max_row + 1):
                    ws.cell(row, col).number_format = '$#,##0.00'

        date_col = headers.get("order_date")

        if date_col:
            for row in range(2, ws.max_row + 1):
                ws.cell(row, date_col).number_format = "yyyy-mm-dd"

    workbook.save(file_path)


# ============================================================
# Main Program
# ============================================================

def main():
    OUTPUT_DIR.mkdir(
        parents=True,
        exist_ok=True,
    )

    if not INPUT_FILE.exists():
        raise FileNotFoundError(
            f"Source Excel file not found: {INPUT_FILE}"
        )

    print("Loading source Excel file...")

    df = pd.read_excel(
        INPUT_FILE,
        sheet_name="Sales Data",
    )

    missing_columns = [
        field
        for field in REQUIRED_FIELDS
        if field not in df.columns
    ]

    if missing_columns:
        raise ValueError(
            f"Missing required columns: {missing_columns}"
        )

    print(f"Loaded records: {len(df)}")

    audited_df, issue_df = audit_data(df)

    summary_df = build_quality_summary(
        df,
        issue_df,
    )

    checks_df = build_quality_checks(
        issue_df,
    )

    print("Generating Excel quality report...")

    with pd.ExcelWriter(
        OUTPUT_FILE,
        engine="openpyxl",
    ) as writer:

        # Dashboard
        summary_df.to_excel(
            writer,
            sheet_name="Dashboard",
            index=False,
            startrow=2,
        )

        dashboard_ws = writer.sheets["Dashboard"]

        dashboard_ws["A1"] = "SALES DATA QUALITY AUDIT"

        # Audited Data
        audited_df.to_excel(
            writer,
            sheet_name="Audited Data",
            index=False,
        )

        # Issue Details
        issue_df.to_excel(
            writer,
            sheet_name="Issue Details",
            index=False,
        )

        # Quality Checks
        checks_df.to_excel(
            writer,
            sheet_name="Quality Checks",
            index=False,
        )

    format_workbook(OUTPUT_FILE)

    print("=" * 55)
    print("DATA QUALITY AUDIT COMPLETED")
    print("=" * 55)
    print(f"Total records: {len(df)}")
    print(f"Issue occurrences: {len(issue_df)}")
    print(
        f"Quality score: {summary_df.iloc[-1]['Result']}%"
    )
    print(f"Excel report: {OUTPUT_FILE}")
    print("=" * 55)


if __name__ == "__main__":
    main()
