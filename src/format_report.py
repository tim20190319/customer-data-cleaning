from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule

BASE_DIR = Path(__file__).resolve().parent.parent
FILE = BASE_DIR / "output" / "data_quality_report.xlsx"

if not FILE.exists():
    raise FileNotFoundError(FILE)

wb = load_workbook(FILE)

NAVY = "17365D"
BLUE = "D9EAF7"
LIGHT = "F3F6FA"
WHITE = "FFFFFF"
GOLD = "D6A84B"
GRAY = "64748B"

thin_gray = Side(style="thin", color="DCE3EB")

def format_sheet(ws, title, subtitle):
    # Avoid adding duplicate title rows when rerunning
    if ws["A1"].value != title:
        ws.insert_rows(1, 3)

    ws["A1"] = title
    ws["A2"] = subtitle

    ws.merge_cells(start_row=1, start_column=1,
                   end_row=1, end_column=ws.max_column)
    ws.merge_cells(start_row=2, start_column=1,
                   end_row=2, end_column=ws.max_column)

    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 25
    ws.row_dimensions[3].height = 10
    ws.row_dimensions[4].height = 28

    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A1"].font = Font(
        name="Aptos Display", size=17,
        bold=True, color=WHITE
    )
    ws["A1"].alignment = Alignment(
        vertical="center", horizontal="left", indent=1
    )

    ws["A2"].fill = PatternFill("solid", fgColor=LIGHT)
    ws["A2"].font = Font(
        name="Aptos", size=10, italic=True, color=GRAY
    )
    ws["A2"].alignment = Alignment(
        vertical="center", horizontal="left", indent=1
    )

    # Table header
    for cell in ws[4]:
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(
            name="Aptos", size=10, bold=True, color=WHITE
        )
        cell.alignment = Alignment(
            horizontal="center", vertical="center",
            wrap_text=True
        )
        cell.border = Border(bottom=Side(style="medium", color=GOLD))

    # Table body
    for row in range(5, ws.max_row + 1):
        ws.row_dimensions[row].height = 24
        for cell in ws[row]:
            cell.font = Font(name="Aptos", size=10, color="243447")
            cell.alignment = Alignment(
                vertical="center", wrap_text=True
            )
            cell.border = Border(bottom=thin_gray)

            if row % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=LIGHT)

    ws.freeze_panes = "A5"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 95
    ws.sheet_properties.tabColor = NAVY

    # Set reasonable column widths
    for col_idx, column in enumerate(ws.iter_cols(), start=1):
        letter = get_column_letter(col_idx)
        values = [
            len(str(c.value or ""))
            for c in column[3:]
        ]
        max_length = max(values, default=10)
        ws.column_dimensions[letter].width = min(
            max(max_length + 3, 14), 36
        )

    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.print_title_rows = "1:4"


# Summary worksheet
summary = wb["Summary"]
format_sheet(
    summary,
    "CUSTOMER DATA QUALITY REPORT",
    "Executive summary | Synthetic sample data | Demo project"
)

summary.column_dimensions["A"].width = 38
summary.column_dimensions["B"].width = 20

for row in range(5, summary.max_row + 1):
    summary.cell(row, 1).font = Font(
        name="Aptos", size=10, bold=True, color=NAVY
    )
    summary.cell(row, 2).font = Font(
        name="Aptos", size=12, bold=True, color=NAVY
    )
    summary.cell(row, 2).alignment = Alignment(
        horizontal="center", vertical="center"
    )

# Record details worksheet
details = wb["Record Details"]
format_sheet(
    details,
    "CUSTOMER RECORD QUALITY DETAILS",
    "Record-level validation | Duplicate detection | Missing data review"
)

# Highlight duplicate and invalid email indicators
headers = {
    details.cell(4, col).value: col
    for col in range(1, details.max_column + 1)
}

for field in ["is_duplicate", "email_valid"]:
    if field in headers:
        col = headers[field]
        target = details.cell(5, col).coordinate[0]

        if field == "is_duplicate":
            details.conditional_formatting.add(
                f"{target}5:{target}{details.max_row}",
                CellIsRule(
                    operator="equal",
                    formula=["TRUE"],
                    fill=PatternFill("solid", fgColor="FCE4D6"),
                    font=Font(color="C00000", bold=True)
                )
            )
        else:
            details.conditional_formatting.add(
                f"{target}5:{target}{details.max_row}",
                CellIsRule(
                    operator="equal",
                    formula=["FALSE"],
                    fill=PatternFill("solid", fgColor="FFF2CC"),
                    font=Font(color="9C6500", bold=True)
                )
            )

wb.properties.title = "Customer Data Quality Report"
wb.properties.subject = "Customer data cleaning demonstration"
wb.properties.creator = "Customer Data Cleaning Demo"

wb.save(FILE)

print("Excel report formatting completed.")
print(f"Updated file: {FILE}")
print("Worksheets:", ", ".join(wb.sheetnames))

