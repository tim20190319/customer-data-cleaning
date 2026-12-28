
from pathlib import Path
import random
import pandas as pd

random.seed(42)

BASE_DIR = Path(__file__).resolve().parents[1]
OUTPUT_DIR = BASE_DIR / "data" / "raw"
OUTPUT_FILE = OUTPUT_DIR / "sales_data.xlsx"

OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

names = [
    "John Smith", "Sarah Jones", "Michael Brown", "Emily Davis",
    "David Wilson", "Jessica Miller", "Robert Taylor", "Amanda White",
    "Daniel Harris", "Olivia Martin"
]

products = [
    "Wireless Headphones", "Laptop Stand", "USB-C Hub",
    "Mechanical Keyboard", "Wireless Mouse"
]

countries = ["United States", "USA", "usa", "Canada", "United Kingdom"]
statuses = ["Paid", "Pending", "Refunded", "paid", "PENDING"]

records = []

for i in range(1, 101):
    name = random.choice(names)
    email_name = name.lower().replace(" ", ".")
    email = f"{email_name}@example.com"

    record = {
        "order_id": f"ORD-{i:04d}",
        "customer_name": name,
        "email": email,
        "order_date": pd.Timestamp("2026-01-01")
        + pd.Timedelta(days=random.randint(0, 300)),
        "product": random.choice(products),
        "quantity": random.randint(1, 5),
        "unit_price": round(random.uniform(15, 250), 2),
        "country": random.choice(countries),
        "payment_status": random.choice(statuses),
    }

    records.append(record)

df = pd.DataFrame(records)

# Deliberately introduce data quality issues.

# Missing values
for row in [4, 17, 32]:
    df.loc[row, "email"] = None

for row in [8, 25]:
    df.loc[row, "order_date"] = None

for row in [12, 45]:
    df.loc[row, "customer_name"] = None

# Invalid email addresses
df.loc[10, "email"] = "john.smith.example.com"
df.loc[29, "email"] = "invalid-email"

# Duplicate order IDs
df.loc[50, "order_id"] = df.loc[5, "order_id"]
df.loc[75, "order_id"] = df.loc[20, "order_id"]

# Invalid numeric values
df.loc[15, "quantity"] = -3
df.loc[35, "quantity"] = 0
df.loc[60, "unit_price"] = -49.99

# Missing prices
df.loc[70, "unit_price"] = None

# Inconsistent country and payment status values
df.loc[5, "country"] = "usa"
df.loc[6, "country"] = "USA"
df.loc[7, "payment_status"] = "paid"
df.loc[8, "payment_status"] = "PENDING"

# Add calculated sales amount
df["sales_amount"] = (
    df["quantity"] * df["unit_price"]
).round(2)

# Export Excel source file
with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="Sales Data", index=False)

    worksheet = writer.sheets["Sales Data"]
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    for column_cells in worksheet.columns:
        max_length = max(
            len(str(cell.value)) if cell.value is not None else 0
            for cell in column_cells
        )
        worksheet.column_dimensions[
            column_cells[0].column_letter
        ].width = min(max_length + 3, 30)

print("=" * 55)
print("SAMPLE SALES DATA GENERATED")
print("=" * 55)
print(f"Total records: {len(df)}")
print(f"Output file: {OUTPUT_FILE}")
print("Data type: Synthetic demo data")
print("=" * 55)
