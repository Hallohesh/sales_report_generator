# price is a unit price
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

df = pd.read_excel("messy_sales.xlsx")

#  DROP EXACT DUPLICATE 
df = df.drop_duplicates()

#  STANDARDIZE MIXED DATES
df["date"] = pd.to_datetime(df["date"], format="mixed")

#  CLEAN THE TEXT
df["customer"] = df["customer"].str.strip().str.title()
df["product"] = (
                df["product"]
                .str.strip()
                .str.replace(r"\s+", " ", regex=True)
                .str.lower()
)

typo_map = {
    "fenty lipgloss": "fenty lip gloss",
    "fenty gloss": "fenty lip gloss",
    "br540perfume": "br540 perfume",
    "prada ppaaradoxe": "prada paradoxe",
    "rhode creammmm blush": "rhode cream blush",
    "khamrah lattaffa": "khamrah lattafa",
    "khamarah lattafa": "khamrah lattafa",
    "dior lipglows": "dior lip glow",
    "hudabeauty easy ba ke": "hudabeauty easy bake"
}
df["product"] = df["product"].replace(typo_map)

#  FIX PRICES
df["price"] = pd.to_numeric(
                df["price"]
                .astype(str)
                .str.replace("N", "", regex=False),
                errors="coerce"
)

df["price"] = df["price"].fillna(df.groupby("product")["price"].transform("first"))

#  FIX QUANTITY -- assumed typo
df["qty"] = df["qty"].replace(0, 1)

#  FIX ORDER ID -- a repeated ID for a different order
condition = (df["customer"] == "Shully") & (df["date"] == "2026-12-04")
df.loc[condition, "order_id"] = 20

#  TOTAL SALES FOR EACH ROW
df["total_sales"] = df["qty"] * df["price"]
# print(df[["product", "qty", "price", "total_sales"]])

#  ORDERS PER CUSTOMER
customer_summary = (
                    df.groupby("customer", as_index=False)
                    .agg(
                        total_orders = ("order_id", "count"),
                        total_item = ("qty", "sum"),
                        total_spent = ("total_sales", "sum")
                    )
                    .sort_values(by="total_spent", ascending=False)
)
print("\n------------ CUSTOMER SUMMARY ------------")
print(customer_summary)

#   BEST SELLERS BY UNIT
best_sellers = (
                df.groupby("product", as_index=False)
                .agg(
                    total_orders = ("order_id", "count"),
                    units_sold = ("qty", "sum"),
                    total_revenue = ("total_sales", "sum")
                )
                .sort_values(by="units_sold", ascending=False)
)
print("\n" + " BEST SELLERS ".center(55, "*"))
print(best_sellers)

# CHECKS (expected: 20, 12, 0, 0, 1,561,860)
print("--- Checks ---")
print(f"Rows: {len(df)}")
print(f"Distinct products: {df['product'].nunique()}")
print(f"Missing prices: {df['price'].isna().sum()}")
print(f"Missing dates: {df['date'].isna().sum()}")
print(f"Total sales: {df['total_sales'].sum():,.0f}")

# LOAD INVENTORY TABLE
stock_df = pd.read_excel("stock.xlsx")
print("\n" + " STOCK TABLE ".center(55, "-"))
print(stock_df)

# MERGE SALES WITH STOCK
inventory = pd.merge(best_sellers, stock_df, on="product", how="right")

# FILL NaN SALES WITH 0 FOR UNSOLD PRODUCTS
inventory["total_orders"] = inventory["total_orders"].fillna(0).astype(int)
inventory["units_sold"] = inventory["units_sold"].fillna(0).astype(int)
inventory["total_revenue"] = inventory["total_revenue"].fillna(0)

# CALCULATE REMAINING STOCK AND FLAG STATUS
inventory["stock_left"] = inventory["stock_level"] - inventory["units_sold"]
inventory["status"] = "OK"
inventory.loc[inventory["stock_left"] <= inventory["reorder_level"], "status"] = "LOW STOCK"

# CREATE A LOW STOCK ALERT TABLE FOR URGENT RESTOCK
low_stock_alert = inventory[inventory["status"] == "LOW STOCK"].sort_values(by="stock_left")
print("\n---- LOW STOCK ALERT ----")
print(low_stock_alert[["product", "stock_level", "units_sold", "stock_left", "reorder_level", "status"]])
print(inventory)

# SAVE
report_file = "cleaned_sales.xlsx"

with pd.ExcelWriter(report_file, engine="openpyxl", datetime_format="YYYY-MM-DD"
) as writer:
    df.to_excel(writer, sheet_name="Cleaned_Data", index=False)
    best_sellers.to_excel(writer, sheet_name="Best_Seller", index=False)
    customer_summary.to_excel(writer, sheet_name="Customer_Summary", index=False)
    low_stock_alert.to_excel(writer, sheet_name="low_stock_alert", index=False)

print(f"{report_file} updated with 4 tabs!")


wb = load_workbook("cleaned_sales.xlsx")
money_col = ["price", "total_sales", "total_revenue", "total_spent"]

# loop through every tab in the workbook
for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]
    ws.freeze_panes = "A2"

    # make row 1 headers bold and white on a dark blue fill
    for col in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col)
        ws[col_letter + "1"].font = Font(bold=True, color="FFFFFF")
        ws[col_letter + "1"].fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        ws[col_letter + "1"].alignment = Alignment(horizontal="center")

        if ws[col_letter + "1"].value in money_col:
            for row in range(2, ws.max_row + 1):
                ws[col_letter + str(row)].number_format = "₦#,##0"

        # widen each column so text doesn't get cut off
        ws.column_dimensions[col_letter].width = 20

# highlight low stock rows on the low stock table
alert_ws = wb["low_stock_alert"]
red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
red_font = Font(bold=True, color="9C0006")

# position of the 'status' column, starting from 0, in the order pandas saved them
status_idx = list(low_stock_alert.columns).index("status")

for row in alert_ws.iter_rows(min_row=2):
    if row[status_idx].value == "LOW STOCK":
        for cell in row:
            cell.fill = red_fill
            cell.font = red_font

wb.save("cleaned_sales.xlsx")
print("styling complete!")
