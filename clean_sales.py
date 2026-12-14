# price is a unit price
import pandas as pd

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
print(df[["product", "qty", "price", "total_sales"]])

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

# SAVE
with pd.ExcelWriter("cleaned_sales.xlsx", engine="openpyxl", datetime_format="YYYY-MM-DD"
    ) as writer:
    df.to_excel(writer, sheet_name="Cleaned_Data", index=False)
    best_sellers.to_excel(writer, sheet_name="Best_Seller", index=False)
    customer_summary.to_excel(writer, sheet_name="Customer_Summary", index=False)

print("cleaned_sales.xlsx saved successfully!")
