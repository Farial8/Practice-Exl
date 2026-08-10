import pandas as pd

# Load the CSV file
Df = pd.read_csv("sales.csv")

# Convert date column to datetime
df["date"] = pd.to_datetime(df["date"])

# Calculate revenue for each transaction
df["sales"] = df["quantity"] * df["unit_price"]

# 1. Total sales
total_sales = df["sales"].sum()

# 2. Average order value
order_totals = df.groupby("order_id")["sales"].sum()
average_order_value = order_totals.mean()

# 3. Best-selling product
product_sales = df.groupby("product")["quantity"].sum()
best_selling_product = product_sales.idxmax()

# 4. Monthly sales
df["month"] = df["date"].dt.to_period("M").astype(str)

monthly_sales = (
    df.groupby("month")["sales"]
    .sum()
    .reset_index()
)

print(f"Total Sales: €{total_sales:.2f}")
print(f"Average Order Value: €{average_order_value:.2f}")
print(f"Best-Selling Product: {best_selling_product}")

print("\nMonthly Sales:")
print(monthly_sales)
