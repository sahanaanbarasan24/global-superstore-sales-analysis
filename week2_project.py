
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from pathlib import Path

# =====================================
# GLOBAL SUPERSTORE SALES ANALYSIS
# =====================================

# Find project folder
folder_path = Path(__file__).resolve().parent

# Load dataset
file_path = folder_path / "global_superstore_2016.xlsx.xlsx"
df = pd.read_excel(file_path, sheet_name="Orders")

print("\n================================")
print("GLOBAL SUPERSTORE SALES ANALYSIS")
print("================================")

# =====================================
# STEP 1: DATASET INFORMATION
# =====================================

print("\n1. DATASET INFORMATION")
print("Total Rows:", df.shape[0])
print("Total Columns:", df.shape[1])

print("\nColumn Names:")
print(df.columns.tolist())

# Check missing values
print("\n2. MISSING VALUES")
print(df.isnull().sum())

# Calculate total sales
total_sales = df["Sales"].sum()

print("\n3. TOTAL SALES")
print("Total Sales:", round(total_sales, 2))

# Calculate total profit
total_profit = df["Profit"].sum()

print("\n4. TOTAL PROFIT")
print("Total Profit:", round(total_profit, 2))

# Sales by category
category_sales = df.groupby("Category")["Sales"].sum()

print("\n5. SALES BY CATEGORY")
print(category_sales)

print("\nPROJECT STEP 1 COMPLETED!")

# =====================================
# STEP 2: DATA VISUALIZATION
# =====================================

# CHART 1: SALES BY CATEGORY

plt.figure(figsize=(8, 5))
category_sales.plot(kind="bar")

plt.title("Sales by Product Category")
plt.xlabel("Category")
plt.ylabel("Total Sales")
plt.xticks(rotation=0)
plt.tight_layout()

plt.savefig(folder_path / "sales_by_category.png")
plt.close()


# CHART 2: PROFIT BY REGION

region_profit = df.groupby("Region")["Profit"].sum().sort_values(
    ascending=False
)

plt.figure(figsize=(9, 5))
region_profit.plot(kind="bar")

plt.title("Profit by Region")
plt.xlabel("Region")
plt.ylabel("Total Profit")
plt.xticks(rotation=45)
plt.tight_layout()

plt.savefig(folder_path / "profit_by_region.png")
plt.close()


# CHART 3: MONTHLY SALES TREND

df["Order Date"] = pd.to_datetime(df["Order Date"])

monthly_sales = df.groupby(
    df["Order Date"].dt.to_period("M")
)["Sales"].sum()

plt.figure(figsize=(12, 5))
plt.plot(
    monthly_sales.index.astype(str),
    monthly_sales.values,
    marker="o"
)

plt.title("Monthly Sales Trend")
plt.xlabel("Month")
plt.ylabel("Total Sales")
plt.xticks(rotation=90)
plt.tight_layout()

plt.savefig(folder_path / "monthly_sales_trend.png")
plt.close()

print("\nSTEP 2: DATA VISUALIZATION COMPLETED!")

print("\n================================")
print("PROJECT COMPLETED SUCCESSFULLY!")
print("================================")

print("\nThree chart images saved:")
print("1. sales_by_category.png")
print("2. profit_by_region.png")
print("3. monthly_sales_trend.png")


# =====================================
# STEP 3: DATA ANALYSIS
# =====================================

print("\n================================")
print("STEP 3: DATA ANALYSIS")
print("================================")

# 1. TOP 10 PRODUCTS BY SALES

top_products = df.groupby("Product Name")["Sales"].sum().sort_values(
    ascending=False
).head(10)

print("\n1. TOP 10 PRODUCTS BY SALES")
print(top_products)


# 2. TOP 10 PRODUCTS BY PROFIT

top_profit_products = df.groupby("Product Name")["Profit"].sum().sort_values(
    ascending=False
).head(10)

print("\n2. TOP 10 PRODUCTS BY PROFIT")
print(top_profit_products)


# 3. SALES BY REGION

sales_region = df.groupby("Region")["Sales"].sum().sort_values(
    ascending=False
)

print("\n3. SALES BY REGION")
print(sales_region)


# 4. PROFIT BY CATEGORY

profit_category = df.groupby("Category")["Profit"].sum().sort_values(
    ascending=False
)

print("\n4. PROFIT BY CATEGORY")
print(profit_category)


# SAVE ANALYSIS RESULTS TO EXCEL

with pd.ExcelWriter(folder_path / "sales_analysis_results.xlsx") as writer:
    top_products.to_excel(writer, sheet_name="Top 10 Sales")
    top_profit_products.to_excel(writer, sheet_name="Top 10 Profit")
    sales_region.to_excel(writer, sheet_name="Sales by Region")
    profit_category.to_excel(writer, sheet_name="Profit by Category")

print("\nSTEP 3: DATA ANALYSIS COMPLETED!")



# =====================================
# STEP 4: ADVANCED VISUALIZATION
# =====================================

print("\n================================")
print("STEP 4: ADVANCED VISUALIZATION")
print("================================")

# CHART 4: TOP 10 PRODUCTS BY SALES

top_products = df.groupby("Product Name")["Sales"].sum().sort_values(
    ascending=False
).head(10)

plt.figure(figsize=(12, 6))
top_products.sort_values().plot(kind="barh")

plt.title("Top 10 Products by Sales")
plt.xlabel("Total Sales")
plt.ylabel("Product Name")
plt.tight_layout()

plt.savefig(folder_path / "top_10_products_sales.png")
plt.close()


# CHART 5: PROFIT BY CATEGORY

profit_category = df.groupby("Category")["Profit"].sum()

plt.figure(figsize=(8, 5))
profit_category.plot(kind="bar")

plt.title("Profit by Product Category")
plt.xlabel("Category")
plt.ylabel("Total Profit")
plt.xticks(rotation=0)
plt.tight_layout()

plt.savefig(folder_path / "profit_by_category.png")
plt.close()

print("\nSTEP 4: VISUALIZATION COMPLETED!")
print("Two additional charts saved successfully!")
