import pandas as pd
#Load Excel file
df = pd.read_excel("sales_data.xlsx")

#Clean Data
df.drop_duplicates(inplace=True)
df.dropna(inplace=True)

#  Convert 'Date' column to datetime
df['Date'] = pd.to_datetime(df['Date'])

#Add Total Sales if not already present
if 'Total Sales' not in df.columns:
    df['Total Sales'] = df['Units Sold'] * df['Unit Price']

# Total Sales by Month
df['Month'] = df['Date'].dt.to_period('M')
monthly_sales = df.groupby('Month')['Total Sales'].sum().reset_index()

# Top 5 Products by Total Sales
top_products = df.groupby('Product')['Total Sales'].sum().sort_values(ascending=False).head(5)

#  Sales by Region
region_sales = df.groupby('Region')['Total Sales'].sum().reset_index()

with pd.ExcelWriter("sales_report.xlsx", engine='openpyxl') as writer:
    df.to_excel(writer, sheet_name="Cleaned Data", index=False)
    monthly_sales.to_excel(writer, sheet_name="Monthly Sales", index=False)
    top_products.to_frame().to_excel(writer, sheet_name="Top Products")
    region_sales.to_excel(writer, sheet_name="Sales by Region", index=False)

print("Analysis complete and saved to 'sales_report.xlsx'")
