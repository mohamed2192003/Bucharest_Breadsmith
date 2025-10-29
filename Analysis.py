import pandas as pd
import numpy as np
import plotly.express as px
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import plotly.io as pio
import os


np.random.seed(42)
dates = pd.date_range(start="2024-01-01", end="2024-03-31")

daily_sales = pd.DataFrame({
    "Date": dates,
    "Revenue": np.random.randint(200, 800, len(dates)),
    "Ads_Spend": np.random.randint(20, 100, len(dates)),
    "Product": np.random.choice(["Coffee", "Pastry", "Sandwich"], len(dates)),
    "Quantity_Sold": np.random.randint(10, 100, len(dates))
})

daily_sales["Profit"] = daily_sales["Revenue"] - daily_sales["Ads_Spend"]

summary = pd.DataFrame({
    "Metric": ["Total Revenue", "Total Profit", "Average Daily Sales", "Ad Efficiency"],
    "Value": [
        daily_sales["Revenue"].sum(),
        daily_sales["Profit"].sum(),
        daily_sales["Revenue"].mean(),
        (daily_sales["Profit"].sum() / daily_sales["Ads_Spend"].sum()) * 100
    ]
})

product_profit = (
    daily_sales.groupby("Product")[["Revenue", "Profit"]]
    .sum()
    .reset_index()
    .sort_values("Profit", ascending=False)
)

ad_impact = (
    daily_sales.groupby("Date")[["Ads_Spend", "Profit"]]
    .sum()
    .reset_index()
)

fig1 = px.line(ad_impact, x="Date", y="Profit", title="Daily Profit Trend")
fig2 = px.bar(product_profit, x="Product", y="Profit", title="Profit by Product")

pio.write_image(fig1, "Profit_Trend.png", width=800, height=500)
pio.write_image(fig2, "Profit_By_Product.png", width=800, height=500)

output_file = "Bucharest_Breadsmith_Analysis.xlsx"

with pd.ExcelWriter(output_file, engine="openpyxl", mode="w") as writer:
    summary.to_excel(writer, index=False, sheet_name="Summary")
    daily_sales.to_excel(writer, index=False, sheet_name="Daily_Sales")
    ad_impact.to_excel(writer, index=False, sheet_name="Ad_Impact")
    product_profit.to_excel(writer, index=False, sheet_name="Product_Profit")

wb = load_workbook(output_file)
ws = wb["Summary"]

header_font = Font(bold=True, color="FFFFFF")
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
align_center = Alignment(horizontal="center", vertical="center")
border_style = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)

for cell in ws[1]:
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = align_center
    cell.border = border_style

for row in ws.iter_rows(min_row=2, min_col=1, max_col=2):
    metric_cell, value_cell = row
    metric_cell.border = border_style
    value_cell.border = border_style

    if "Revenue" in metric_cell.value or "Profit" in metric_cell.value:
        value_cell.number_format = "$#,##0.00"
    elif "Efficiency" in metric_cell.value:
        value_cell.number_format = "0.00%"
        value_cell.value = value_cell.value / 100  

for col in ["A", "B"]:
    ws.column_dimensions[col].width = 25

img1 = XLImage("Profit_Trend.png")
img2 = XLImage("Profit_By_Product.png")

ws.add_image(img1, "D2")
ws.add_image(img2, "D25")

wb.save(output_file)

print("✅ All analyses, KPIs, and charts successfully saved to Excel with embedded visuals!")