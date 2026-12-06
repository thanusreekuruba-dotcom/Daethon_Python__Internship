# Corporate Financial KPI and Variance Analysis
# Run: pip install pandas numpy matplotlib seaborn plotly openpyxl
# Then: python financial_kpi_project.py
#
# Note: the starter workbook may not include approved budget targets or
# manufacturing cost-center data. Budget columns below are illustrative.

import os
import urllib.request
import warnings
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
import plotly.graph_objects as go

warnings.filterwarnings("ignore")
DATA_URL = "https://www.datheon.in/datasets/financial_sample.xlsx"
DATA_FILE = "financial_sample.xlsx"
OUT = "Financial_KPI_Results"
CHARTS = os.path.join(OUT, "charts")
os.makedirs(CHARTS, exist_ok=True)
sns.set_theme(style="whitegrid")

# Editable illustrative planning assumptions
BUDGET_SALES_GROWTH = 0.05
BUDGET_DISCOUNT_RATE = 0.08
BUDGET_COGS_RATE = 0.60


def col(data, choices, required=True):
    lookup = {str(x).strip().lower(): x for x in data.columns}
    for choice in choices:
        if choice.lower() in lookup:
            return lookup[choice.lower()]
    if required:
        raise ValueError(f"Required column not found: {choices}. Found: {list(data.columns)}")
    return None


def num(series):
    return pd.to_numeric(
        series.astype(str).str.replace(r"[$,]", "", regex=True).str.strip(),
        errors="coerce"
    ).fillna(0)


def div(a, b):
    a = np.asarray(a, dtype=float)
    b = np.asarray(b, dtype=float)
    return np.divide(a, b, out=np.zeros_like(a), where=b != 0)


def dimension_report(data, dimension):
    x = data.groupby(dimension, dropna=False).agg(
        Gross_Sales=("Gross Sales", "sum"),
        Discounts=("Discount Amount", "sum"),
        Net_Sales=("Net Sales", "sum"),
        COGS=("COGS", "sum"),
        Gross_Profit=("Gross Profit", "sum"),
        Budget_Net_Sales=("Budget Net Sales", "sum"),
        Budget_Gross_Profit=("Budget Gross Profit", "sum")
    ).reset_index()
    x["Sales_Variance"] = x["Net_Sales"] - x["Budget_Net_Sales"]
    x["Sales_Variance_%"] = div(x["Sales_Variance"], x["Budget_Net_Sales"])
    x["Gross_Profit_%"] = div(x["Gross_Profit"], x["Net_Sales"])
    x["COGS_Ratio"] = div(x["COGS"], x["Net_Sales"])
    x["Segment_Margin"] = x["Gross_Profit_%"]
    x["Profit_Variance"] = x["Gross_Profit"] - x["Budget_Gross_Profit"]
    return x


def bar_chart(data, x, y, title, filename):
    if data.empty:
        return
    plt.figure(figsize=(11, 6))
    sns.barplot(data=data, x=x, y=y)
    plt.title(title)
    plt.xticks(rotation=25, ha="right")
    plt.tight_layout()
    plt.savefig(os.path.join(CHARTS, filename), dpi=250)
    plt.close()


print("1. Downloading dataset...")
if not os.path.exists(DATA_FILE):
    try:
        urllib.request.urlretrieve(DATA_URL, DATA_FILE)
    except Exception as exc:
        raise SystemExit(
            f"Download failed: {exc}. Download the Excel file manually from "
            f"{DATA_URL} and save it beside this script as {DATA_FILE}."
        )

print("2. Loading data...")
df = pd.read_excel(DATA_FILE)
df.columns = [str(c).strip() for c in df.columns]

sales_col = col(df, ["Sales", "Gross Sales", "GrossSales"])
cogs_col = col(df, ["COGS", "Cost of Goods Sold", "Cost"])
discount_col = col(df, ["Discounts", "Discount"], required=False)
segment_col = col(df, ["Segment", "Customer Segment"], required=False)
product_col = col(df, ["Product", "Product Name", "Product Line"], required=False)
geo_col = col(df, ["Country", "Geography", "Region"], required=False)
date_col = col(df, ["Date", "Order Date"], required=False)
year_col = col(df, ["Year"], required=False)
month_col = col(df, ["Month Name", "Month"], required=False)
units_col = col(df, ["Units Sold", "Units"], required=False)

df["Gross Sales"] = num(df[sales_col])
df["COGS"] = num(df[cogs_col])

if discount_col:
    d = num(df[discount_col])
    if d.max() <= 1:
        df["Discount Rate"] = d.clip(lower=0)
        df["Discount Amount"] = df["Gross Sales"] * df["Discount Rate"]
    else:
        df["Discount Amount"] = d.clip(lower=0)
        df["Discount Rate"] = div(df["Discount Amount"], df["Gross Sales"])
else:
    df["Discount Rate"] = 0.0
    df["Discount Amount"] = 0.0

df["Net Sales"] = df["Gross Sales"] - df["Discount Amount"]
df["Gross Profit"] = df["Net Sales"] - df["COGS"]
df["Gross Profit %"] = div(df["Gross Profit"], df["Net Sales"])
df["COGS Ratio"] = div(df["COGS"], df["Net Sales"])
df["Segment"] = df[segment_col].astype(str) if segment_col else "All Segments"
df["Product Line"] = df[product_col].astype(str) if product_col else "All Products"
df["Geography"] = df[geo_col].astype(str) if geo_col else "All Geography"
df["Units Sold"] = num(df[units_col]) if units_col else 0

if date_col:
    df["Date"] = pd.to_datetime(df[date_col], errors="coerce")
elif year_col and month_col:
    df["Date"] = pd.to_datetime(
        df[year_col].astype(str) + "-" + df[month_col].astype(str) + "-01",
        errors="coerce"
    )
else:
    df["Date"] = pd.NaT
df["Year-Month"] = df["Date"].dt.to_period("M").astype(str)

print("3. Creating illustrative budgets and variances...")
df["Budget Gross Sales"] = df["Gross Sales"] * (1 + BUDGET_SALES_GROWTH)
df["Budget Discount Amount"] = df["Budget Gross Sales"] * BUDGET_DISCOUNT_RATE
df["Budget Net Sales"] = df["Budget Gross Sales"] - df["Budget Discount Amount"]
df["Budget COGS"] = df["Budget Net Sales"] * BUDGET_COGS_RATE
df["Budget Gross Profit"] = df["Budget Net Sales"] - df["Budget COGS"]
df["Sales Variance"] = df["Net Sales"] - df["Budget Net Sales"]
df["Sales Variance %"] = div(df["Sales Variance"], df["Budget Net Sales"])
df["COGS Variance"] = df["COGS"] - df["Budget COGS"]
df["Profit Variance"] = df["Gross Profit"] - df["Budget Gross Profit"]
df["Profit Variance %"] = div(df["Profit Variance"], df["Budget Gross Profit"])

print("4. Calculating KPI summary...")
gross_sales = df["Gross Sales"].sum()
discounts = df["Discount Amount"].sum()
net_sales = df["Net Sales"].sum()
cogs = df["COGS"].sum()
gross_profit = df["Gross Profit"].sum()
budget_net = df["Budget Net Sales"].sum()
budget_profit = df["Budget Gross Profit"].sum()

kpi = pd.DataFrame({
    "KPI": ["Gross Sales", "Discounts", "Net Sales", "COGS", "Gross Profit",
            "Gross Profit %", "COGS Ratio", "Budget Net Sales", "Sales Variance",
            "Sales Variance %", "Budget Gross Profit", "Profit Variance",
            "Profit Variance %"],
    "Value": [gross_sales, discounts, net_sales, cogs, gross_profit,
              gross_profit / net_sales if net_sales else 0,
              cogs / net_sales if net_sales else 0, budget_net,
              net_sales - budget_net,
              (net_sales - budget_net) / budget_net if budget_net else 0,
              budget_profit, gross_profit - budget_profit,
              (gross_profit - budget_profit) / budget_profit if budget_profit else 0]
})

print("5. Segment, product and geography analysis...")
segment = dimension_report(df, "Segment")
product = dimension_report(df, "Product Line")
geography = dimension_report(df, "Geography")

if df["Date"].notna().any():
    monthly = df.dropna(subset=["Date"]).groupby("Year-Month").agg(
        Gross_Sales=("Gross Sales", "sum"),
        Discounts=("Discount Amount", "sum"),
        Net_Sales=("Net Sales", "sum"),
        COGS=("COGS", "sum"),
        Gross_Profit=("Gross Profit", "sum"),
        Budget_Net_Sales=("Budget Net Sales", "sum"),
        Budget_Gross_Profit=("Budget Gross Profit", "sum")
    ).reset_index()
    monthly["Sales_Variance"] = monthly["Net_Sales"] - monthly["Budget_Net_Sales"]
else:
    monthly = pd.DataFrame()

print("6. Scenario forecasting grid...")
scenario_rows = []
for growth in [-0.10, -0.05, 0, 0.05, 0.10, 0.15, 0.20]:
    for cogs_change in [-0.05, 0, 0.05, 0.10]:
        forecast_sales = net_sales * (1 + growth)
        base_rate = cogs / net_sales if net_sales else 0
        forecast_cogs = forecast_sales * max(0, base_rate + cogs_change)
        forecast_profit = forecast_sales - forecast_cogs
        scenario_rows.append({
            "Sales Growth %": growth,
            "COGS Rate Change": cogs_change,
            "Forecast Net Sales": forecast_sales,
            "Forecast COGS": forecast_cogs,
            "Forecast Gross Profit": forecast_profit,
            "Forecast Gross Profit %": forecast_profit / forecast_sales if forecast_sales else 0
        })
scenario = pd.DataFrame(scenario_rows)

print("7. Waterfall and supporting charts...")
labels = ["Gross Sales", "Discounts", "Net Sales", "COGS", "Gross Profit"]
values = [gross_sales, -discounts, net_sales, -cogs, gross_profit]
fig = go.Figure(go.Waterfall(
    orientation="v",
    measure=["absolute", "relative", "total", "relative", "total"],
    x=labels, y=values, connector={"line": {"width": 1}}
))
fig.update_layout(title="Financial Waterfall: Gross Sales to Gross Profit")
fig.write_html(os.path.join(OUT, "interactive_financial_dashboard.html"))

plt.figure(figsize=(10, 6))
plt.bar(labels, values)
plt.title("Financial Bridge: Gross Sales to Gross Profit")
plt.ylabel("Amount")
plt.xticks(rotation=20)
plt.tight_layout()
plt.savefig(os.path.join(CHARTS, "financial_waterfall.png"), dpi=250)
plt.close()

bar_chart(segment, "Segment", "Sales_Variance", "Net Sales Variance by Segment", "variance_segment.png")
bar_chart(product, "Product Line", "Sales_Variance", "Net Sales Variance by Product", "variance_product.png")
bar_chart(geography, "Geography", "Sales_Variance", "Net Sales Variance by Geography", "variance_geography.png")

if not monthly.empty:
    plt.figure(figsize=(12, 6))
    plt.plot(monthly["Year-Month"], monthly["Net_Sales"], marker="o", label="Actual")
    plt.plot(monthly["Year-Month"], monthly["Budget_Net_Sales"], marker="o", label="Illustrative Budget")
    plt.title("Monthly Actual vs Budget Net Sales")
    plt.xticks(rotation=45, ha="right")
    plt.legend()
    plt.tight_layout()
    plt.savefig(os.path.join(CHARTS, "monthly_actual_vs_budget.png"), dpi=250)
    plt.close()

pivot = pd.pivot_table(df, values="Gross Profit", index="Segment",
                       columns="Product Line", aggfunc="sum", fill_value=0)
plt.figure(figsize=(12, 6))
sns.heatmap(pivot, annot=True, fmt=",.0f", cmap="YlGnBu")
plt.title("Gross Profit by Segment and Product Line")
plt.tight_layout()
plt.savefig(os.path.join(CHARTS, "segment_product_profit_heatmap.png"), dpi=250)
plt.close()

print("8. Creating DAX and Power BI instructions...")
dax = '''
-- Rename imported table to financial_cleaned
Gross Sales = SUM(financial_cleaned[Gross Sales])
Discounts = SUM(financial_cleaned[Discount Amount])
Net Sales = [Gross Sales] - [Discounts]
COGS = SUM(financial_cleaned[COGS])
Gross Profit = [Net Sales] - [COGS]
Gross Profit % = DIVIDE([Gross Profit], [Net Sales], 0)
COGS Ratio = DIVIDE([COGS], [Net Sales], 0)
Budget Net Sales = SUM(financial_cleaned[Budget Net Sales])
Sales Variance = [Net Sales] - [Budget Net Sales]
Sales Variance % = DIVIDE([Sales Variance], [Budget Net Sales], 0)
Budget Gross Profit = SUM(financial_cleaned[Budget Gross Profit])
Profit Variance = [Gross Profit] - [Budget Gross Profit]
Profit Variance % = DIVIDE([Profit Variance], [Budget Gross Profit], 0)
Segment Margin = DIVIDE([Gross Profit], [Net Sales], 0)

-- Create What-if parameters in Power BI:
-- Sales Growth: -20% to 30%, increment 1%, default 5%
-- COGS Rate Change: -10% to 10%, increment 1%, default 0%

Selected Sales Growth =
SELECTEDVALUE('Sales Growth'[Sales Growth], 0.05)

Selected COGS Change =
SELECTEDVALUE('COGS Rate Change'[COGS Rate Change], 0)

Scenario Net Sales = [Net Sales] * (1 + [Selected Sales Growth])
Scenario COGS = [Scenario Net Sales] * ([COGS Ratio] + [Selected COGS Change])
Scenario Gross Profit = [Scenario Net Sales] - [Scenario COGS]
Scenario Gross Profit % = DIVIDE([Scenario Gross Profit], [Scenario Net Sales], 0)
'''
with open(os.path.join(OUT, "PowerBI_DAX_Measures.txt"), "w", encoding="utf-8") as f:
    f.write(dax)

guide = '''
POWER BI DASHBOARD GUIDE
1. Open Power BI Desktop > Get Data > Text/CSV; import financial_cleaned.csv.
2. Rename the table financial_cleaned.
3. Create measures from PowerBI_DAX_Measures.txt.
4. KPI cards: Gross Sales, Discounts, Net Sales, COGS, Gross Profit,
   Gross Profit %, COGS Ratio and Sales Variance.
5. Matrix: Geography rows, Product Line columns; values Net Sales,
   Gross Profit, Gross Profit %, Sales Variance.
6. Clustered bar charts: Actual Net Sales vs Budget Net Sales by Segment,
   Product Line and Geography.
7. Waterfall stages: Gross Sales, Discounts, Net Sales, COGS, Gross Profit.
8. Slicers: Year, Segment, Geography and Product Line.
9. Create What-if parameters for Sales Growth and COGS Rate Change.
   Add their slicers and scenario KPI cards.

DATA LIMITATIONS
The budget fields in this project are illustrative, not approved budgets.
Replace them with real budget targets for genuine variance analysis.
If the source file lacks cost-center detail, add a separate cost-center
actual/budget table and relate it in the Power BI model.
The available hierarchy is Gross Sales - Discounts = Net Sales - COGS
= Gross Profit. Operating expenses are needed for operating profit.
'''
with open(os.path.join(OUT, "PowerBI_Model_Guide.txt"), "w", encoding="utf-8") as f:
    f.write(guide)

insights = [
    f"Gross Sales: {gross_sales:,.2f}",
    f"Discounts: {discounts:,.2f}",
    f"Net Sales: {net_sales:,.2f}",
    f"COGS: {cogs:,.2f}",
    f"Gross Profit: {gross_profit:,.2f}",
    f"Gross Profit %: {(gross_profit / net_sales * 100 if net_sales else 0):.2f}%",
    f"COGS Ratio: {(cogs / net_sales * 100 if net_sales else 0):.2f}%"
]
recommendations = pd.DataFrame({
    "Area": ["Discount management", "Manufacturing cost control",
             "Geographic performance", "Product portfolio",
             "Budget governance", "Scenario planning"],
    "Recommendation": [
        "Review discounts by segment and product to protect net sales and margin.",
        "Investigate supplier costs, scrap, labor, overhead and production efficiency.",
        "Compare regional sales and margins; focus on profitable growth.",
        "Prioritize products with strong margins and review weak performers.",
        "Replace illustrative assumptions with approved budgets by period, region, product and cost center.",
        "Stress-test profit using sales-growth and COGS-rate scenarios."
    ]
})

df.to_csv(os.path.join(OUT, "financial_cleaned.csv"), index=False)
with pd.ExcelWriter(os.path.join(OUT, "Financial_KPI_Analysis.xlsx"),
                    engine="openpyxl") as writer:
    kpi.to_excel(writer, sheet_name="KPI Summary", index=False)
    segment.to_excel(writer, sheet_name="Segment Variance", index=False)
    product.to_excel(writer, sheet_name="Product Variance", index=False)
    geography.to_excel(writer, sheet_name="Geography Variance", index=False)
    monthly.to_excel(writer, sheet_name="Monthly Variance", index=False)
    scenario.to_excel(writer, sheet_name="Scenario Model", index=False)
    recommendations.to_excel(writer, sheet_name="Recommendations", index=False)
    pd.DataFrame({"Insights": insights}).to_excel(writer, sheet_name="Insights", index=False)
    df.to_excel(writer, sheet_name="Cleaned Data", index=False)

with open(os.path.join(OUT, "Executive_Summary.txt"), "w", encoding="utf-8") as f:
    f.write("FINANCIAL KPI ANALYSIS\\n\\n" + "\\n".join(insights))
    f.write("\\n\\nBudget values are illustrative assumptions, not approved targets.\\n")

print("9. PROJECT COMPLETE")
print("Output folder:", os.path.abspath(OUT))
print("Includes Excel report, cleaned CSV, DAX measures, Power BI guide,")
print("executive summary, interactive waterfall HTML and PNG charts.")
print("Import financial_cleaned.csv into Power BI Desktop and save your .pbix.")
