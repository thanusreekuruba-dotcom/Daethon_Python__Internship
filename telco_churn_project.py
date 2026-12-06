# ============================================================
# IBM TELCO CUSTOMER CHURN ANALYSIS
# Complete project in ONE Python file
# Tools: Python, Pandas, Excel, Plotly, Power BI
# ============================================================

import os
import warnings
import urllib.request

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
import plotly.express as px

warnings.filterwarnings("ignore")

# 1. PROJECT CONFIGURATION
OUTPUT_DIR = "Telco_Churn_Results"
DATA_URL = (
    "https://raw.githubusercontent.com/IBM/"
    "telco-customer-churn-on-icp4d/master/data/"
    "Telco-Customer-Churn.csv"
)
DATA_FILE = "Telco-Customer-Churn.csv"
os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(os.path.join(OUTPUT_DIR, "charts"), exist_ok=True)
sns.set_theme(style="whitegrid")

print("=" * 65)
print("       IBM TELCO CUSTOMER CHURN ANALYSIS PROJECT")
print("=" * 65)

# 2. DOWNLOAD DATASET
print("\nSTEP 1: Downloading dataset...")
if not os.path.exists(DATA_FILE):
    try:
        urllib.request.urlretrieve(DATA_URL, DATA_FILE)
        print("Dataset downloaded successfully.")
    except Exception as error:
        raise SystemExit(
            f"Dataset download failed: {error}\n"
            "Download the CSV manually and place it beside this script."
        )
else:
    print("Dataset already exists. Using the existing CSV file.")

# 3. LOAD DATASET
print("\nSTEP 2: Loading dataset...")
df = pd.read_csv(DATA_FILE)
df.columns = df.columns.str.strip()
print("Dataset shape:", df.shape)
print(df.head())

# 4. DATA CLEANING
print("\nSTEP 3: Cleaning dataset...")
df = df.drop_duplicates().copy()
df["TotalCharges"] = pd.to_numeric(df["TotalCharges"], errors="coerce")
df["TotalCharges_Missing"] = df["TotalCharges"].isna()
# In this dataset, blank TotalCharges values are associated with zero-tenure
# customers. They are filled with zero; the original missingness is retained.
df["TotalCharges"] = df["TotalCharges"].fillna(0)
if "SeniorCitizen" in df.columns:
    df["SeniorCitizen"] = df["SeniorCitizen"].map({0: "No", 1: "Yes"})
df["Churn_Flag"] = df["Churn"].map({"Yes": 1, "No": 0})
df["Retained_Flag"] = 1 - df["Churn_Flag"]

tenure_bins = [0, 12, 24, 36, 48, 60, 72]
tenure_labels = [
    "0-12 Months", "13-24 Months", "25-36 Months",
    "37-48 Months", "49-60 Months", "61-72 Months"
]
df["Tenure_Group"] = pd.cut(
    df["tenure"], bins=tenure_bins, labels=tenure_labels,
    include_lowest=True
)
df["Monthly_Charge_Group"] = pd.cut(
    df["MonthlyCharges"], bins=[0, 35, 60, 90, 120],
    labels=["Low Charges", "Medium Charges", "High Charges", "Very High Charges"],
    include_lowest=True
)

def service_tier(row):
    if row["InternetService"] == "Fiber optic":
        return "Fiber Optic"
    if row["InternetService"] == "DSL":
        return "DSL"
    return "No Internet"

df["Service_Tier"] = df.apply(service_tier, axis=1)
print("Data cleaning completed. Cleaned shape:", df.shape)

# 5. OVERALL CHURN AND RETENTION
print("\nSTEP 4: Overall churn analysis...")
total_customers = len(df)
churned_customers = int(df["Churn_Flag"].sum())
retained_customers = int(df["Retained_Flag"].sum())
churn_rate = churned_customers / total_customers * 100 if total_customers else 0
retention_rate = retained_customers / total_customers * 100 if total_customers else 0
overall_summary = pd.DataFrame({
    "Metric": ["Total Customers", "Churned Customers", "Retained Customers", "Churn Rate (%)", "Retention Rate (%)"],
    "Value": [total_customers, churned_customers, retained_customers, round(churn_rate, 2), round(retention_rate, 2)]
})
print(overall_summary.to_string(index=False))

# 6. TENURE COHORT ANALYSIS
print("\nSTEP 5: Tenure cohort analysis...")
tenure_analysis = (
    df.groupby("Tenure_Group", observed=False)
    .agg(
        Total_Customers=("customerID", "count"),
        Churned_Customers=("Churn_Flag", "sum"),
        Retained_Customers=("Retained_Flag", "sum"),
        Average_Monthly_Charges=("MonthlyCharges", "mean")
    ).reset_index()
)
tenure_analysis["Churn_Rate_Percent"] = (
    tenure_analysis["Churned_Customers"] /
    tenure_analysis["Total_Customers"].replace(0, np.nan) * 100
)
tenure_analysis["Retention_Rate_Percent"] = (
    tenure_analysis["Retained_Customers"] /
    tenure_analysis["Total_Customers"].replace(0, np.nan) * 100
)
tenure_analysis = tenure_analysis.round(2)
print(tenure_analysis.to_string(index=False))

# 7. CONTRACT TYPE ANALYSIS
print("\nSTEP 6: Contract analysis...")
contract_analysis = (
    df.groupby("Contract")
    .agg(Total_Customers=("customerID", "count"), Churned_Customers=("Churn_Flag", "sum"))
    .reset_index()
)
contract_analysis["Churn_Rate_Percent"] = (
    contract_analysis["Churned_Customers"] / contract_analysis["Total_Customers"] * 100
)
contract_analysis = contract_analysis.round(2)
print(contract_analysis.to_string(index=False))

# 8. PAYMENT METHOD ANALYSIS
print("\nSTEP 7: Payment method analysis...")
payment_analysis = (
    df.groupby("PaymentMethod")
    .agg(Total_Customers=("customerID", "count"), Churned_Customers=("Churn_Flag", "sum"))
    .reset_index()
)
payment_analysis["Churn_Rate_Percent"] = (
    payment_analysis["Churned_Customers"] / payment_analysis["Total_Customers"] * 100
)
payment_analysis = payment_analysis.round(2)
print(payment_analysis.to_string(index=False))

# 9. MONTHLY CHARGES ANALYSIS
print("\nSTEP 8: Monthly charges analysis...")
charge_analysis = (
    df.groupby("Monthly_Charge_Group", observed=False)
    .agg(
        Total_Customers=("customerID", "count"),
        Churned_Customers=("Churn_Flag", "sum"),
        Average_Monthly_Charges=("MonthlyCharges", "mean")
    ).reset_index()
)
charge_analysis["Churn_Rate_Percent"] = (
    charge_analysis["Churned_Customers"] /
    charge_analysis["Total_Customers"].replace(0, np.nan) * 100
)
charge_analysis = charge_analysis.round(2)
print(charge_analysis.to_string(index=False))

# 10. SERVICE TIER ANALYSIS
print("\nSTEP 9: Service tier analysis...")
service_analysis = (
    df.groupby("Service_Tier")
    .agg(Total_Customers=("customerID", "count"), Churned_Customers=("Churn_Flag", "sum"))
    .reset_index()
)
service_analysis["Churn_Rate_Percent"] = (
    service_analysis["Churned_Customers"] / service_analysis["Total_Customers"] * 100
)
service_analysis = service_analysis.round(2)
print(service_analysis.to_string(index=False))

# 11. HIGH-RISK CUSTOMER SEGMENTS
print("\nSTEP 10: High-risk segment analysis...")
fiber_no_support = df[(df["InternetService"] == "Fiber optic") & (df["TechSupport"] == "No")].copy()
month_to_month = df[df["Contract"] == "Month-to-month"].copy()
electronic_check = df[df["PaymentMethod"] == "Electronic check"].copy()
combined_high_risk = df[
    (df["Contract"] == "Month-to-month") &
    (df["InternetService"] == "Fiber optic") &
    (df["TechSupport"] == "No") &
    (df["PaymentMethod"] == "Electronic check")
].copy()

def segment_summary(segment_name, data):
    total = len(data)
    churned = int(data["Churn_Flag"].sum())
    rate = churned / total * 100 if total else 0
    return {
        "Segment": segment_name,
        "Total_Customers": total,
        "Churned_Customers": churned,
        "Churn_Rate_Percent": round(rate, 2)
    }

risk_analysis = pd.DataFrame([
    segment_summary("Fiber Optic + No Tech Support", fiber_no_support),
    segment_summary("Month-to-Month Contract", month_to_month),
    segment_summary("Electronic Check Payment", electronic_check),
    segment_summary("Combined High-Risk Segment", combined_high_risk)
])
print(risk_analysis.to_string(index=False))

# 12. CHURN HEATMAP BY CONTRACT AND SERVICE TIER
print("\nSTEP 11: Creating churn heatmap...")
heatmap_data = pd.pivot_table(
    df, values="Churn_Flag", index="Contract", columns="Service_Tier",
    aggfunc="mean", observed=False
) * 100
plt.figure(figsize=(9, 6))
sns.heatmap(heatmap_data, annot=True, fmt=".1f", cmap="Reds", linewidths=0.5)
plt.title("Churn Rate by Contract and Service Tier")
plt.xlabel("Service Tier")
plt.ylabel("Contract Type")
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, "charts", "churn_heatmap.png"), dpi=300)
plt.close()

# 13. CHURN BY CONTRACT CHART
plt.figure(figsize=(9, 5))
sns.barplot(data=contract_analysis, x="Contract", y="Churn_Rate_Percent")
plt.title("Customer Churn Rate by Contract Type")
plt.xlabel("Contract Type")
plt.ylabel("Churn Rate (%)")
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, "charts", "contract_churn.png"), dpi=300)
plt.close()

# 14. CHURN BY PAYMENT METHOD CHART
plt.figure(figsize=(10, 5))
sns.barplot(data=payment_analysis, x="PaymentMethod", y="Churn_Rate_Percent")
plt.title("Churn Rate by Payment Method")
plt.xlabel("Payment Method")
plt.ylabel("Churn Rate (%)")
plt.xticks(rotation=20)
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, "charts", "payment_churn.png"), dpi=300)
plt.close()

# 15. CHURN BY TENURE GROUP CHART
plt.figure(figsize=(10, 5))
sns.barplot(data=tenure_analysis, x="Tenure_Group", y="Churn_Rate_Percent")
plt.title("Churn Rate by Tenure Group")
plt.xlabel("Tenure Group")
plt.ylabel("Churn Rate (%)")
plt.xticks(rotation=25)
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, "charts", "tenure_churn.png"), dpi=300)
plt.close()

# 16. MONTHLY CHARGES VS CHURN
plt.figure(figsize=(9, 5))
sns.boxplot(data=df, x="Churn", y="MonthlyCharges")
plt.title("Monthly Charges vs Customer Churn")
plt.xlabel("Churn")
plt.ylabel("Monthly Charges")
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, "charts", "charges_churn.png"), dpi=300)
plt.close()

# 17. OBSERVED RETENTION PROXY MATRIX
print("\nSTEP 12: Creating retention matrix...")
retention_matrix = pd.pivot_table(
    df, values="Retained_Flag", index="Tenure_Group", columns="Contract",
    aggfunc="mean", observed=False
) * 100
retention_matrix = retention_matrix.round(2)
plt.figure(figsize=(10, 6))
sns.heatmap(retention_matrix, annot=True, fmt=".1f", cmap="YlGn", linewidths=0.5)
plt.title("Observed Retention Rate by Tenure Group and Contract")
plt.xlabel("Contract Type")
plt.ylabel("Tenure Group")
plt.tight_layout()
plt.savefig(os.path.join(OUTPUT_DIR, "charts", "retention_matrix.png"), dpi=300)
plt.close()

# 18. INTERACTIVE PLOTLY CHART
print("\nSTEP 13: Creating interactive chart...")
fig = px.bar(
    contract_analysis, x="Contract", y="Churn_Rate_Percent", color="Contract",
    title="Interactive Customer Churn Analysis",
    labels={"Contract": "Contract Type", "Churn_Rate_Percent": "Churn Rate (%)"},
    text_auto=".2f"
)
fig.write_html(os.path.join(OUTPUT_DIR, "interactive_churn_chart.html"))

# 19. EXECUTIVE BUSINESS INSIGHTS
print("\nSTEP 14: Generating business insights...")
insights = [
    f"Overall customer churn rate is {churn_rate:.2f}%.",
    f"Overall customer retention rate is {retention_rate:.2f}%.",
]
if not contract_analysis.empty:
    row = contract_analysis.loc[contract_analysis["Churn_Rate_Percent"].idxmax()]
    insights.append(f"Highest churn contract group: {row['Contract']} ({row['Churn_Rate_Percent']:.2f}%).")
if not payment_analysis.empty:
    row = payment_analysis.loc[payment_analysis["Churn_Rate_Percent"].idxmax()]
    insights.append(f"Highest churn payment group: {row['PaymentMethod']} ({row['Churn_Rate_Percent']:.2f}%).")
valid_tenure = tenure_analysis.dropna(subset=["Churn_Rate_Percent"])
if not valid_tenure.empty:
    row = valid_tenure.loc[valid_tenure["Churn_Rate_Percent"].idxmax()]
    insights.append(f"Highest churn tenure group: {row['Tenure_Group']} ({row['Churn_Rate_Percent']:.2f}%).")
if not service_analysis.empty:
    row = service_analysis.loc[service_analysis["Churn_Rate_Percent"].idxmax()]
    insights.append(f"Highest churn service tier: {row['Service_Tier']} ({row['Churn_Rate_Percent']:.2f}%).")
if len(combined_high_risk):
    combined_rate = combined_high_risk["Churn_Flag"].mean() * 100
    insights.append(f"Combined high-risk segment: {len(combined_high_risk)} customers; observed churn {combined_rate:.2f}%.")
else:
    insights.append("No customers matched all four combined high-risk conditions.")
for number, insight in enumerate(insights, start=1):
    print(f"{number}. {insight}")

# 20. STRATEGIC RETENTION RECOMMENDATIONS
recommendations = pd.DataFrame({
    "Business Problem": [
        "High churn among short-term contracts",
        "Customers without technical support",
        "Customers using electronic checks",
        "High monthly charges",
        "Early customer churn"
    ],
    "Recommendation": [
        "Offer discounts for one-year and two-year plans.",
        "Provide technical support trials and proactive assistance.",
        "Offer convenient automatic payment options.",
        "Provide personalized bundles and loyalty discounts.",
        "Introduce onboarding calls and first-year engagement campaigns."
    ]
})

# 21. EXPORT CLEANED DATA
print("\nSTEP 15: Exporting cleaned data...")
df.to_csv(os.path.join(OUTPUT_DIR, "cleaned_telco_data.csv"), index=False)

# 22. EXPORT EXCEL WORKBOOK
print("\nSTEP 16: Creating Excel report...")
excel_path = os.path.join(OUTPUT_DIR, "Telco_Churn_Analysis_Report.xlsx")
with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
    overall_summary.to_excel(writer, sheet_name="Overall Summary", index=False)
    tenure_analysis.to_excel(writer, sheet_name="Tenure Analysis", index=False)
    contract_analysis.to_excel(writer, sheet_name="Contract Analysis", index=False)
    payment_analysis.to_excel(writer, sheet_name="Payment Analysis", index=False)
    charge_analysis.to_excel(writer, sheet_name="Monthly Charges", index=False)
    service_analysis.to_excel(writer, sheet_name="Service Analysis", index=False)
    risk_analysis.to_excel(writer, sheet_name="High Risk Segments", index=False)
    retention_matrix.to_excel(writer, sheet_name="Retention Matrix")
    recommendations.to_excel(writer, sheet_name="Recommendations", index=False)
    pd.DataFrame({"Executive Insights": insights}).to_excel(writer, sheet_name="Executive Insights", index=False)
    df.to_excel(writer, sheet_name="Cleaned Dataset", index=False)
print("Excel report created:", excel_path)

# 23. CREATE POWER BI DAX MEASURES FILE
print("\nSTEP 17: Creating Power BI DAX measures...")
dax_measures = '''
POWER BI DAX MEASURES
Table name: cleaned_telco_data

Total Customers =
COUNTROWS(cleaned_telco_data)

Churned Customers =
CALCULATE(
    COUNTROWS(cleaned_telco_data),
    cleaned_telco_data[Churn] = "Yes"
)

Retained Customers =
CALCULATE(
    COUNTROWS(cleaned_telco_data),
    cleaned_telco_data[Churn] = "No"
)

Churn Rate =
DIVIDE([Churned Customers], [Total Customers], 0)

Retention Rate =
DIVIDE([Retained Customers], [Total Customers], 0)

Average Monthly Charges =
AVERAGE(cleaned_telco_data[MonthlyCharges])

Average Tenure =
AVERAGE(cleaned_telco_data[tenure])

Total Revenue =
SUM(cleaned_telco_data[TotalCharges])

Format Churn Rate and Retention Rate as percentages.
'''
with open(os.path.join(OUTPUT_DIR, "PowerBI_DAX_Measures.txt"), "w", encoding="utf-8") as file:
    file.write(dax_measures)

# 24. PROJECT REPORT / METHODOLOGY
readme = f'''IBM TELCO CUSTOMER CHURN ANALYSIS\n=================================\n\nPROJECT OBJECTIVE\nAnalyze customer retention and identify segments associated with higher observed churn.\n\nDATASET SUMMARY\nTotal customers: {total_customers}\nChurned customers: {churned_customers}\nRetained customers: {retained_customers}\nChurn rate: {churn_rate:.2f}%\nRetention rate: {retention_rate:.2f}%\n\nTOOLS\nPython, Pandas, NumPy, Matplotlib, Seaborn, Plotly, Excel and Power BI.\n\nMETHODOLOGY\n1. Download and load dataset.\n2. Remove duplicate records and clean TotalCharges.\n3. Create churn and retention flags.\n4. Group customers by tenure.\n5. Analyze contract types, payment methods and monthly charges.\n6. Analyze service tiers and high-risk segments.\n7. Generate charts and heatmaps.\n8. Export Excel and Power BI files.\n\nEXECUTIVE INSIGHTS\n'''
readme += "\n".join(f"{i}. {item}" for i, item in enumerate(insights, 1))
readme += '''\n\nSTRATEGIC RECOMMENDATIONS\n1. Offer incentives for longer-term contracts.\n2. Improve technical support availability.\n3. Encourage convenient automatic payment methods.\n4. Review pricing and offer relevant service bundles.\n5. Improve early customer onboarding and engagement.\n\nIMPORTANT DATA LIMITATION\nThis dataset is a cross-sectional snapshot with one record per customer, not monthly customer history. Tenure-group retention percentages are observed snapshot comparisons, not true month-by-month cohort survival curves. The churn rate is based on the existing Churn label, not a predicted future churn probability. Genuine cohort curves require longitudinal monthly data; future churn probabilities require a separately trained and validated predictive model.\n\nMISSING VALUE ASSUMPTION\nBlank TotalCharges values are recorded in TotalCharges_Missing and filled with zero. Review this assumption before production use.\n\nPOWER BI\nImport cleaned_telco_data.csv into Power BI Desktop and use PowerBI_DAX_Measures.txt to create measures.\n'''
with open(os.path.join(OUTPUT_DIR, "Project_Report.txt"), "w", encoding="utf-8") as file:
    file.write(readme)

# 25. FINAL OUTPUT
print("\n" + "=" * 65)
print("             PROJECT COMPLETED SUCCESSFULLY")
print("=" * 65)
print("Generated files are available in:", os.path.abspath(OUTPUT_DIR))
print("1. cleaned_telco_data.csv")
print("2. Telco_Churn_Analysis_Report.xlsx")
print("3. PowerBI_DAX_Measures.txt")
print("4. Project_Report.txt")
print("5. interactive_churn_chart.html")
print("6. charts folder containing PNG charts")
print("\nImport cleaned_telco_data.csv into Power BI Desktop.")
print("Note: retention matrix is a snapshot proxy, not a true survival curve.")
