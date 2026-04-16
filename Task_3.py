
# TASK 3: MARKETING FUNNEL & CONVERSION PERFORMANCE ANALYSIS

# Import Libraries
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns

# Set visualization style
sns.set_style("whitegrid")

# STEP 1: FILE PATH

file_path = r"C:\Desktop\data analysis\marketing_campaign.xlsx"

# STEP 2: LOAD DATA

data = pd.read_excel(file_path, sheet_name="Sheet1")
kpi_sheet = pd.read_excel(file_path, sheet_name="Sheet2", usecols="A:B", nrows=9)

# Load additional pivot tables
sheet4_df = pd.read_excel(
    file_path,
    sheet_name="Sheet4",
    usecols="A:B",
    skiprows=2
)

sheet5_df = pd.read_excel(
    file_path,
    sheet_name="Sheet5",
    usecols="A:F",
    skiprows=2
)

# STEP 3: CLEAN COLUMN NAMES
data.columns = (
    data.columns.str.strip()
    .str.lower()
    .str.replace(" ", "_")
    .str.replace("-", "_")
)

print("\nAvailable Columns in Dataset:")
print(data.columns.tolist())

# STEP 4: IDENTIFY REQUIRED COLUMNS
def find_column(possible_names):
    for name in possible_names:
        if name in data.columns:
            return name
    raise KeyError(f"Column not found. Tried: {possible_names}")

education_col = find_column(["education"])
marital_col = find_column(["marital", "marital_status"])
response_col = find_column(["response"])

cmp1_col = find_column(["acceptedcmp1", "accepted_cmp1"])
cmp2_col = find_column(["acceptedcmp2", "accepted_cmp2"])
cmp3_col = find_column(["acceptedcmp3", "accepted_cmp3"])
cmp4_col = find_column(["acceptedcmp4", "accepted_cmp4"])
cmp5_col = find_column(["acceptedcmp5", "accepted_cmp5"])

campaign_cols = [cmp1_col, cmp2_col, cmp3_col, cmp4_col, cmp5_col]


# STEP 5: DISPLAY KPI SUMMARY FROM SHEET 2
print("\n========== KPI SUMMARY ==========")
for _, row in kpi_sheet.iterrows():
    print(f"{row.iloc[0]}: {row.iloc[1]}")

# STEP 6: RESPONSE DISTRIBUTION

response_counts = data[response_col].value_counts().sort_index()

plt.figure(figsize=(6, 4))
sns.barplot(
    x=response_counts.index.astype(str),
    y=response_counts.values,
    palette=["blue", "orange"]
)
plt.title("Response Distribution")
plt.xlabel("Response (0 = No, 1 = Yes)")
plt.ylabel("Number of Customers")
plt.tight_layout()
plt.show()

# STEP 7: EDUCATION VS RESPONSE

education_response = pd.crosstab(
    data[education_col],
    data[response_col]
)

education_response.plot(
    kind="bar",
    figsize=(10, 6),
    color=["blue", "orange"],
    edgecolor="black"
)
plt.title("Education vs Response")
plt.xlabel("Education Level")
plt.ylabel("Number of Customers")
plt.legend(["Response 0", "Response 1"])
plt.xticks(rotation=45)
plt.tight_layout()
plt.show()


# STEP 8: MARITAL STATUS VS RESPONSE
marital_response = pd.crosstab(
    data[marital_col],
    data[response_col]
)

marital_response.plot(
    kind="bar",
    figsize=(10, 6),
    color=["blue", "orange"],
    edgecolor="black"
)
plt.title("Marital Status vs Response")
plt.xlabel("Marital Status")
plt.ylabel("Number of Customers")
plt.legend(["Response 0", "Response 1"])
plt.xticks(rotation=45)
plt.tight_layout()
plt.show()

# STEP 9: ACCEPTED CAMPAIGNS (CMP1–CMP5)

campaign_totals = data[campaign_cols].sum()

plt.figure(figsize=(8, 5))
plt.bar(
    ["Cmp1", "Cmp2", "Cmp3", "Cmp4", "Cmp5"],
    campaign_totals.values,
    color="darkorange",
    edgecolor="black"
)
plt.title("Accepted Campaigns (Cmp1–Cmp5)")
plt.xlabel("Campaign")
plt.ylabel("Number of Acceptances")
plt.tight_layout()
plt.show()

# STEP 10: CUSTOMER TREND OVER TIME (SHEET 4)

sheet4_df.columns = ["Date", "Customer_Count"]
sheet4_df.dropna(inplace=True)

sheet4_df["Date"] = pd.to_datetime(sheet4_df["Date"], errors="coerce")
sheet4_df["Customer_Count"] = pd.to_numeric(
    sheet4_df["Customer_Count"], errors="coerce"
)

sheet4_df.dropna(inplace=True)
sheet4_df.sort_values("Date", inplace=True)

plt.figure(figsize=(14, 6))
plt.bar(
    sheet4_df["Date"],
    sheet4_df["Customer_Count"],
    color="royalblue",
    edgecolor="black"
)
plt.title("Customer Trend Over Time")
plt.xlabel("Date")
plt.ylabel("Number of Customers")
plt.xticks(rotation=45)
plt.grid(axis="y", linestyle="--", alpha=0.7)
plt.tight_layout()
plt.show()

# STEP 11: CAMPAIGN PERFORMANCE (SHEET 5)

sheet5_df.columns = [
    "NumWebVisitsMonth",
    "AcceptedCmp1",
    "AcceptedCmp2",
    "AcceptedCmp3",
    "AcceptedCmp4",
    "AcceptedCmp5"
]

for col in sheet5_df.columns:
    sheet5_df[col] = pd.to_numeric(sheet5_df[col], errors="coerce")

sheet5_df.fillna(0, inplace=True)

campaign_totals_sheet5 = sheet5_df[
    [
        "AcceptedCmp1",
        "AcceptedCmp2",
        "AcceptedCmp3",
        "AcceptedCmp4",
        "AcceptedCmp5"
    ]
].sum()

plt.figure(figsize=(10, 6))
plt.bar(
    campaign_totals_sheet5.index,
    campaign_totals_sheet5.values,
    color="darkorange",
    edgecolor="black"
)
plt.title("Campaign Performance (AcceptedCmp1–AcceptedCmp5)")
plt.xlabel("Campaign")
plt.ylabel("Total Acceptances")
plt.grid(axis="y", linestyle="--", alpha=0.7)
plt.tight_layout()
plt.show()

# STEP 12: SAVE RESULTS TO EXCEL
output_path = r"C:\Desktop\data analysis\Task3_Final_Output.xlsx"

with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
    kpi_sheet.to_excel(writer, sheet_name="KPI_Summary", index=False)
    response_counts.to_excel(writer, sheet_name="Response_Counts")
    education_response.to_excel(writer, sheet_name="Education_Response")
    marital_response.to_excel(writer, sheet_name="Marital_Response")
    campaign_totals.to_excel(writer, sheet_name="Campaign_Totals")
    sheet4_df.to_excel(writer, sheet_name="Customer_Trend", index=False)
    campaign_totals_sheet5.to_excel(
        writer,
        sheet_name="Campaign_Performance"
    )

print("\nAnalysis completed successfully!")
print(f"Results saved to: {output_path}")
