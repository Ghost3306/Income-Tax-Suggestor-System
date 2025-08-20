import pandas as pd

# Income tax calculation function (new regime FY 2023-24)
def calculate_income_tax(income):
    tax = 0
    if income <= 300000:
        tax = 0
    elif income <= 600000:
        tax = (income - 300000) * 0.05
    elif income <= 900000:
        tax = (300000 * 0.05) + (income - 600000) * 0.10
    elif income <= 1200000:
        tax = (300000 * 0.05) + (300000 * 0.10) + (income - 900000) * 0.15
    elif income <= 1500000:
        tax = (300000 * 0.05) + (300000 * 0.10) + (300000 * 0.15) + (income - 1200000) * 0.20
    else:
        tax = (300000 * 0.05) + (300000 * 0.10) + (300000 * 0.15) + (300000 * 0.20) + (income - 1500000) * 0.30

    # Add 4% cess
    tax = tax + (tax * 0.04)
    return round(tax)

# Load Excel file
df = pd.read_excel("SurveyRes.xlsx")

# Drop unwanted columns
df_filtered = df.drop(columns=[
    "Timestamp",
    "City",
    "Email Address",
    "Mobile Number",
    "Employer Type",
    "Type of Income",
    "How much Income Tax you paid last year ? ",
    "If Others ( Mentioned Amount )",
    "Number of insurance you have?",
    "Do you file tax every year?",
    "Preferred method of filing ",
    "Allow your data to be used for personalized tax analysis?"
], errors="ignore")

# Fill blank/null values with 0
df_filtered = df_filtered.fillna(0)

# Convert 'Annual Gross Income' into Rupees
col = "Annual Gross Income ( in ₹ Lakhs Per Annum )"
if col in df_filtered.columns:
    df_filtered[col] = pd.to_numeric(df_filtered[col], errors="coerce").fillna(0)
    df_filtered[col] = df_filtered[col].apply(
        lambda x: int(x * 100000) if x < 1000 else int(x)
    )

# Create a NEW calculated tax column
df_filtered["Calculated Income Tax"] = df_filtered[col].apply(calculate_income_tax)


# Save to Excel
df_filtered.to_excel("SurveyRes_Filtered.xlsx", index=False, engine="openpyxl")

print("Filtered data saved to SurveyRes_Filtered.xlsx")
