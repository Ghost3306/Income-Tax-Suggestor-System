import pandas as pd

# Load Excel file
df = pd.read_excel("FinanceResponse.xlsx")

# Print row by row with cells
for index, row in df.iterrows():
    print(f"Row {index+1}: ", end="")
    for col in df.columns:
        print(f"{col}={row[col]}  ", end="")
    print()  # new line after each row
    print()
