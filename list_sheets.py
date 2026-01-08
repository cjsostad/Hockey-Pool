
import pandas as pd

try:
    with pd.ExcelFile('teams.xlsx') as xls:
        print("Sheets:", xls.sheet_names)
except Exception as e:
    print(f"Error reading file: {e}")
