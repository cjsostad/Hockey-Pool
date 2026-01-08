
import pandas as pd

try:
    with pd.ExcelFile('teams.xlsx') as xls:
        df = pd.read_excel(xls, sheet_name='AutoTeamSummaries', header=None) # Read without header to see row indices
        print("First 15 rows of AutoTeamSummaries:")
        print(df.head(15))
except Exception as e:
    print(f"Error reading file: {e}")
