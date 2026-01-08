
import pandas as pd

try:
    with pd.ExcelFile('teams.xlsx') as xls:
        df = pd.read_excel(xls, sheet_name='AutoTeamSummaries', header=None)
        print("AutoTeamSummaries content (first 30 rows):")
        print(df.head(30))
except Exception as e:
    print(f"Error reading file: {e}")
