
import pandas as pd

try:
    with pd.ExcelFile('teams.xlsx') as xls:
        if 'AutoTeamSummaries' in xls.sheet_names:
            print("--- Checking AutoTeamSummaries ---")
            df = pd.read_excel(xls, sheet_name='AutoTeamSummaries')
            # Print first 15 rows to see if values are populated
            print(df.head(15))
        else:
            print("AutoTeamSummaries sheet not found!")

except Exception as e:
    print(f"Error reading file: {e}")
