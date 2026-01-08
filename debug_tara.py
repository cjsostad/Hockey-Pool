
import pandas as pd

try:
    xls = pd.ExcelFile('teams.xlsx')
    
    # Check Tara
    sheets_to_check = ['(Tara)']
    
    for sheet in sheets_to_check:
        if sheet in xls.sheet_names:
            print(f"\n--- Checking Sheet: {sheet} ---")
            df = pd.read_excel(xls, sheet_name=sheet)
            # Print columns
            print("Columns:", df.columns.tolist())
            # Print first few rows with Name, Goals, Points
            # Find relevant cols
            cols = ['Player ', 'Goals', 'Assists', 'Powerplay Points ', 'Hits ']
            # Adjust if columns differ
            actual_cols = []
            for c in cols:
                for dc in df.columns:
                    if c.strip() == dc.strip():
                        actual_cols.append(dc)
                        break
            
            print(df[actual_cols].head().to_string(index=False))
            
            # Debug sum
            print("Summing Goals:")
            print(pd.to_numeric(df['Goals'], errors='coerce').sum())
        else:
            print(f"Sheet {sheet} not found.")

except Exception as e:
    print(f"Error reading file: {e}")
