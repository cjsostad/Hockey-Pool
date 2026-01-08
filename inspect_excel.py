
import pandas as pd

try:
    df = pd.read_excel('all_players.xlsx')
    print("Columns:", df.columns.tolist())
    print("\nFirst 5 rows (Player, Goals, Assists):")
    print(df[['Player ', 'Goals', 'Assists']].head())
except Exception as e:
    print(f"Error reading file: {e}")
