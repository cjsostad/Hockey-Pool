
import pandas as pd
import requests
import json
import shutil
import os

# Configuration
API_URL = "https://lscluster.hockeytech.com/feed/index.php"
CLIENT_CODE = "pwhl"
ACCESS_KEY = "446521baf8c38984" # Found via inspection
SEASON_ID = "8" # Current season
EXCEL_FILE = 'all_players.xlsx'

def fetch_pwhl_stats(position):
    """
    Fetches stats for a given position ('skaters' or 'goalies').
    Returns a dictionary mapping Player Name -> Stats Dictionary.
    """
    params = {
        "feed": "statviewfeed",
        "view": "players",
        "season": SEASON_ID,
        "team": "all",
        "position": position,
        "rookie": "0",
        "highlight": "0",
        "order_direction": "desc",
        "order_by": "points" if position == 'skaters' else "save_percentage",
        "limit": "1000",
        "start": "0",
        "end": "all",
        "lang": "en",
        "client_code": CLIENT_CODE,
        "key": ACCESS_KEY
    }
    
    print(f"Fetching {position} stats...")
    try:
        response = requests.get(API_URL, params=params)
        response.raise_for_status()
        
        # Responses might be pure JSON or need cleaning
        content = response.text
        if content.strip().startswith('(') and content.strip().endswith(')'):
             content = content.strip()[1:-1]
        
        try:
            data = json.loads(content)
        except json.JSONDecodeError:
            # Sometimes simpler endpoints return simple JSON.
            data = response.json()
            
        stats_map = {}
        
        # Parse the nested structure
        # Expected: [{"sections": [{"data": [ { "row": {...} } ] }] }]
        if isinstance(data, list) and len(data) > 0:
            sections = data[0].get('sections', [])
            for section in sections:
                rows = section.get('data', [])
                for entry in rows:
                    row_data = entry.get('row', {})
                    name = row_data.get('name', '').strip()
                    # Normalize name? (e.g. "Jane Doe" vs "Jane Doe ")
                    # Use lower case for key matching to be safe
                    if name:
                        stats_map[name.lower()] = row_data
                        
        print(f"Loaded {len(stats_map)} {position}.")
        return stats_map

    except Exception as e:
        print(f"Error fetching {position}: {e}")
        return {}

def update_spreadsheet():
    # 1. Fetch Stats
    skaters_stats = fetch_pwhl_stats('skaters')
    goalies_stats = fetch_pwhl_stats('goalies')
    
    # 2. Load Excel
    if not os.path.exists(EXCEL_FILE):
        print(f"File {EXCEL_FILE} not found!")
        return

    print(f"Reading {EXCEL_FILE}...")
    try:
        df = pd.read_excel(EXCEL_FILE)
    except PermissionError:
        print(f"Error: Permission denied. Please close {EXCEL_FILE} and try again.")
        return

    # 3. Update Data
    # Column map based on inspection:
    # 'Player ', 'Goals', 'Assists', 'Powerplay Points ', 'Hits ', 'Shots on Goal ', 'Penalty Minutes ', 'Save %', 'Goals Against Average'
    
    # helper to clean column access
    def set_val(index, col_name, value):
        if col_name in df.columns:
            df.at[index, col_name] = value
        else:
            # Try with stripped or spaces
            found = False
            for c in df.columns:
                if c.strip() == col_name.strip():
                    df.at[index, c] = value
                    found = True
                    break
            if not found:
                print(f"Warning: Column '{col_name}' not found.")

    updated_count = 0
    
    for index, row in df.iterrows():
        player_name_raw = row.get('Player ') # Note the space
        # Fallback if specific column access fails
        if pd.isna(player_name_raw):
            # Try finding 'Player' column
            for c in df.columns:
                if 'Player' in c:
                    player_name_raw = row[c]
                    break
        
        if pd.isna(player_name_raw):
             continue

        player_name = str(player_name_raw).strip()
        player_key = player_name.lower()
        
        stats = None
        is_goalie = False
        
        if player_key in skaters_stats:
            stats = skaters_stats[player_key]
        elif player_key in goalies_stats:
            stats = goalies_stats[player_key]
            is_goalie = True
            
        if stats:
            try:
                if not is_goalie:
                    # Skater Stats
                    goals = int(stats.get('goals', 0))
                    assists = int(stats.get('assists', 0))
                    pp_goals = int(stats.get('power_play_goals', 0))
                    pp_assists = int(stats.get('power_play_assists', 0))
                    pp_points = pp_goals + pp_assists
                    hits = int(stats.get('hits', 0))
                    shots = int(stats.get('shots', 0)) # 'shots' matches 'Shots on Goal'
                    pim = int(stats.get('penalty_minutes', 0))

                    set_val(index, 'Goals', goals)
                    set_val(index, 'Assists', assists)
                    set_val(index, 'Powerplay Points ', pp_points)
                    set_val(index, 'Hits ', hits)
                    set_val(index, 'Shots on Goal ', shots)
                    set_val(index, 'Penalty Minutes ', pim)
                else:
                    # Goalie Stats
                    svp = float(stats.get('save_percentage', 0.0))
                    gaa = float(stats.get('goals_against_average', 0.0))
                    
                    set_val(index, 'Save %', svp)
                    set_val(index, 'Goals Against Average', gaa)
                
                updated_count += 1
            except ValueError as e:
                print(f"Error parsing stats for {player_name}: {e}")

        else:
            print(f"Player not found online: {player_name}")

    # 4. Save
    print(f"Updated {updated_count} players.")
    print(f"Saving to {EXCEL_FILE}...")
    try:
        df.to_excel(EXCEL_FILE, index=False)
        print("Done!")
    except PermissionError:
        print(f"Error: Could not save to {EXCEL_FILE}. Is it open?")

if __name__ == "__main__":
    update_spreadsheet()
