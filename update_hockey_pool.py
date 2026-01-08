
import pandas as pd
import requests
import json
import shutil
import os

# Configuration
API_URL = "https://lscluster.hockeytech.com/feed/index.php"
CLIENT_CODE = "pwhl"
ACCESS_KEY = "446521baf8c38984"
SEASON_ID = "8" # Current season
# EXCEL_FILE = 'all_players.xlsx'
EXCEL_FILE = 'teams_auto_calculated.xlsx'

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
            data = response.json()
            
        stats_map = {}
        
        if isinstance(data, list) and len(data) > 0:
            sections = data[0].get('sections', [])
            for section in sections:
                rows = section.get('data', [])
                for entry in rows:
                    row_data = entry.get('row', {})
                    name = row_data.get('name', '').strip()
                    if name:
                        stats_map[name.lower()] = row_data
                        
        print(f"Loaded {len(stats_map)} {position}.")
        return stats_map

    except Exception as e:
        print(f"Error fetching {position}: {e}")
        return {}

def update_sheet(df, skaters_stats, goalies_stats, sheet_name):
    print(f"  Updating sheet: {sheet_name}...")
    updated_count = 0
    
    # helper to clean column access
    def set_val(index, col_name, value):
        # Case insensitive column matching
        target_col = None
        for c in df.columns:
            if str(c).strip().lower() == col_name.strip().lower():
                target_col = c
                break
        
        if target_col:
            df.at[index, target_col] = value
        else:
            # print(f"    Warning: Column '{col_name}' not found in {sheet_name}.")
            pass

    missing_players = []
    
    for index, row in df.iterrows():
        # Find Player Column
        player_name_raw = None
        for c in df.columns:
            if 'player' in str(c).lower():
                player_name_raw = row[c]
                break
        
        if pd.isna(player_name_raw):
             continue

        player_name = str(player_name_raw).strip()
        # Basic normalization for matching
        player_key = player_name.lower()
        
        stats = None
        is_goalie = False
        
        if player_key in skaters_stats:
            stats = skaters_stats[player_key]
        elif player_key in goalies_stats:
            stats = goalies_stats[player_key]
            is_goalie = True
        
        # Fallback: Try decoding/encoding or removing accents if direct match failed?
        if not stats:
             # Try simple accent removal or fuzzy check if needed. 
             # For now, let's just log it.
             pass
            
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
                    shots = int(stats.get('shots', 0)) 
                    pim = int(stats.get('penalty_minutes', 0))

                    set_val(index, 'Goals', goals)
                    set_val(index, 'Assists', assists)
                    set_val(index, 'Powerplay Points', pp_points) 
                    set_val(index, 'Hits', hits)
                    set_val(index, 'Shots on Goal', shots)
                    set_val(index, 'Penalty Minutes', pim)
                else:
                    # Goalie Stats
                    svp = float(stats.get('save_percentage', 0.0))
                    gaa = float(stats.get('goals_against_average', 0.0))
                    
                    set_val(index, 'Save %', svp)
                    set_val(index, 'Goals Against Average', gaa)
                
                updated_count += 1
            except ValueError as e:
                print(f"Error parsing stats for {player_name}: {e}")
                missing_players.append(f"{player_name} (Error parsing stats)")
        else:
             missing_players.append(f"{player_name} (Not found in API)")

    print(f"  Updated {updated_count} players in {sheet_name}.")
    if missing_players:
        print(f"  Warning: {len(missing_players)} players were NOT updated in {sheet_name}:")
        for p in missing_players:
            print(f"    - {p}")
            
    return df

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
        # Read all sheets into memory
        sheets_data = {}
        with pd.ExcelFile(EXCEL_FILE) as xls:
            all_sheet_names = xls.sheet_names
            for sheet_name in all_sheet_names:
                print(f"Reading sheet: {sheet_name}")
                sheets_data[sheet_name] = pd.read_excel(xls, sheet_name=sheet_name)
    except Exception as e:
        print(f"Error reading file: {e}")
        return

    # 3. Update Data in Memory
    updated_sheets = {}
    
    # Storage for totals: { 'Sheet (Stafford)': { 'Goals': 10, ... } }
    sheet_totals = {}
    
    for sheet_name, df in sheets_data.items():
        if sheet_name == 'AutoTeamSummaries' or sheet_name.strip() == 'Team Summaries':
            # Don't update player stats in the summary sheets
            updated_sheets[sheet_name] = df
            continue
            
        try:
            df_updated = update_sheet(df, skaters_stats, goalies_stats, sheet_name)
            updated_sheets[sheet_name] = df_updated
            
            # Calculate Totals
            totals = {}
            cols_to_sum = ['Goals', 'Assists', 'Powerplay Points', 'Hits', 'Shots on Goal', 'Penalty Minutes', 'Save %', 'Goals Against Average']
            
            for col in cols_to_sum:
                # Find matching col in df
                target_col = None
                for c in df_updated.columns:
                    if str(c).strip().lower() == col.strip().lower():
                        target_col = c
                        break
                
                if target_col:
                    # Sum, treating parts as numeric, coercing errors to 0
                    totals[col] = pd.to_numeric(df_updated[target_col], errors='coerce').sum()
                else:
                    totals[col] = 0
            
            sheet_totals[sheet_name] = totals
            
        except Exception as e:
            print(f"Error updating sheet {sheet_name}: {e}")
            updated_sheets[sheet_name] = df 

    # 4. Update AutoTeamSummaries
    if 'AutoTeamSummaries' in updated_sheets:
        print("Updating AutoTeamSummaries...")
        summary_df = updated_sheets['AutoTeamSummaries']
        
   
        
        # Let's find the header row index
        header_row_idx = None
        for i, row in summary_df.iterrows():
            # Check for "Team Name"
            if row.astype(str).str.contains("Team Name", case=False).any():
                header_row_idx = i
                break
        
        if header_row_idx is not None:
             # Create a new df using this row as header
             new_header = summary_df.iloc[header_row_idx]
             # Clean header: remove nan, strip
             new_header = [str(val).strip() if pd.notna(val) else f"Unnamed_{j}" for j, val in enumerate(new_header)]
             
             # Slice data
             data_df = summary_df.iloc[header_row_idx + 1:].copy()
             data_df.columns = new_header
             
             # iterate rows and update

             
             # Map column name to column index (integer)
             col_map = {}
             for j, col_name in enumerate(summary_df.iloc[header_row_idx]):
                 if pd.isna(col_name): continue
                 col_map[str(col_name).strip()] = j
                 
             for idx, row in summary_df.iloc[header_row_idx + 1:].iterrows():
                 team_name = row.iloc[col_map.get('Team Name', 0)] # Default to col 0
                 if pd.isna(team_name) or str(team_name).strip() == 'RANKING': continue
                 team_name = str(team_name).strip()
                 

                 
                 # Find matching sheet
                 matched_sheet = None
                 for s_name in sheet_totals.keys():
                     if team_name.lower() in s_name.lower():
                         matched_sheet = s_name
                         break
                 
                 if matched_sheet:
                     totals = sheet_totals[matched_sheet]
                     # print(f"  Matched Summary '{team_name}' to Sheet '{matched_sheet}'")
                     
                     for col, val in totals.items():
                         # Find col index
                         c_idx = col_map.get(col)
                         if c_idx is not None:
                             summary_df.iat[idx, c_idx] = val
                         else:
                             # Try fuzzy match
                             for map_col, map_idx in col_map.items():
                                 if col.lower() in map_col.lower():
                                      summary_df.iat[idx, map_idx] = val
                                      break
        
        # --- RANKING ---
        print("Calculating Rankings...")
        # 1. Identify where Ranking table starts. 

        ranking_header_idx = None
        for i, row in summary_df.iterrows():
            if row.astype(str).str.contains("RANKING", case=False).any():
                # Ranking header (Team Name, Goals, etc) usually follows RANKING label row
                # Looking at output: Row 14 is "RANKING", Row 15 is "Team Name...".
                ranking_header_idx = i + 1
                break
        
        if ranking_header_idx is not None:
             # Map ranking columns
             rank_col_map = {}
             for j, col_name in enumerate(summary_df.iloc[ranking_header_idx]):
                 if pd.isna(col_name): continue
                 rank_col_map[str(col_name).strip()] = j
                 
             # Extract stats for ranking
            
             # Create a DF from sheet_totals
             # { 'SheetName': {'Goals': 10, ...} }
             stats_df = pd.DataFrame.from_dict(sheet_totals, orient='index')
             
             # We need to map 'SheetName' to 'TeamName' as used in the Summary Sheet
             # Reverse match: Summary Team Name -> Sheet Name
             # Create a mapping TeamName -> SheetName
             summary_team_to_sheet = {}
             # Iterate summary team names from the Top Table
             for idx, row in summary_df.iloc[header_row_idx + 1:ranking_header_idx-1].iterrows():
                 team_name = row.iloc[col_map.get('Team Name', 0)]
                 if pd.isna(team_name): continue
                 team_name = str(team_name).strip()
                 
                 for s_name in sheet_totals.keys():
                     if team_name.lower() in s_name.lower():
                         summary_team_to_sheet[team_name] = s_name
                         break
             
             # Calculate Ranks
             ranks = {} # { TeamName: { Col: Rank } }
             
             # Columns to rank
             cols_to_rank = ['Goals', 'Assists', 'Powerplay Points', 'Hits', 'Shots on Goal', 'Penalty Minutes', 'Save %', 'Goals Against Average']
             
             # Prepare valid data for all teams in summary
             # Create DataFrame specifically for teams listed in summary
             params_data = []
             teams_list = list(summary_team_to_sheet.keys())
             
             for team in teams_list:
                 sheet = summary_team_to_sheet[team]
                 row_data = sheet_totals.get(sheet, {})
                 row_data['Team Name'] = team
                 params_data.append(row_data)
                 
             rank_calc_df = pd.DataFrame(params_data)
             
             if not rank_calc_df.empty:
                 for col in cols_to_rank:
                     # Identify actual column name in our totals dict keys (which are clean)
                     # They match cols_to_rank exactly from previous step
                     if col not in rank_calc_df.columns:
                         continue
                     
                     ascending = False # Default Descending (High is good)
                     if 'Goals Against Average' in col:
                         ascending = True # Low is good
                     
                     # Rank
                     # method='min' means ties get same rank (e.g. 1, 2, 2, 4) or 'dense' (1, 2, 2, 3)?
                     # Standard sports is min usually (1, 2, 2, 4). Let's use min.
                     rank_calc_df[f'{col}_Rank'] = rank_calc_df[col].rank(ascending=ascending, method='min')
                 
                 # Write Ranks back to Summary DataFrame
                 # Iterate Ranking Table Rows
                 for idx, row in summary_df.iloc[ranking_header_idx + 1:].iterrows():
                     team_name = row.iloc[rank_col_map.get('Team Name', 0)]
                     if pd.isna(team_name): continue
                     team_name = str(team_name).strip()
                     
                     if team_name in summary_team_to_sheet:
                         # Get ranks for this team
                         team_ranks = rank_calc_df[rank_calc_df['Team Name'] == team_name]
                         if not team_ranks.empty:
                             for col in cols_to_rank:
                                 rank_val = team_ranks[f'{col}_Rank'].values[0]
                                 
                                 # Find col index in ranking table
                                 c_idx = rank_col_map.get(col)
                                 
                                 if c_idx is not None:
                                     summary_df.iat[idx, c_idx] = rank_val
                                 else:
                                      # Fuzzy match
                                      for map_col, map_idx in rank_col_map.items():
                                         if col.lower() in map_col.lower():
                                              summary_df.iat[idx, map_idx] = rank_val
                                              break
        else:
             print("Could not find 'RANKING' header in AutoTeamSummaries.")
             
        updated_sheets['AutoTeamSummaries'] = summary_df

    # 5. Save All to File
    print(f"Saving to {EXCEL_FILE}...")
    try:
        with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl', mode='w') as writer:
            for sheet_name, df in updated_sheets.items():
                df.to_excel(writer, sheet_name=sheet_name, index=False)
        print("Done! All sheets updated.")
    except PermissionError:
        print(f"Error: Could not save to {EXCEL_FILE}. Is it open?")
    except Exception as e:
        print(f"Error saving file: {e}")

if __name__ == "__main__":
    update_spreadsheet()