
import requests
import json

def fetch_stats(position):
    url = "https://lscluster.hockeytech.com/feed/index.php"
    params = {
        "feed": "statviewfeed",
        "view": "players",
        "season": "8",
        "team": "all",
        "position": position, # "skaters" or "goalies"
        "rookie": "0",
        "highlight": "0",
        "order_direction": "desc",
        "order_by": "points", # or save_percentage for goalies
        "limit": "1000",
        "start": "0",
        "end": "all",
        "lang": "en",
        "client_code": "pwhl",
        "key": "446521baf8c38984" 
    }
    
    try:
        response = requests.get(url, params=params)
        response.raise_for_status()
        # The response is often JSON wrapped in a callback like 'jsonCallback(...)'.
        # But 'statviewfeed' usually returns JSON directly if headers are right or just JSON.
        # Let's inspect the content type or first few chars.
        content = response.text
        if content.startswith("("):
             # Remove wrapping parens if any (though usually it's plain json or jsonp)
             content = content.strip("()")
        
        # Sometimes it returns a list directly or an object
        try:
             # Try to decode manually if response.json() fails or just use it
             # It seems response.json() failed, so let's see.
             # Note: response.text might be empty if requests failed silently?
             # But the output showed content.
             import json
             data = json.loads(content)
             print(f"Successfully fetched {position} stats.")
             # Inspect structure
             if isinstance(data, list) and len(data) > 0:
                 section = data[0].get('sections', [{}])[0]
                 rows = section.get('data', [])
                 print(f"Found {len(rows)} players in the first section.")
                 if len(rows) > 0:
                     print("Sample player keys:", rows[0].keys())
                     print("Sample player data:", rows[0])
             return data
        except json.JSONDecodeError as e:
            print(f"Failed to decode JSON for {position}. Error: {e}")
            print(f"First 500 chars: {content[:500]}")
            return None

    except Exception as e:
        print(f"Error fetching {position}: {e}")
        return None

print("Fetching Skaters...")
skaters = fetch_stats("skaters")

#print("\nFetching Goalies...")
#goalies = fetch_stats("goalies")
