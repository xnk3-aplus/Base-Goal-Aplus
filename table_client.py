import os
from dotenv import load_dotenv
import requests
import pandas as pd
import json

load_dotenv()

class TableAPIClient:
    """Client for fetching data from Base Table (ID 81)"""
    
    def __init__(self):
        self.url = "https://table.base.vn/extapi/v1/table/records"
        # Using the tokens established in table.py
        self.TABLE_ACCESS_TOKEN = os.getenv('TABLE_ACCESS_TOKEN')
        
    def get_checkin_scores(self) -> dict:
        """
        Fetch all records and return a mapping of:
        {user_id}_{timestamp} -> next_action_score
        """
        headers = {}
        scores_map = {}
        page_id = 0
        max_pages = 50
        seen_record_ids = set()

        try:
            while page_id <= max_pages:
                payload = {
                    'access_token_v2': self.TABLE_ACCESS_TOKEN,
                    'table_id': 81,
                    'page_id': page_id,
                    'limit': 500
                }
                
                print(f"DEBUG: Fetching Base Table page_id {page_id} (limit 500)...")
                response = requests.post(self.url, headers=headers, data=payload)
                data = response.json()
                records = data.get('data', [])
                
                if not records:
                    if page_id == 0:
                        print("DEBUG: No records found in Base Table.")
                    break

                # Loop detection: Check if all record IDs in this batch have been seen
                current_batch_ids = {str(r.get('id', '')) for r in records if r.get('id')}
                if current_batch_ids and current_batch_ids.issubset(seen_record_ids):
                    print(f"DEBUG: All records on page_id {page_id} already seen. Stopping pagination.")
                    break
                
                seen_record_ids.update(current_batch_ids)

                # Extract vals from each record
                rows = [r.get('vals', {}) for r in records]
                df = pd.DataFrame(rows)
                
                # Check if required columns exist in this page's dataframe
                required_cols = ['f2', 'f7', 'f10']
                available_cols = [col for col in required_cols if col in df.columns]
                
                # If required columns are missing, this might be an empty or malformed page
                if not available_cols:
                    page_id += 1
                    continue

                for _, row in df.iterrows():
                    try:
                        score_val = row.get('f2')
                        timestamp_val = row.get('f7')
                        user_id_val = row.get('f10')
                        
                        if pd.isna(score_val) or pd.isna(timestamp_val) or pd.isna(user_id_val):
                            continue
                            
                        # Clean User ID
                        user_id = str(user_id_val).strip()
                        if not user_id: continue
                        
                        # Clean Timestamp
                        try:
                             # dt is naive (representing local time 2026-...)
                             dt = pd.to_datetime(timestamp_val) - pd.Timedelta(hours=7)
                             timestamp = int(dt.timestamp())
                        except:
                            continue
                            
                        # Clean Score
                        try:
                            score = float(score_val)
                        except:
                            score = 0
                        
                        # Create Key matching goal_test.py expectation
                        key = f"{user_id}_{timestamp}"
                        scores_map[key] = score
                        
                    except Exception:
                        continue
                
                page_id += 1
                    
            if page_id >= max_pages:
                print(f"WARNING: Reached safety limit of {max_pages} pages in Base Table.")

            print(f"DEBUG: Loaded {len(scores_map)} checkin scores from Base Table across {page_id} pages.")
            return scores_map

        except Exception as e:
            print(f"Error fetching checkin scores from Table: {e}")
            return {}
