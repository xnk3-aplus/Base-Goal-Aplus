import argparse
import requests
import json
import time
import os
from datetime import datetime, timezone
import pytz
from dotenv import load_dotenv
from typing import List, Dict, Optional
from groq import Groq  # Sử dụng Groq thay vì ollama

# Load environment variables
load_dotenv()

# Configuration
GOAL_ACCESS_TOKEN = os.getenv('GOAL_ACCESS_TOKEN')
TABLE_ACCESS_TOKEN = os.getenv('TABLE_ACCESS_TOKEN', '5654~iP-VCfH0Oh_ZGLthwfMDzTskE_7RVCEuGDAZKg6YmlIrCzS1sKyUCv9YIivHcTV7rEgC473hbTx7Io6_Ho0eItYkxIXp0SXI3qQQHAhj9QTrlFEkggRCz0zQBxR-AUpQHp8wMgEgwJYFeR1BNeBmYg')
TABLE_ID = 81
GROQ_API_KEY = os.getenv("GROQ_API_KEY")

# Khởi tạo Groq Client
client = Groq(api_key=GROQ_API_KEY)
MODEL_NAME = "openai/gpt-oss-20b" 

# --- AI SCORING SECTION (Sử dụng Groq) ---

def get_ai_score(text, kr_name, checkin_name):
    """Sử dụng Groq API để chấm điểm nội dung check-in"""
    if not text:
        return 1
        
    print(f"  > Scoring AI via Groq for: Result='{checkin_name}'")
    
    prompt = f"""
    Đánh giá chất lượng nội dung check-in dựa trên 2 phần:
    1. 'Đã hoàn thành việc gì' (Result): Đã làm gì?
    2. 'Những công việc quan trọng, trọng yếu, điểm nhấn thực hiện trong tuần tới để đạt được kết quả hoặc cải thiện tiến độ hiện tại (không phải công việc giải quyết hàng ngày)' (Next): Sẽ làm gì tiếp theo?

    QUY TẮC CHẤM ĐIỂM:
    - 5 điểm: Chỉ khi CẢ HAI phần đều có mô tả hành động cụ thể.
    - 3 điểm: Khi một trong hai phần còn chung chung (ví dụ chỉ nói "Đang làm", "Tiếp tục").
    - 1 điểm: Nếu cả hai đều sơ sài, trống, hoặc TBD.

    LƯU Ý QUAN TRỌNG:
    - Phần 'Đã hoàn thành việc gì' nếu chỉ ghi là "Set progression to..." mà không có mô tả hành động bổ sung -> Tính như 1 hoặc 3 điểm.

    Key Result: "{kr_name}"
    Đã hoàn thành việc gì: "{checkin_name}"
    Công việc tuần tới: "{text}"
    """

    try:
        # Gọi Groq với cấu trúc JSON strict
        response = client.chat.completions.create(
            model=MODEL_NAME,
            messages=[
                {"role": "system", "content": "Bạn là chuyên gia đánh giá OKR. Bạn luôn trả về kết quả dưới định dạng JSON chính xác."},
                {"role": "user", "content": prompt}
            ],
            response_format={
                "type": "json_schema",
                "json_schema": {
                    "name": "score_result",
                    "strict": True,
                    "schema": {
                        "type": "object",
                        "properties": {
                            "score": {"type": "integer", "enum": [1, 3, 5]}
                        },
                        "required": ["score"],
                        "additionalProperties": False
                    }
                }
            }
        )
        
        # Parse kết quả JSON
        result = json.loads(response.choices[0].message.content)
        return result.get("score", 1)

    except Exception as e:
        print(f"  ! Groq AI Error: {e}")
        return 1

# --- BASE GOAL FETCHING SECTION ---

def get_cycle_list() -> List[Dict]:
    """Lấy danh sách chu kỳ OKR"""
    url = "https://goal.base.vn/extapi/v1/cycle/list"
    data = {'access_token_v2': GOAL_ACCESS_TOKEN}
    try:
        response = requests.post(url, data=data, timeout=30)
        if response.status_code != 200: return []
        
        cycles_data = response.json()
        quarterly_cycles = []
        for cycle in cycles_data.get('cycles', []):
            if cycle.get('metatype') == 'quarterly':
                try:
                    start_time = datetime.fromtimestamp(float(cycle['start_time']))
                    quarterly_cycles.append({
                        'id': cycle.get('id'),
                        'name': cycle['name'],
                        'path': cycle['path'],
                        'start_time': start_time,
                    })
                except: continue
        return sorted(quarterly_cycles, key=lambda x: x['start_time'], reverse=True)
    except: return []

def get_checkins_data(cycle_path: str) -> List[Dict]:
    url = "https://goal.base.vn/extapi/v1/cycle/checkins"
    all_checkins = []
    for page in range(1, 51):
        data = {"access_token_v2": GOAL_ACCESS_TOKEN, "path": cycle_path, "page": page}
        try:
            response = requests.post(url, data=data, timeout=30)
            if response.status_code != 200: break
            response_data = response.json()
            if isinstance(response_data, list) and len(response_data) > 0: response_data = response_data[0]
            checkins = response_data.get('checkins', [])
            if not checkins: break
            all_checkins.extend(checkins)
            if len(checkins) < 10: break
        except: break
    return all_checkins

def get_krs_only(cycle_path: str) -> List[Dict]:
    krs_url = "https://goal.base.vn/extapi/v1/cycle/krs"
    all_krs = []
    for page in range(1, 20):
        krs_data = {"access_token_v2": GOAL_ACCESS_TOKEN, "path": cycle_path, "page": page}
        try:
            res = requests.post(krs_url, data=krs_data, timeout=30)
            kd = res.json()
            if isinstance(kd, list) and kd: kd = kd[0]
            krs = kd.get("krs", [])
            if not krs: break
            all_krs.extend(krs)
        except: break
    return all_krs

def fetch_okr_data(cycle_arg: str = None) -> (Dict, List[Dict]):
    cycles = get_cycle_list()
    if not cycles: return None, []
    
    selected_cycle = cycles[0]
    if cycle_arg:
        for c in cycles:
            if cycle_arg.lower() in c['name'].lower():
                selected_cycle = c
                break
    
    cycle_path = selected_cycle['path']
    krs = get_krs_only(cycle_path)
    kr_map = {str(k['id']): k.get('name', '') for k in krs}
    checkins = get_checkins_data(cycle_path)
    
    full_data = []

    def extract_form_value(form_array, field_name):
        for item in form_array:
            if item.get('name') == field_name:
                return item.get('value', item.get('display', ""))
        return ""

    for c in checkins:
        obj_export = c.get('obj_export', {})
        c_form = c.get('form', [])
        
        next_action = extract_form_value(c_form, 'Công việc tiếp theo') or \
                      extract_form_value(c_form, 'Những công việc quan trọng, trọng yếu, điểm nhấn thực hiện trong Tuần để đạt được kết quả (không phải công việc giải quyết hàng ngày)') or ''

        row = {
            'checkin_id': str(c.get('id', '')),
            'checkin_name': c.get('name', ''),
            'checkin_since': datetime.fromtimestamp(int(c.get('since', 0)), tz=timezone.utc).astimezone(pytz.timezone('Asia/Ho_Chi_Minh')).strftime('%Y-%m-%d %H:%M:%S'),
            'cong_viec_tiep_theo': next_action,
            'checkin_target_name': obj_export.get('name', ''), 
            'checkin_kr_current_value': c.get('current_value', 0),
            'checkin_user_id': str(c.get('user_id', '')),
            'kr_name': kr_map.get(str(obj_export.get('id', '')), obj_export.get('name', '')),
        }
        full_data.append(row)
                
    return selected_cycle, full_data

# --- BASE TABLE SYNC SECTION ---

def get_existing_checkin_ids(table_id):
    url = "https://table.base.vn/extapi/v1/table/records"
    existing_ids = {}
    try:
        page_id = 0
        while page_id < 20:
            payload = {'access_token_v2': TABLE_ACCESS_TOKEN, 'table_id': table_id, 'page_id': page_id, 'limit': 500}
            response = requests.post(url, data=payload, timeout=30)
            data = response.json()
            records = data.get('data', [])
            if not records: break
            for r in records:
                c_id = r.get('vals', {}).get('f5', '')
                if c_id: existing_ids[str(c_id)] = r.get('id')
            page_id += 1
    except: pass
    return existing_ids

def create_table_record(table_id, data_row, cycle_id):
    url = "https://table.base.vn/extapi/v1/record/create"
    payload = {
        'access_token_v2': TABLE_ACCESS_TOKEN,
        'table_id': table_id,
        'username': 'SonTran',
        '_name': data_row['checkin_name'],
        'f1': str(cycle_id),
        'f2': str(data_row['next_action_score']),
        'f4': data_row['cong_viec_tiep_theo'],
        'f5': data_row['checkin_id'],
        'f7': data_row['checkin_since'],
        'f8': data_row['checkin_target_name'],
        'f9': str(data_row['checkin_kr_current_value']),
        'f10': data_row['checkin_user_id'],
        'f11': data_row['kr_name']
    }
    try:
        res = requests.post(url, data=payload)
        return res.status_code == 200 and 'error' not in res.json()
    except: return False

def sync_process(cycle_arg):
    cycle_info, okr_data = fetch_okr_data(cycle_arg)
    if not okr_data: return

    print(f"Fetching existing records from Base Table...")
    existing_ids = get_existing_checkin_ids(TABLE_ID)
    new_count = 0
    
    for row in okr_data:
        if row['checkin_id'] in existing_ids:
            continue

        # QUAN TRỌNG: Nghỉ 2 giây để không vượt quá 30 RPM
        time.sleep(2) 

        # AI Scoring
        score = get_ai_score(row['cong_viec_tiep_theo'], row['kr_name'], row['checkin_name'])
        row['next_action_score'] = score
        
        # Create Record
        if create_table_record(TABLE_ID, row, cycle_info.get('id')):
            print(f"  > Created Checkin {row['checkin_id']} | Score: {score}")
            new_count += 1
            
    print(f"--- Sync Complete. {new_count} new records created. ---")

if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--cycle", help="Cycle name or keyword")
    args = parser.parse_args()
    
    if not GOAL_ACCESS_TOKEN or not GROQ_API_KEY:
        print("Error: Missing GOAL_ACCESS_TOKEN or GROQ_API_KEY in .env")
    else:
        sync_process(args.cycle)