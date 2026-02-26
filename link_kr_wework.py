"""
Script standalone để liên kết KR name của mỗi người với WeWork tasks
Copy logic từ review_user_work_plus và _get_full_data_logic
Người không có WeWork sẽ bị bỏ qua
"""

import os
import json
from typing import Dict, List, Optional, Any
from pydantic import BaseModel, Field
from dotenv import load_dotenv
from ollama import chat
import requests
from datetime import datetime, timedelta, timezone
import pytz
import re
import time
import math
from collections import Counter
import pandas as pd
try:
    from openai import OpenAI
except ImportError:
    OpenAI = None
import ollama

# Load environment variables
load_dotenv()

# Environment tokens
GOAL_ACCESS_TOKEN = os.getenv('GOAL_ACCESS_TOKEN')
ACCOUNT_ACCESS_TOKEN = os.getenv('ACCOUNT_ACCESS_TOKEN')
WEWORK_ACCESS_TOKEN = os.getenv('WEWORK_ACCESS_TOKEN')
HCM_TZ = pytz.timezone('Asia/Ho_Chi_Minh')

# Ollama Model
# Ollama Model - Dynamic Selection
PREFERRED_MODELS = ['gemma3:latest', 'gpt-oss:20b-cloud', 'qwen3:4b', 'qwen2.5:7b', 'llama3', 'mistral']
DEFAULT_MODEL = 'gemma3:latest'

# OpenAI Configuration
OPENAI_API_KEY = os.getenv('OPENAI_API_KEY')
OPENAI_MODEL = "gpt-4o-mini"

# Department and Team ID Mappings (copy from main.py)
DEPT_ID_MAPPING = {
    "450": "BP Thị Trường",
    "451": "BP Cung Ứng",
    "452": "BP Nhân Sự Hành Chính",
    "453": "BP Tài Chính Kế Toán",
    "542": "Khối hiện trường (các vùng miền)",
}

TEAM_ID_MAPPING = {
    "1136": "Đội Chất lượng - Sản phẩm",
    "1137": "Team 1 (Nhóm 1)",
    "1139": "Đội Data - Hệ thống - Số hóa",
    "1375": "AGILE _ DỰ ÁN 1"
}

# --- Pydantic Schema cho kết quả AI ---
class KRTaskLink(BaseModel):
    goal_name: str = Field(description="Tên Goal (Mục tiêu)")
    kr_name: str = Field(description="Tên Key Result")
    linked_tasks: List[str] = Field(description="Danh sách tên các task WeWork liên quan đến KR này")
    relevance_reason: str = Field(description="Lý do tại sao các task này liên quan đến KR")
    audit_score: int = Field(description="Điểm đánh giá mức độ các task này thực sự phục vụ cho Goal (1-5)")
    audit_comment: str = Field(description="Nhận xét về sự liên kết giữa Tasks và Goal")
    real_work_verification: str = Field(description="Đánh giá: Nội dung check-in có khớp với các Task đã làm không? Có phải việc thật làm thật không?")
    risk_score: int = Field(description="Mức độ rủi ro 'Check-in ảo' (1-5): 1=Rất ít rủi ro (khớp hoàn toàn), 5=Rủi ro cao (nói làm A nhưng không có task A)")
    
class UserKRTaskLinks(BaseModel):
    user_name: str = Field(description="Tên người dùng")
    kr_links: List[KRTaskLink] = Field(description="Danh sách các liên kết KR-Task")


# --- Helper Functions ---
def _make_request(url: str, data: Dict, description: str = "") -> requests.Response:
    """Make HTTP request with error handling and retry logic"""
    max_retries = 3
    for attempt in range(max_retries):
        try:
            response = requests.post(url, data=data, timeout=30)
            response.raise_for_status()
            return response
        except Exception as e:
            if attempt < max_retries - 1:
                time.sleep(1)
            else:
                raise e
    raise Exception(f"Failed after {max_retries} attempts")


def get_auth_data(token_type: str = 'wework') -> Dict[str, str]:
    """Helper to get auth payload based on token type."""
    if token_type == 'wework':
        token = WEWORK_ACCESS_TOKEN
    elif token_type == 'account':
        token = ACCOUNT_ACCESS_TOKEN
    else:
        token = GOAL_ACCESS_TOKEN
    key = "access_token_v2" if token and "~" in token else "access_token"
    return {key: token}


def get_user_names() -> List[Dict[str, str]]:
    """Get user list from Account API (Filtered by 'nvvanphong' group)"""
    url = "https://account.base.vn/extapi/v1/group/get"
    # Use path 'nvvanphong' as identified in goal_new.py
    data = {**get_auth_data('account'), 'path': 'nvvanphong'}
    
    try:
        response = _make_request(url, data, "fetching users (nvvanphong)")
        res_json = response.json()
        
        # Structure is group -> members based on goal_new.py verification
        users_list = res_json.get('group', {}).get('members', [])
        
        users = []
        for u in users_list:
            users.append({
                'id': str(u.get('id', '')),
                'name': u.get('name', ''),
                'username': u.get('username', '')
            })
        if not users:
             print("    ⚠️  Warning: No users found in 'nvvanphong' group. Checking API response...")
             # Fallback or debug only if needed, but for now just return empty or what we got
             
        return users
    except Exception as e:
        print(f"Error fetching users: {e}")
        return []


def get_cycle_list() -> List[Dict]:
    """Get list of OKR cycles from API"""
    url = "https://goal.base.vn/extapi/v1/cycle/list"
    data = {'access_token_v2': GOAL_ACCESS_TOKEN}
    
    try:
        response = _make_request(url, data, "fetching cycle list")
        res_json = response.json()
        cycles = res_json.get('cycles', [])
        
        parsed = []
        for c in cycles:
            try:
                start_ts = int(c.get('since', 0))
                end_ts = int(c.get('until', 0))
                parsed.append({
                    'id': str(c.get('id', '')),
                    'name': c.get('name', ''),
                    'path': c.get('path', ''),
                    'start_time': datetime.fromtimestamp(start_ts) if start_ts else datetime.min,
                    'end_time': datetime.fromtimestamp(end_ts) if end_ts else datetime.max
                })
            except:
                continue
        
        parsed.sort(key=lambda x: x['start_time'], reverse=True)
        return parsed
    except Exception as e:
        print(f"Error fetching cycles: {e}")
        return []


def get_goals_and_krs(cycle_path: str) -> tuple:
    """Get goals and KRs data"""
    url = "https://goal.base.vn/extapi/v1/cycle/get.full"
    data = {'access_token_v2': GOAL_ACCESS_TOKEN, 'path': cycle_path}
    
    try:
        response = _make_request(url, data, "fetching goals and KRs")
        res_json = response.json()
        return res_json.get('goals', []), res_json.get('krs', [])
    except Exception as e:
        print(f"Error fetching goals: {e}")
        return [], []


def get_checkins_data(cycle_path: str) -> List[Dict]:
    """Get all checkins for a cycle"""
    url = "https://goal.base.vn/extapi/v1/cycle/get.full"
    data = {'access_token_v2': GOAL_ACCESS_TOKEN, 'path': cycle_path}
    
    try:
        response = _make_request(url, data, "fetching checkins")
        res_json = response.json()
        return res_json.get('checkins', [])
    except Exception as e:
        print(f"Error fetching checkins: {e}")
        return []


def get_cosine_similarity(str1: str, str2: str) -> float:
    """Calculate cosine similarity between two strings using character bigrams."""
    if not str1 or not str2:
        return 0.0
    
    s1 = str1.lower()
    s2 = str2.lower()
    
    def get_grams(text, n=2):
        return [text[i:i+n] for i in range(len(text)-n+1)]

    n = 2 if len(s1) > 2 and len(s2) > 2 else 1
    
    vec1 = Counter(get_grams(s1, n))
    vec2 = Counter(get_grams(s2, n))
    
    intersection = set(vec1.keys()) & set(vec2.keys())
    numerator = sum([vec1[x] * vec2[x] for x in intersection])
    
    sum1 = sum([vec1[x]**2 for x in vec1.keys()])
    sum2 = sum([vec2[x]**2 for x in vec2.keys()])
    denominator = math.sqrt(sum1) * math.sqrt(sum2)
    
    if not denominator:
        return 0.0
    else:
        return float(numerator) / denominator


def find_user_by_name(name_query: str, user_list: List[Dict]) -> Optional[tuple]:
    """Find user ID and Name by matching query against username or real name."""
    if not name_query or not user_list:
        return None
        
    normalized_query = name_query.lower().strip()
    
    # 1. Exact Username Match
    for u in user_list:
        if u['username'].lower().strip() == normalized_query:
            return u['id'], u['name']

    # 2. Exact Real Name Match
    for u in user_list:
        if u['name'].lower().strip() == normalized_query:
            return u['id'], u['name']
            
    # 3. Fuzzy match
    best_match = None
    highest_score = 0.0
    SIMILARITY_THRESHOLD = 0.3
    
    for u in user_list:
        score = get_cosine_similarity(normalized_query, u['name'])
        if score > highest_score:
            highest_score = score
            best_match = (u['id'], u['name'])
    
    if best_match and highest_score >= SIMILARITY_THRESHOLD:
        return best_match
        
    return None


def convert_time(ts):
    """Helper for timestamp conversion"""
    if not ts: return ''
    try:
        dt_utc = datetime.fromtimestamp(int(ts), tz=timezone.utc)
        return dt_utc.astimezone(HCM_TZ).strftime('%Y-%m-%d %H:%M:%S')
    except:
        return ''


def _get_full_data_logic(cycle_arg: str = None) -> List[Dict]:
    """Core logic to get full detailed data (copied from main.py)"""
    try:
    # 2. Get current quarter cycle
        print("\n[2/4] Đang lấy dữ liệu OKR (Goals, KRs) cho quý hiện tại...")
        cycles = get_cycle_list()
        if not cycles:
            print("    Lỗi: Không tìm thấy cycle nào")
            return
        
        # Logic: Search for current quarter (Q1/2026 or similar)
        now = datetime.now()
        q_num = (now.month - 1) // 3 + 1
        # Vietnamese quarter names: QUÝ I, QUÝ II, QUÝ III, QUÝ IV
        q_roman = ["I", "II", "III", "IV"][q_num - 1]
        target_pattern = f"Quý {q_roman}/{now.year}"
        
        latest_cycle = None
        for c in cycles:
            if target_pattern.lower() in c['name'].lower():
                latest_cycle = c
                break
        
        if not latest_cycle:
            # Fallback to the newest one
            latest_cycle = cycles[0]
            print(f"    ⚠️  Không tìm thấy cycle '{target_pattern}', sử dụng cycle mới nhất: {latest_cycle['name']}")
        else:
            print(f"    🎯 Cycle: {latest_cycle['name']}")
        
        goals, krs = get_goals_and_krs(latest_cycle['path'])
        checkins = get_checkins_data(latest_cycle['path'])
            
        if not goals and not krs:
            return [{"error": "No Goals or KRs found in cycle"}]
        
        # Build maps
        user_list = get_user_names()
        user_map = {u['id']: u['name'] for u in user_list}
        goal_map = {str(g['id']): g for g in goals}
        
        # Process all KRs
        full_data = []
        
        for kr in krs:
            kr_id = str(kr.get('id', ''))
            if not kr_id:
                continue

            goal_id = str(kr.get('goal_id', ''))
            goal = goal_map.get(goal_id, {})
            
            goal_user_id = str(goal.get('user_id', ''))
            
            base_row = {
                'goal_id': goal_id,
                'goal_name': goal.get('name', ''),
                'goal_user_id': goal_user_id,
                'goal_user_name': user_map.get(goal_user_id, f"User_{goal_user_id}"),
                'kr_id': kr_id,
                'kr_name': kr.get('name', ''),
                'kr_current_value': kr.get('current_value', 0),
            }
            
            # Find checkins for this KR
            kr_checkins = [c for c in checkins if str(c.get('obj_export', {}).get('id', '')) == kr_id]
            
            if not kr_checkins:
                row = base_row.copy()
                row.update({
                    'checkin_id': '', 
                    'checkin_name': '', 
                    'checkin_since': '',
                    'checkin_user_id': ''
                })
                full_data.append(row)
            else:
                for c in kr_checkins:
                    # Extract detailed checkin info
                    form = c.get('form', [])
                    def get_fval(name):
                        for f in form:
                            if f.get('name') == name: return f.get('value', f.get('display', ''))
                        return ''
                    
                    next_plan = get_fval('Công việc tiếp theo') or get_fval('Mô tả tiến độ') or ''
                    
                    row = base_row.copy()
                    row.update({
                        'checkin_id': str(c.get('id', '')),
                        'checkin_name': c.get('name', ''),
                        'checkin_since': convert_time(c.get('since')),
                        'checkin_user_id': str(c.get('user_id', '')),
                        'checkin_content': str(c.get('content', '')), # Usually HTML
                        'checkin_plan': next_plan
                    })
                    full_data.append(row)
                    
        return full_data
        
    except Exception as e:
        return [{"error": str(e)}]


def get_user_wework_tasks(user_id: str, user_list: List[Dict]) -> List[Dict]:
    """Lấy WeWork tasks của một user trong 30 ngày gần đây"""
    auth_wework = get_auth_data('wework')
    
    # Get project mappings
    proj_map = {}
    try:
        r_p = requests.post("https://wework.base.vn/extapi/v3/project/list", data=auth_wework, timeout=10)
        if r_p.status_code == 200:
            for p in r_p.json().get('projects', []): 
                proj_map[str(p['id'])] = p['name']
        r_d = requests.post("https://wework.base.vn/extapi/v3/department/list", data=auth_wework, timeout=10)
        if r_d.status_code == 200:
            for d in r_d.json().get('departments', []): 
                proj_map[str(d['id'])] = d['name']
    except:
        pass
    
    # Find username for this user_id
    target_username = ""
    for u in user_list:
        if str(u.get('id', '')) == str(user_id):
            target_username = u.get('username', '')
            break
    
    # Fetch tasks
    url_tasks = "https://wework.base.vn/extapi/v3/user/tasks"
    payload = {**auth_wework, 'user': user_id}
    
    try:
        resp = requests.post(url_tasks, data=payload, timeout=30)
        if resp.status_code != 200:
            return []
        
        all_tasks = resp.json().get('tasks', [])
        
        # Filter by 30 days and owner
        threshold_date = datetime.now() - timedelta(days=30)
        result_tasks = []
        
        for t in all_tasks:
            last_update_ts = int(t.get('last_update', 0))
            if last_update_ts == 0:
                last_update_ts = int(t.get('since', 0))
            
            if last_update_ts == 0:
                continue
                
            if datetime.fromtimestamp(last_update_ts) < threshold_date:
                continue
            
            # Filter by Owner/Creator (same logic as review_user_work_plus)
            t_creator = t.get('creator_username', '')
            t_assignee = t.get('username', '')
            
            if target_username:
                if t_creator != target_username:
                    continue
                if t_assignee and t_assignee != target_username:
                    continue
            
            project_id = str(t.get('project_id', ''))
            project_name = proj_map.get(project_id, "Chưa phân loại")
            
            result_tasks.append({
                'id': t.get('id'),
                'name': t.get('name', ''),
                'project': project_name,
                'status': 'Done' if float(t.get('complete', 0)) == 100 else 'Doing' if float(t.get('complete', 0)) > 0 else 'Pending',
                'description': re.sub(r'<.*?>', '', str(t.get('content', '') or '')).strip()[:200]
            })
        
        return result_tasks
    except Exception as e:
        print(f"Error fetching tasks for user {user_id}: {e}")
        return []


def review_user_work_plus_standalone(user_name: str, user_list: List[Dict], full_data: List[Dict]) -> Dict[str, Any]:
    """
    Standalone version của review_user_work_plus
    Trả về Goal data và WeWork tasks cho một user
    """
    # Find user
    user_info = find_user_by_name(user_name, user_list)
    if not user_info:
        return {"error": f"User '{user_name}' not found"}
    
    target_user_id, target_user_real_name = user_info
    
    # Get OKR Data cho user này
    okr_data = []
    for item in full_data:
        if "error" in item:
            continue
        if str(item.get('goal_user_id', '')) == str(target_user_id) or str(item.get('checkin_user_id', '')) == str(target_user_id):
            okr_data.append(item)
    
    # Get unique KR names with Goal context AND aggregate checkins
    unique_krs_map = {} # (goal_name, kr_name) -> full_item
    kr_checkins_map = {} # (goal_name, kr_name) -> list of strings
    
    for item in okr_data:
        kr_name = item.get('kr_name')
        goal_name = item.get('goal_name')
        key = (goal_name, kr_name)
        
        if kr_name:
             unique_krs_map[key] = item
             if key not in kr_checkins_map:
                 kr_checkins_map[key] = []
             
             # Format checkin text
             c_date = item.get('checkin_since', '')
             c_plan = item.get('checkin_plan', '')
             # Clean content if needed, for now just raw
             c_content = item.get('checkin_content', '')[:100].replace('\n', ' ') 
             
             if c_plan or c_content:
                checkin_txt = f"[{c_date}] Plan: {c_plan} | Note: {c_content}"
                kr_checkins_map[key].append(checkin_txt)
    
    # List of {'goal_name': ..., 'kr_name': ..., 'checkin_history': ...}
    kr_list_for_ai = []
    for k, item in unique_krs_map.items():
        history = "\n  ".join(kr_checkins_map.get(k, []))
        kr_list_for_ai.append({
            'goal_name': k[0], 
            'kr_name': k[1],
            'checkin_history': history
        })

    # Get WeWork tasks
    tasks = get_user_wework_tasks(target_user_id, user_list)
    
    return {
        "user_id": target_user_id,
        "name": target_user_real_name,
        "kr_list": kr_list_for_ai,
        "okr_data": okr_data,
        "wework_tasks": tasks,
        "number_krs": len(kr_list_for_ai),
        "number_tasks": len(tasks)
    }


def get_available_ollama_model():
    """Check available Ollama models and return the best match"""
    try:
        models_info = ollama.list()
        # Handle different response formats (object or dict)
        if hasattr(models_info, 'models'):
            available_names = [m.model for m in models_info.models]
        elif isinstance(models_info, dict) and 'models' in models_info:
            available_names = [m['name'] for m in models_info['models']]
        else:
            available_names = []
            
        print(f"    [Ollama] Available models: {available_names}")
        
        for pref in PREFERRED_MODELS:
            if pref in available_names:
                return pref
            # Try partial match
            for avail in available_names:
                if pref.split(':')[0] in avail:
                    return avail
        
        if available_names:
            return available_names[0]
            
    except Exception as e:
        print(f"    [Ollama] Error checking models: {e}")
    
    return DEFAULT_MODEL

def link_kr_to_tasks_with_ai(user_name: str, kr_list: List[Dict], tasks: List[Dict]) -> UserKRTaskLinks:
    """Dùng AI để liên kết KR names với tasks (Ollama fallback OpenAI)"""
    
    # Prepare task list for prompt
    task_list_str = "\n".join([f"- [{t.get('status', 'N/A')}] {t.get('name', 'N/A')} (Project: {t.get('project', 'N/A')})" for t in tasks[:50]])
    
    # Prepare KR list with Goal context
    kr_text_list = "\n".join([f"- Goal: {item['goal_name']} | KR: {item['kr_name']}\n  + Check-in History:\n  {item.get('checkin_history', '(Trống)')}" for item in kr_list])
    
    prompt = f"""Bạn là chuyên gia phân tích OKR và công việc.

NGƯỜI DÙNG: {user_name}

DANH SÁCH KEY RESULTS (KR) và LỊCH SỬ CHECK-IN:
{kr_text_list}

DANH SÁCH WEWORK TASKS (30 ngày gần nhất):
{task_list_str}

NHIỆM VỤ:
1. Tìm các WeWork tasks liên quan đến từng KR.
2. Đánh giá "Việc thật làm thật": So sánh nội dung Check-in (người dùng khai báo) với các WeWork tasks (công việc thực tế trên hệ thống).
   - Nếu check-in nói đã làm A, nhưng không tìm thấy task A trong WeWork -> Rủi ro cao.
   - Nếu check-in khớp với tasks -> Rủi ro thấp.

Tiêu chí đánh giá:
- audit_score (1-5): Tasks có đóng góp cho Goal không?
- risk_score (1-5): Mức độ rủi ro check-in ảo. 1=Rất ít rủi ro (có bằng chứng task), 5=Check-in ảo (không có task tương ứng).

QUAN TRỌNG: Trả về JSON hợp lệ.
Định dạng JSON:
{{
  "user_name": "{user_name}",
  "kr_links": [
    {{
      "goal_name": "...",
      "kr_name": "...",
      "linked_tasks": ["task 1", "task 2"],
      "relevance_reason": "...",
      "audit_score": 5,
      "audit_comment": "...",
      "real_work_verification": "Đánh giá chi tiết việc so sánh check-in và tasks...",
      "risk_score": 1
    }}
  ]
}}
"""

    # 1. Try OpenAI if Key is present
    if OPENAI_API_KEY and OpenAI:
        try:
            print(f"    🤖 Using OpenAI ({OPENAI_MODEL})...")
            client = OpenAI(api_key=OPENAI_API_KEY)
            completion = client.chat.completions.create(
                model=OPENAI_MODEL,
                messages=[
                    {"role": "system", "content": "You are a helpful assistant that outputs JSON only."},
                    {"role": "user", "content": prompt}
                ],
                response_format={"type": "json_object"}
            )
            content = completion.choices[0].message.content
            res = UserKRTaskLinks.model_validate_json(content)
            res.user_name = user_name
            return res
        except Exception as e:
            print(f"    [OpenAI Error] {e}. Falling back to Ollama...")

    # 2. Try Ollama
    model_to_use = get_available_ollama_model()
    print(f"    🤖 Using Ollama model: {model_to_use}")
    
    messages = [{'role': 'user', 'content': prompt}]
    
    try:
        # Check if model supports structured output (some older ones might struggle or fail schema validation)
        # We will try standard chat first without forcing schema if we suspect issues, 
        # but library 'format' param is best if supported.
        response = chat(
            model=model_to_use,
            messages=messages,
            format=UserKRTaskLinks.model_json_schema(), # Try to force schema
            options={'temperature': 0.1}
        )
        
        result = UserKRTaskLinks.model_validate_json(response.message.content)
        # FORCE user_name to match the input to prevent AI hallucination or default values
        result.user_name = user_name
        return result
    except Exception as e:
        print(f"    [AI ERROR] {e}")
        # Retrying without schema constraint might be an option, but for now fallback to Error object
        return UserKRTaskLinks(
            user_name=user_name,
            kr_links=[
                KRTaskLink(
                    goal_name=item['goal_name'],
                    kr_name=item['kr_name'], 
                    linked_tasks=[], 
                    relevance_reason=f"Lỗi AI ({str(e)})",
                    audit_score=0,
                    audit_comment="Không thể thực hiện audit do lỗi AI",
                    real_work_verification="Không thể xác thực",
                    risk_score=0
                ) for item in kr_list
            ]
        )


def main():
    print("=" * 60)
    print("LIÊN KẾT KR NAMES VỚI WEWORK TASKS")
    print("(Sử dụng logic review_user_work_plus)")
    print("=" * 60)
    
    # 1. Get user list
    print("\n[1/4] Đang lấy danh sách người dùng...")
    user_list = get_user_names()
    print(f"    Tìm thấy {len(user_list)} người dùng")
    
    # 2. Get full OKR data một lần
    print("\n[2/4] Đang lấy dữ liệu OKR (Goals, KRs)...")
    full_data = _get_full_data_logic()
    
    if not full_data or ("error" in full_data[0] if full_data else True):
        print(f"    Lỗi: {full_data}")
        return
    
    print(f"    Tìm thấy {len(full_data)} records")
    
    # 3. Process each user
    print("\n[3/4] Đang xử lý từng người dùng...")
    
    all_results = []
    users_with_wework = 0
    users_skipped = 0
    users_no_kr = 0
    
    for i, user in enumerate(user_list):
        user_name = user['name']
        
        # Get user data using standalone version
        result = review_user_work_plus_standalone(user_name, user_list, full_data)
        
        if "error" in result:
            continue
        
        kr_list = result.get('kr_list', [])
        tasks = result.get('wework_tasks', [])
        
        # Skip if no KRs
        if not kr_list:
            users_no_kr += 1
            continue
        
        print(f"\n  [{i+1}/{len(user_list)}] {user_name}: {len(kr_list)} KRs")
        
        # Skip if no WeWork tasks
        if not tasks:
            print(f"    ⏭️  Bỏ qua (không có WeWork tasks)")
            users_skipped += 1
            continue
        
        print(f"    📋 {len(tasks)} WeWork tasks")
        users_with_wework += 1
        
        # Use AI to link
        print(f"    🤖 Đang dùng AI để phân tích liên kết (có Goal context)...")
        ai_result = link_kr_to_tasks_with_ai(user_name, kr_list, tasks)
        all_results.append(ai_result)
        
        # Print summary
        linked_count = sum(1 for kr_link in ai_result.kr_links if kr_link.linked_tasks)
        print(f"    ✅ {linked_count}/{len(kr_list)} KRs có tasks liên quan")
    
    # 4. Summary
    print("\n" + "=" * 60)
    print("[4/4] TÓM TẮT")
    print("=" * 60)
    print(f"Tổng người dùng: {len(user_list)}")
    print(f"Người có KR + WeWork: {users_with_wework}")
    print(f"Người không có KR: {users_no_kr}")
    print(f"Người không có WeWork: {users_skipped}")
    
    # Save results to JSON
    output_file = "kr_wework_links.json"
    output_data = [r.model_dump() for r in all_results]
    with open(output_file, 'w', encoding='utf-8') as f:
        json.dump(output_data, f, ensure_ascii=False, indent=2)
    
    print(f"\n📁 Kết quả đã lưu vào: {output_file}")


if __name__ == "__main__":
    main()
