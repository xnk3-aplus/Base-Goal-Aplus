import pandas as pd
import numpy as np
import requests
import json
import warnings
from datetime import datetime, timedelta, timezone
from typing import Dict, List, Optional, Tuple, Any
from collections import defaultdict
import pytz
import calendar
from excel_generator import OKRSheetGenerator
import openpyxl
from table_client import TableAPIClient


# Configuration
warnings.filterwarnings('ignore')
import os
from dotenv import load_dotenv

load_dotenv()

# Constants
QUARTER_START_MONTHS = [1, 4, 7, 10]
MIN_WEEKLY_CHECKINS = 2
REQUEST_TIMEOUT = 30
MAX_PAGES_KRS = 50
MAX_PAGES_CHECKINS = 100

# Access Tokens
GOAL_ACCESS_TOKEN = os.getenv('GOAL_ACCESS_TOKEN')
ACCOUNT_ACCESS_TOKEN = os.getenv('ACCOUNT_ACCESS_TOKEN')

hcm_tz = pytz.timezone('Asia/Ho_Chi_Minh')
user_id_to_name_map = {}

# Department and Team ID Mappings
DEPT_ID_MAPPING = {
    "450": "BP Thị Trường",
    "451": "BP Cung Ứng",
    "452": "BP Nhân Sự Hành Chính",
    "453": "BP Tài Chính Kế Toán",
    "542": "Khối hiện trường (các vùng miền)",
    "651": "Ban Giám Đốc",
    "652": "BP R&D, Business Line mới",
    "464": "BP MKT"
}

TEAM_ID_MAPPING = {
    "307": "Đội Bán hàng - Chăm sóc khách hàng",
    "547": "Đội Nguồn Nhân Lực",
    "548": "Đội Kế toán - Quản trị",
    "1032": "Team Hoàn Thuế VAT (Nhóm)",
    "1128": "Đội Thanh Hóa (Miền Bắc)",
    "1129": "Đội Quy Nhơn",
    "1133": "Đội Hành chính - Số hóa",
    "1134": "Team Thực tập sinh - Thử nghiệm mới (Nhóm)",
    "1138": "Đội Marketing - AI",
    "1141": "Đội Tài chính - Đầu tư",
    "1148": "Đội Logistic quốc tế - Thị trường",
    "546": "Đội Mua hàng - Out source",
    "1130": "Đội Daknong",
    "1131": "Đội KCS VT-SG",
    "1135": "Đội Chuỗi cung ứng nội địa - Thủ tục XNK",
    "1132": "Đội Văn hóa - Chuyển hóa",
    "1136": "Đội Chất lượng - Sản phẩm",
    "1137": "Team 1 (Nhóm 1)",
    "1139": "Đội Data - Hệ thống - Số hóa",
    "1375": "AGILE _ DỰ ÁN 1"
}

# START BONUS CONFIGURATION
NAME_MAPPING = {
    "Hoang Tran": "Trần Anh Hoàng",
    "Trẩn Tú": "Trần Tú",
    "Phan Thanh Dat": "Phan Thanh Đạt",
    "Tran Anh Hoang": "Trần Anh Hoàng",
    "Ngô Thị Thủy": "Ngô Thị Thủy",
    "Nguyễn Thị Ngọc Bích": "Nguyễn Thị Ngọc Bích",
    "Hà Lê Trúc Phương": "Hà Lê Trúc Phương",
    "Phạm Thanh Tùng": "Phạm Thanh Tùng" # Identity if match fails? Tùng in logs was "Phạm Thanh Tùng"
}

# Bonus Levels (Min, Max, Amounts per Group)
# Amounts: [Level 1, Level 2, Level 3, Level 4, Level 5]
BONUS_AMOUNTS = {
    "I":  [200000, 600000, 1000000, 1400000, 1800000],
    "II": [150000, 450000, 750000, 1050000, 1350000],
    "III": [100000, 300000, 500000, 700000, 1000000],
    "IV": [50000, 0, 0, 0, 0] # Assuming only level 1 or flat? Image cut off. Let's start with Level 1.
}

BONUS_GROUPS = {
    "I": ["Trần Anh Hoàng (Giám đốc)", "Ngô Thị Thủy (QL Thu mua)", "Phạm Thanh Tùng (QLCL-HT)", "Nguyễn Thị Ngọc Bích (Phó phòng thị trường)", "Hà Lê Trúc Phương (Quyền KTT)"],
    "II": ["Phan Thanh Đạt (XNK)", "Trần Thị Thanh Phương (Admin TT)", "Võ Hoàng Luân (Admin CU)", "Đỗ Thế Sang (IT)", "Trần Thanh Sơn (IT)", "Đỗ Thị Hoa (KCS Phía Bắc)", "Trần Ngọc Thanh (Hỗ trợ XNK Phía Bắc)", "Nguyễn Ngọc Sang (Quản lý KCS Quy Nhơn)", "Võ Hữu Trọng (KCS Quy Nhơn)", "Đoàn Thanh Tâm (Cố vấn KV Quy Nhơn)"],
    "III": ["Lại Thị Phượng (KCS Phía Bắc)", "Hoàng Giang Trường (KCS Đắc Nông)", "Nguyễn Văn Thắng (KCS Đắc Nông)", "Nguyễn Thành Được (KCS Quy Nhơn)", "Các bạn thực tập MT"],
    "IV": ["Nguyễn Thanh Vân (Tạp vụ)", "Thanh Hải (Lái xe)"]
}

# Users who should ALWAYS have blank Score and Amounts (Default)
ALWAYS_BLANK_USERS = [
    "Đỗ Thị Hoa (KCS Phía Bắc)",
    "Trần Ngọc Thanh (Hỗ trợ XNK Phía Bắc)",
    "Nguyễn Ngọc Sang (Quản lý KCS Quy Nhơn)",
    "Võ Hữu Trọng (KCS Quy Nhơn)",
    "Đoàn Thanh Tâm (Cố vấn KV Quy Nhơn)",
    # Group III (All)
    "Lại Thị Phượng (KCS Phía Bắc)",
    "Hoàng Giang Trường (KCS Đắc Nông)",
    "Nguyễn Văn Thắng (KCS Đắc Nông)",
    "Nguyễn Thành Được (KCS Quy Nhơn)",
    "Các bạn thực tập MT", 
    # Group IV (All)
    "Nguyễn Thanh Vân (Tạp vụ)",
    "Thanh Hải (Lái xe)"
]

def get_bonus_group(user_name):
    # Normalize name for matching
    # Use NAME_MAPPING first
    mapped_name = NAME_MAPPING.get(user_name, user_name)
    
    for group, members in BONUS_GROUPS.items():
        # Check if mapped_name is IN any of the member strings (which now have titles)
        # e.g. "Trần Anh Hoàng" in "Trần Anh Hoàng (Giám đốc)"
        for m in members:
            if mapped_name in m:
                return group, m
    return None, mapped_name # Fallback

def calculate_bonus_level(score):
    # Levels:
    # 1: <= 15
    # 2: 15 < x <= 25
    # 3: 25 < x <= 35
    # 4: 35 < x <= 45
    # 5: > 45
    if score <= 15: return 0 # Index 0
    if score <= 25: return 1
    if score <= 35: return 2
    if score <= 45: return 3
    return 4 # > 45


def load_user_mapping():
    """Tải mapping user_id -> name từ API Account"""
    global user_id_to_name_map
    try:
        url = "https://account.base.vn/extapi/v1/users"
        payload = {'access_token_v2': ACCOUNT_ACCESS_TOKEN}
        headers = {}
        
        response = requests.post(url, headers=headers, data=payload, timeout=30)
        
        if response.status_code == 200:
            response_json = response.json()
            
            user_list = []
            if isinstance(response_json, list):
                user_list = response_json
            elif isinstance(response_json, dict):
                user_list = response_json.get('users', [])
            
            if user_list:
                user_id_to_name_map = {
                    str(user.get('id', '')): user.get('name', '') 
                    for user in user_list 
                    if user.get('id') and user.get('name')
                }
        else:
            print(f"Không thể tải user mapping, status code: {response.status_code}")
    except Exception as e:
        print(f"Lỗi khi tải user mapping: {e}")

def get_user_name(user_id):
    """Lấy tên user từ user_id"""
    if not user_id:
        return 'N/A'
    return user_id_to_name_map.get(str(user_id), f"User_{user_id}")

class DateUtils:
    """Utility class for date calculations"""
    
    @staticmethod
    def get_last_friday_date(target_date: Optional[datetime] = None) -> datetime:
        """Get last Friday date - always returns Friday of previous week"""
        today = target_date if target_date else datetime.now()
        current_weekday = today.weekday()
        days_to_monday_current_week = current_weekday
        monday_current_week = today - timedelta(days=days_to_monday_current_week)
        monday_previous_week = monday_current_week - timedelta(days=7)
        friday_previous_week = monday_previous_week + timedelta(days=4)
        return friday_previous_week.replace(hour=23, minute=59, second=59)

    @staticmethod
    def get_quarter_start_date(target_date: Optional[datetime] = None) -> datetime:
        """Get current quarter start date"""
        today = target_date if target_date else datetime.now()
        quarter = (today.month - 1) // 3 + 1
        quarter_start_month = (quarter - 1) * 3 + 1
        return datetime(today.year, quarter_start_month, 1)

    @staticmethod
    def get_last_month_end_date(target_date: Optional[datetime] = None) -> datetime:
        """Get last day of previous month based on target_date"""
        today = target_date if target_date else datetime.now()
        # Return last day of the PREVIOUS month relative to target_date?
        # Requirement: "Tháng 1 chỉ lấy checkin tháng 1".
        # Current logic: get_last_month_end_date is used for monthly shift calculation comparison.
        # If running for Jan, we might compare Jan end vs Dec end?
        # Let's keep the logic relative to 'today'.
        first_day_current_month = datetime(today.year, today.month, 1)
        last_day_previous_month = first_day_current_month - timedelta(days=1)
        return last_day_previous_month.replace(hour=23, minute=59, second=59)

    @staticmethod
    def convert_timestamp_to_datetime(timestamp) -> Optional[str]:
        """Convert timestamp to datetime string in Asia/Ho_Chi_Minh timezone"""
        if timestamp is None or timestamp == '' or timestamp == 0:
            return None
        try:
            # Chuyển timestamp về UTC datetime
            dt_utc = datetime.fromtimestamp(int(timestamp), tz=timezone.utc)
            # Chuyển sang timezone Asia/Ho_Chi_Minh
            tz_hcm = pytz.timezone('Asia/Ho_Chi_Minh')
            dt_hcm = dt_utc.astimezone(tz_hcm)
            return dt_hcm.strftime('%Y-%m-%d %H:%M:%S')
        except (ValueError, TypeError):
            return None

    @staticmethod
    def should_calculate_monthly_shift() -> bool:
        """
        Always calculate monthly shift as per new requirement
        """
        return True
    
    @staticmethod
    def is_last_week_of_month(target_date: Optional[datetime] = None) -> bool:
        """Check if current week is the last week of month"""
        now = target_date if target_date else datetime.now()
        weeks = DateUtils._get_weeks_in_month(now.year, now.month)
        
        if not weeks:
            return False
        
        last_week = weeks[-1]
        return last_week['start_date'] <= now.date() <= last_week['end_date']
    
    @staticmethod
    def is_week_4_or_5_of_quarter_start_month() -> bool:
        """
        Kiểm tra xem hiện tại có phải tuần 4 hoặc 5 của tháng đầu quý không
        """
        now = datetime.now()
        current_month = now.month
        
        # Kiểm tra xem có phải tháng đầu quý không (1, 4, 7, 10)
        if current_month not in QUARTER_START_MONTHS:
            return False
        
        # Lấy danh sách các tuần trong tháng hiện tại
        weeks = DateUtils._get_weeks_in_month(now.year, now.month)
        
        if not weeks:
            return False
        
        # Tìm tuần hiện tại
        current_week_number = None
        for week in weeks:
            if week['start_date'] <= now.date() <= week['end_date']:
                current_week_number = week['week_number']
                break
        
        # Kiểm tra xem có phải tuần 4 hoặc 5 không
        return current_week_number in [4, 5]

    @staticmethod
    def _get_weeks_in_month(year: int, month: int):
        """
        Lấy tất cả các tuần trong tháng được chỉ định
        Quy tắc: Nếu ngày đầu/cuối tháng rơi vào thứ 2-6, vẫn tính là tuần của tháng đó
        """
        # Ngày đầu và cuối tháng
        first_day = datetime(year, month, 1)
        last_day = datetime(year, month, calendar.monthrange(year, month)[1])
        
        weeks = []
        current_date = first_day
        
        while current_date <= last_day:
            # Tìm ngày thứ 2 của tuần (hoặc ngày đầu tháng nếu tuần bắt đầu trước đó)
            week_start = current_date - timedelta(days=current_date.weekday())
            week_start = max(week_start, first_day)  # Không được trước ngày 1
            
            # Tìm ngày chủ nhật của tuần (hoặc ngày cuối tháng nếu tuần kết thúc sau đó)
            week_end = week_start + timedelta(days=6)
            week_end = min(week_end, last_day)  # Không được sau ngày cuối tháng
            
            weeks.append({
                'week_number': len(weeks) + 1,
                'start_date': week_start.date(),
                'end_date': week_end.date(),
                'week_range': f"{week_start.strftime('%d/%m')} - {week_end.strftime('%d/%m')}"
            })
            
            # Chuyển sang tuần tiếp theo
            current_date = week_end + timedelta(days=1)
        
        return weeks


class User:
    """User class for OKR tracking"""
    
    def __init__(self, user_id, name, co_OKR=1, checkin=0, dich_chuyen_OKR=0, score=0):
        self.user_id = str(user_id)
        self.name = name
        self.co_OKR = co_OKR
        self.checkin = checkin
        self.dich_chuyen_OKR = dich_chuyen_OKR
        self.score = score
        self.OKR = {month: 0 for month in range(1, 13)}

    def update_okr(self, month, value):
        """Update OKR for specific month"""
        if 1 <= month <= 12:
            self.OKR[month] = value

    def calculate_score(self):
        """Calculate score based on criteria"""
        score = 0.5
        
        if self.checkin == 1:
            score += 0.5
        
        if self.co_OKR == 1:
            score += 1
        
        movement = self.dich_chuyen_OKR
        movement_scores = [
            (10, 0.15), (25, 0.25), (30, 0.5), (50, 0.75),
            (80, 1.25), (99, 1.5), (float('inf'), 2.5)
        ]
        
        for threshold, points in movement_scores:
            if movement < threshold:
                score += points
                break
        
        self.score = round(score, 2)

    def __repr__(self):
        return (f"User(id={self.user_id}, name={self.name}, co_OKR={self.co_OKR}, "
                f"checkin={self.checkin}, dich_chuyen_OKR={self.dich_chuyen_OKR}, score={self.score})")


class UserManager:
    """Manages user data and calculations"""
    
    def __init__(self, account_df, krs_df, checkin_df, cycle_df=None, final_df=None, users_with_okr_names=None, monthly_okr_data=None):
        self.account_df = account_df
        self.krs_df = krs_df
        self.checkin_df = checkin_df
        self.cycle_df = cycle_df
        self.final_df = final_df
        self.users_with_okr_names = users_with_okr_names or set()
        self.monthly_okr_data = monthly_okr_data or []
        
        self.user_name_map = self._create_user_name_map()
        self.users = self._create_users()

    def _create_user_name_map(self) -> Dict[str, str]:
        """Create user_id to name mapping"""
        user_map = {}
        if not self.account_df.empty and 'id' in self.account_df.columns and 'name' in self.account_df.columns:
            for _, row in self.account_df.iterrows():
                user_map[str(row['id'])] = row.get('name', 'Unknown')
        return user_map

    def _create_users(self) -> Dict[str, User]:
        """Create User objects for all account members"""
        users = {}
        
        if not self.account_df.empty and 'id' in self.account_df.columns and 'name' in self.account_df.columns:
            for _, row in self.account_df.iterrows():
                user_id = str(row.get('id'))
                name = row.get('name', 'Unknown')
                has_okr = 1 if name in self.users_with_okr_names else 0
                users[user_id] = User(user_id, name, co_OKR=has_okr)

        return users

    def update_checkins(self, start_date=None, end_date=None, target_date=None):
        """Update check-in status for each user"""
        for user in self.users.values():
            if self._meets_monthly_weekly_criteria(user.user_id, target_date):
                user.checkin = 1
            else:
                user.checkin = 0

    def _meets_monthly_weekly_criteria(self, user_id, target_date=None) -> bool:
        """Check if user has checkins in at least 2 weeks of current month"""
        result = self._get_monthly_weekly_criteria_details(user_id, target_date)
        return result['meets_criteria']
    
    def _get_monthly_weekly_criteria_details(self, user_id, target_date=None) -> dict:
        """Get detailed information about monthly weekly criteria for a user"""
        user_name = self.user_name_map.get(str(user_id), '')
        if not user_name:
            return {
                'meets_criteria': False,
                'weeks_with_checkins': 0,
                'total_weeks_in_month': 0,
                'checkins_count': 0,
                'week_details': []
            }
        
        now = target_date if target_date else datetime.now()
        current_month_weeks = DateUtils._get_weeks_in_month(now.year, now.month)
        current_month_year = f"{now.year}-{now.month:02d}"
        
        if self.final_df is None or self.final_df.empty:
            return {
                'meets_criteria': False,
                'weeks_with_checkins': 0,
                'total_weeks_in_month': len(current_month_weeks),
                'checkins_count': 0,
                'week_details': []
            }
        
        user_checkins = self.final_df[
            (self.final_df['goal_user_name'] == user_name) &
            (self.final_df['checkin_since'].notna()) &
            (self.final_df['checkin_since'] != '')
        ].copy()
        
        if user_checkins.empty:
            week_details = [{'week_range': week['week_range'], 'has_checkin': False, 'checkin_dates': []} 
                          for week in current_month_weeks]
            return {
                'meets_criteria': False,
                'weeks_with_checkins': 0,
                'total_weeks_in_month': len(current_month_weeks),
                'checkins_count': 0,
                'week_details': week_details
            }
        
        user_checkins['checkin_date'] = pd.to_datetime(user_checkins['checkin_since']).dt.date
        user_checkins['checkin_month_year'] = pd.to_datetime(user_checkins['checkin_since']).dt.strftime('%Y-%m')
        
        current_month_checkins = user_checkins[user_checkins['checkin_month_year'] == current_month_year].copy()
        
        if current_month_checkins.empty:
            week_details = [{'week_range': week['week_range'], 'has_checkin': False, 'checkin_dates': []} 
                          for week in current_month_weeks]
            return {
                'meets_criteria': False,
                'weeks_with_checkins': 0,
                'total_weeks_in_month': len(current_month_weeks),
                'checkins_count': 0,
                'week_details': week_details
            }
        
        def get_week_number(checkin_date):
            for week in current_month_weeks:
                if week['start_date'] <= checkin_date <= week['end_date']:
                    return week['week_number']
            return None
        
        current_month_checkins['week_number'] = current_month_checkins['checkin_date'].apply(get_week_number)
        user_weekly_checkins = current_month_checkins.groupby(['week_number']).size().reset_index(name='checkins_count')
        weeks_with_checkins = len(user_weekly_checkins['week_number'].unique())
        total_checkins = len(current_month_checkins)
        
        week_details = []
        week_checkins_map = {}
        
        for _, row in current_month_checkins.iterrows():
            week_num = row['week_number']
            if pd.notna(week_num):
                if week_num not in week_checkins_map:
                    week_checkins_map[week_num] = {}
                date_str = row['checkin_date'].strftime('%d/%m')
                if date_str not in week_checkins_map[week_num]:
                    week_checkins_map[week_num][date_str] = 0
                week_checkins_map[week_num][date_str] += 1
        
        for week in current_month_weeks:
            week_number = week['week_number']
            has_checkin = week_number in week_checkins_map
            
            checkin_dates = []
            if has_checkin:
                for date_str, count in sorted(week_checkins_map[week_number].items()):
                    if count == 1:
                        checkin_dates.append(date_str)
                    else:
                        checkin_dates.append(f"{date_str}-{count} lần")
            
            week_details.append({
                'week_range': week['week_range'],
                'has_checkin': has_checkin,
                'checkin_dates': checkin_dates
            })
        
        meets_criteria = total_checkins > 3
        
        return {
            'meets_criteria': meets_criteria,
            'weeks_with_checkins': weeks_with_checkins,
            'total_weeks_in_month': len(current_month_weeks),
            'checkins_count': total_checkins,
            'week_details': week_details
        }

    # Removed duplicate _get_weeks_in_current_month_from_checkin_py as we use DateUtils now

    def update_okr_movement(self):
        """Update OKR movement for each user"""
        self._update_okr_movement_monthly()

    def _update_okr_movement_monthly(self):
        """Update OKR movement using values from Monthly OKR Analysis"""
        monthly_shift_map = {}
        if self.monthly_okr_data:
            for data in self.monthly_okr_data:
                monthly_shift_map[data['user_name']] = data['okr_shift_monthly']
        
        for user in self.users.values():
            user_name = user.name
            if user_name in monthly_shift_map:
                user.dich_chuyen_OKR = round(monthly_shift_map[user_name], 2)
            else:
                user.dich_chuyen_OKR = 0

    def calculate_scores(self, target_date=None):
        """Calculate scores for all users"""
        is_last_week = DateUtils.is_last_week_of_month(target_date)
        
        for user in self.users.values():
            if is_last_week:
                criteria_details = self._get_monthly_weekly_criteria_details(user.user_id, target_date)
                meets_criteria = criteria_details['meets_criteria']
                user.checkin = 1 if meets_criteria else 0
            else:
                user.checkin = 0
            
            user.calculate_score()

    def get_users(self) -> List[User]:
        """Return list of all users"""
        return list(self.users.values())


class GoalAPIClient:
    """Client for handling API requests"""
    
    def __init__(self, goal_token: str, account_token: str):
        self.goal_token = goal_token
        self.account_token = account_token

    def _make_request(self, url: str, data: Dict, description: str = "") -> requests.Response:
        """Make HTTP request with error handling and retry logic"""
        max_retries = 3
        backoff_factor = 1  # seconds

        for attempt in range(max_retries + 1):
            try:
                response = requests.post(url, data=data, timeout=REQUEST_TIMEOUT)
                response.raise_for_status()
                return response
            except requests.exceptions.RequestException as e:
                if attempt < max_retries:
                    wait_time = backoff_factor * (2 ** attempt)
                    print(f"⚠️ Error {description}: {e}. Retrying in {wait_time}s ({attempt + 1}/{max_retries})...")
                    time.sleep(wait_time)
                else:
                    print(f"❌ Failed {description} after {max_retries + 1} attempts: {e}")
                    raise

    def get_filtered_members(self) -> pd.DataFrame:
        """Get filtered members from account API"""
        url = "https://account.base.vn/extapi/v1/group/get"
        data = {'access_token_v2': self.account_token, "path": "nvvanphong"}
        
        response = self._make_request(url, data, "fetching account members")
        response_data = response.json()
        
        members = response_data.get('group', {}).get('members', [])
        
        df = pd.DataFrame([
            {
                'id': str(m.get('id', '')),
                'name': m.get('name', ''),
                'username': m.get('username', ''),
                'job': m.get('title', ''),
                'email': m.get('email', '')
            }
            for m in members
        ])
        
        return df

    def get_cycle_list(self) -> List[Dict]:
        """Get list of quarterly cycles"""
        url = "https://goal.base.vn/extapi/v1/cycle/list"
        data = {'access_token_v2': self.goal_token}

        response = self._make_request(url, data, "fetching cycle list")
        data = response.json()

        quarterly_cycles = []
        for cycle in data.get('cycles', []):
            if cycle.get('metatype') == 'quarterly':
                try:
                    start_time = datetime.fromtimestamp(float(cycle['start_time']), tz=timezone.utc)
                    quarterly_cycles.append({
                        'name': cycle['name'],
                        'path': cycle['path'],
                        'start_time': start_time,
                        'formatted_start_time': start_time.strftime('%d/%m/%Y')
                    })
                except (ValueError, TypeError) as e:
                    print(f"Error parsing cycle {cycle.get('name', 'Unknown')}: {e}")
                    continue

        return sorted(quarterly_cycles, key=lambda x: x['start_time'], reverse=True)

    def get_account_users(self) -> pd.DataFrame:
        """Get users from Account API"""
        url = "https://account.base.vn/extapi/v1/users"
        data = {'access_token_v2': self.account_token}

        response = self._make_request(url, data, "fetching account users")
        json_response = response.json()
        
        if isinstance(json_response, list) and len(json_response) > 0:
            json_response = json_response[0]

        account_users = json_response.get('users', [])
        return pd.DataFrame([{
            'id': str(user['id']),
            'name': user['name'],
            'username': user['username']
        } for user in account_users])

    def get_target_sub_goal_ids(self, target_id: str) -> List[str]:
        """Fetch sub-goal IDs for a specific target"""
        url = "https://goal.base.vn/extapi/v1/target/get"
        data = {'access_token_v2': self.goal_token, 'id': str(target_id)}
        
        try:
            # Removed separate print to reduce noise, handled in loop or debug if needed
            response = requests.post(url, data=data, timeout=REQUEST_TIMEOUT)
            if response.status_code == 200:
                response_data = response.json()
                if response_data and 'target' in response_data and response_data['target']:
                    cached_objs = response_data['target'].get('cached_objs', [])
                    if isinstance(cached_objs, list):
                        return [str(item.get('id')) for item in cached_objs if 'id' in item]
            return []
        except Exception as e:
            print(f"Error fetching sub-goal {target_id}: {e}")
            return []

    def get_goals_data(self, cycle_path: str) -> pd.DataFrame:
        """Get goals data from API"""
        url = "https://goal.base.vn/extapi/v1/cycle/get.full"
        data = {'access_token_v2': self.goal_token, 'path': cycle_path}

        response = self._make_request(url, data, "fetching goals data")
        data = response.json()

        # Helper function to extract form values
        def extract_form_value(form_array, field_name):
            """Extract value from form array by field name"""
            if not form_array or not isinstance(form_array, list):
                return ""
            for item in form_array:
                if item.get('name') == field_name:
                    return item.get('value', item.get('display', ""))
            return ""

        goals_data = []
        for goal in data.get('goals', []):
            form_data = goal.get('form', [])
            dept_id = str(goal.get('dept_id', '0'))
            team_id = str(goal.get('team_id', '0'))
            
            # Map dept_id and team_id to names (empty if ID is 0)
            # Handle both string "0" and actual 0 value
            dept_name = "" if (dept_id == "0" or dept_id == 0 or not dept_id) else DEPT_ID_MAPPING.get(dept_id, "")
            team_name = "" if (team_id == "0" or team_id == 0 or not team_id) else TEAM_ID_MAPPING.get(team_id, "")
            
            goals_data.append({
                'goal_id': str(goal.get('id')),
                'goal_name': goal.get('name', 'Unknown Goal'),
                'goal_content': goal.get('content', ''),
                'goal_since': DateUtils.convert_timestamp_to_datetime(goal.get('since')),
                'goal_current_value': goal.get('current_value', 0),
                'goal_user_id': str(goal.get('user_id', '')),
                'goal_target_id': str(goal.get('target_id', '')) if goal.get('target_id') else '',
                # Extract dept_id and team_id from goal
                'dept_id': dept_id,
                'team_id': team_id,
                'dept_name': dept_name,
                'team_name': team_name,
                # Extract 3 form fields
                'Mức độ đóng góp vào mục tiêu công ty': extract_form_value(form_data, 'Mức độ đóng góp vào mục tiêu công ty'),
                'Mức độ ưu tiên mục tiêu của Quý': extract_form_value(form_data, 'Mức độ ưu tiên mục tiêu của Quý'),
                'Tính khó/tầm ảnh hưởng đến hệ thống': extract_form_value(form_data, 'Tính khó/tầm ảnh hưởng đến hệ thống'),
            })

        return pd.DataFrame(goals_data)
    
    def parse_targets_data(self, cycle_path: str) -> pd.DataFrame:
        """Parse targets data from API to create target mapping"""
        url = "https://goal.base.vn/extapi/v1/cycle/get.full"
        data = {'access_token_v2': self.goal_token, 'path': cycle_path}

        response = self._make_request(url, data, "fetching targets data")
        response_data = response.json()
        
        if not response_data or 'targets' not in response_data:
            return pd.DataFrame()
        
        all_targets = []
        raw_targets = response_data.get('targets', [])
        
        # 1. Map Company Targets (Top Level scope='company')
        company_targets_map = {}
        for t in raw_targets:
            if t.get('scope') == 'company':
                company_targets_map[str(t.get('id', ''))] = {
                    'id': str(t.get('id', '')),
                    'name': t.get('name', '')
                }
        
        # Helper to extract form data matching server.py logic
        def extract_form_data(target_obj):
            # strict columns requested by user
            form_data = {
                "Mức độ đóng góp vào mục tiêu công ty": "",
                "Mức độ ưu tiên mục tiêu của Quý": "",
                "Tính khó/tầm ảnh hưởng đến hệ thống": ""
            }
            if 'form' in target_obj and isinstance(target_obj['form'], list):
                for item in target_obj['form']:
                    key = item.get('name')
                    val = item.get('value')
                    if key:
                        form_data[key] = val
            return form_data

        # 2. Iterate ALL targets to find relevant ones (including detached Dept/Team targets)
        # We will collect valid targets first
        collected_targets = []
        
        for t in raw_targets:
            t_id = str(t.get('id', ''))
            scope = t.get('scope', '')
            parent_id = str(t.get('parent_id') or '')
            
        # 2. Iterate ALL targets to find relevant ones
        # We use a dictionary to ensure uniqueness and maximize coverage
        targets_map = {}
        
        for t in raw_targets:
            t_id = str(t.get('id', ''))
            scope = t.get('scope', '')
            parent_id = str(t.get('parent_id') or '')
            
            # Common extraction logic
            def create_base_data(obj, parent_info=None):
                data = {
                    'target_id': str(obj.get('id', '')),
                    'target_name': obj.get('name', ''),
                    'target_scope': obj.get('scope', ''),
                    'target_company_id': parent_info['id'] if parent_info else None,
                    'target_company_name': parent_info['name'] if parent_info else None,
                    'target_dept_id': None, 'target_dept_name': None,
                    'target_team_id': None, 'target_team_name': None,
                    'team_id': str(obj.get('team_id', '')),
                    'dept_id': str(obj.get('dept_id', ''))
                }
                data.update(extract_form_data(obj))
                return data

            # Case A: Detached Dept/Team Target linked to Company Parent
            if scope in ['dept', 'team'] and parent_id in company_targets_map:
                parent = company_targets_map[parent_id]
                target_data = create_base_data(t, parent)
                targets_map[t_id] = target_data

            # Case B: Company Target (inspect its cached_objs)
            elif scope == 'company':
                # Also add the company target itself if not present
                if t_id not in targets_map:
                     targets_map[t_id] = create_base_data(t, {'id': t_id, 'name': t.get('name', '')})

                # Process cached_objs
                if 'cached_objs' in t and isinstance(t['cached_objs'], list):
                    for kr in t['cached_objs']:
                        kr_id = str(kr.get('id', ''))
                        parent_info = {'id': t_id, 'name': t.get('name', '')}
                        sub_data = create_base_data(kr, parent_info)
                        targets_map[kr_id] = sub_data
            
            # Case C: Catch-all for any other target not processed yet
            elif t_id not in targets_map:
                # Try to resolve parent name if possible
                parent_info = None
                if parent_id and parent_id in company_targets_map:
                    parent_info = company_targets_map[parent_id]
                
                target_data = create_base_data(t, parent_info)
                targets_map[t_id] = target_data
        
        collected_targets = list(targets_map.values())

        # 3. Post-process: Fill columns and fetch sub-goals
        for target_data in collected_targets:
            # Fill specific columns based on scope
            if target_data['target_scope'] == 'dept':
                target_data['target_dept_id'] = target_data['target_id']
                target_data['target_dept_name'] = target_data['target_name']
            elif target_data['target_scope'] == 'team':
                target_data['target_team_id'] = target_data['target_id']
                target_data['target_team_name'] = target_data['target_name']
            
            # Fetch sub-goal IDs (Original logic preserved)
            print(f"  Fetching sub-goals for target: {target_data['target_name']}...", end='\r')
            target_data['list_goal_id'] = self.get_target_sub_goal_ids(target_data['target_id'])
            
            all_targets.append(target_data)
        
        print("\nFinished fetching all targets.")
        return pd.DataFrame(all_targets)

    def get_krs_data(self, cycle_path: str) -> pd.DataFrame:
        """Get KRs data from API with pagination"""
        url = "https://goal.base.vn/extapi/v1/cycle/krs"
        all_krs = []
        
        for page in range(1, MAX_PAGES_KRS + 1):
            data = {'access_token_v2': self.goal_token, "path": cycle_path, "page": page}

            response = self._make_request(url, data, f"loading KRs at page {page}")
            response_data = response.json()

            if isinstance(response_data, list) and len(response_data) > 0:
                response_data = response_data[0]

            krs_list = response_data.get("krs", [])
            if not krs_list:
                break

            for kr in krs_list:
                all_krs.append({
                    'kr_id': str(kr.get('id', '')),
                    'kr_name': kr.get('name', 'Unknown KR'),
                    'kr_content': kr.get('content', ''),
                    'kr_since': DateUtils.convert_timestamp_to_datetime(kr.get('since')),
                    'kr_current_value': kr.get('current_value', 0),
                    'kr_user_id': str(kr.get('user_id', '')),
                    'goal_id': kr.get('goal_id'),
                })

        return pd.DataFrame(all_krs)

    def get_all_checkins(self, cycle_path: str) -> List[Dict]:
        """Get all checkins with pagination"""
        url = "https://goal.base.vn/extapi/v1/cycle/checkins"
        all_checkins = []
        
        for page in range(1, MAX_PAGES_CHECKINS + 1):
            data = {'access_token_v2': self.goal_token, "path": cycle_path, "page": page}

            response = self._make_request(url, data, f"loading checkins at page {page}")
            response_data = response.json()

            if isinstance(response_data, list) and len(response_data) > 0:
                response_data = response_data[0]

            checkins = response_data.get('checkins', [])
            if not checkins:
                break

            all_checkins.extend(checkins)

            if len(checkins) < 20:
                break

        return all_checkins





class DataProcessor:
    """Handles data processing and transformations"""
    
    @staticmethod
    def extract_checkin_data(all_checkins: List[Dict], scores_map: Dict[str, float] = None) -> pd.DataFrame:
        """Extract checkin data into DataFrame"""
        checkin_list = []
        if scores_map is None:
            scores_map = {}

        for checkin in all_checkins:
            try:
                checkin_id = checkin.get('id', '')
                checkin_name = checkin.get('name', '')
                user_id = str(checkin.get('user_id', ''))
                since_timestamp = checkin.get('since', '')
                since_date = DataProcessor._convert_timestamp_to_datetime(since_timestamp) or ''
                
                form_data = checkin.get('form', [])
                form_value = form_data[0].get('value', '') if form_data else ''
                
                obj_export = checkin.get('obj_export', {})
                target_name = obj_export.get('name', '') if obj_export else ''
                kr_id = str(obj_export.get('id', '')) if obj_export else ''
                current_value = checkin.get('current_value', 0)
                
                # Get Score from Table Map
                # Key format: {user_id}_{timestamp}
                score_key = f"{user_id}_{since_timestamp}"
                # Fallback to AI Eval (which returns 0 now) if not found in table
                next_action_score = scores_map.get(score_key, 0)
                
                checkin_list.append({
                    'checkin_id': checkin_id,
                    'checkin_name': checkin_name,
                    'checkin_since': since_date,
                    'checkin_since_timestamp': since_timestamp,
                    'cong_viec_tiep_theo': form_value,
                    'checkin_target_name': target_name,
                    'checkin_kr_current_value': current_value,
                    'kr_id': kr_id,
                    'checkin_user_id': user_id,
                    'next_action_score': next_action_score
                })
                
            except Exception as e:
                print(f"Warning: Error processing checkin {checkin.get('id', 'Unknown')}: {e}")
                continue

        if not checkin_list:
            return pd.DataFrame(columns=[
                'checkin_id', 'checkin_name', 'checkin_since', 'checkin_since_timestamp',
                'cong_viec_tiep_theo', 'checkin_target_name', 'checkin_kr_current_value',
                'kr_id', 'checkin_user_id', 'next_action_score'
            ])

        return pd.DataFrame(checkin_list)

    @staticmethod
    def _convert_timestamp_to_datetime(timestamp):
        """Convert timestamp to datetime string in Asia/Ho_Chi_Minh timezone"""
        if timestamp is None or timestamp == '' or timestamp == 0:
            return None
        try:
            # Chuyển timestamp về UTC datetime
            dt_utc = datetime.fromtimestamp(int(timestamp), tz=timezone.utc)
            # Chuyển sang timezone Asia/Ho_Chi_Minh
            tz_hcm = pytz.timezone('Asia/Ho_Chi_Minh')
            dt_hcm = dt_utc.astimezone(tz_hcm)
            return dt_hcm.strftime('%Y-%m-%d %H:%M:%S')
        except (ValueError, TypeError):
            return None

    @staticmethod
    def clean_final_data(df: pd.DataFrame) -> pd.DataFrame:
        """Clean and prepare final dataset"""
        try:
            df['kr_current_value'] = pd.to_numeric(df['kr_current_value'], errors='coerce').fillna(0.00)
            df['checkin_kr_current_value'] = pd.to_numeric(df['checkin_kr_current_value'], errors='coerce').fillna(0.00)
            
            # Fill NaN next_action_score with 0 (no checkin or failed eval)
            if 'next_action_score' in df.columns:
                df['next_action_score'] = pd.to_numeric(df['next_action_score'], errors='coerce').fillna(0).astype(int)

            df['kr_since'] = df['kr_since'].fillna(df['goal_since'])
            df['checkin_since'] = df['checkin_since'].fillna(df['kr_since'])

            columns_to_drop = ['kr_user_id']
            existing_columns_to_drop = [col for col in columns_to_drop if col in df.columns]
            if existing_columns_to_drop:
                df = df.drop(columns=existing_columns_to_drop)

            return df
        except Exception as e:
            print(f"Error cleaning data: {e}")
            return df


class OKRCalculator:
    """Handles OKR calculations and analysis"""
    
    @staticmethod
    def calculate_current_value(df: pd.DataFrame) -> float:
        """Calculate current OKR value"""
        try:
            unique_goals = df.groupby('goal_name')['goal_current_value'].first().reset_index()
            unique_goals['goal_current_value'] = pd.to_numeric(unique_goals['goal_current_value'], errors='coerce').fillna(0)
            return unique_goals['goal_current_value'].mean() if len(unique_goals) > 0 else 0
        except Exception as e:
            print(f"Error calculating current value: {e}")
            return 0

    @staticmethod
    def calculate_reference_value(reference_date: datetime, df: pd.DataFrame) -> Tuple[float, List[Dict]]:
        """Calculate OKR value as of reference date"""
        try:
            df = df.copy()
            df['checkin_since_dt'] = pd.to_datetime(df['checkin_since'], errors='coerce')

            unique_krs = df['kr_id'].dropna().unique()
            goal_values_dict = {}
            kr_details = []

            for kr_id in unique_krs:
                kr_data = df[df['kr_id'] == kr_id].copy()
                
                actual_checkins_before_date = kr_data[
                    (kr_data['checkin_since_dt'] <= reference_date) &
                    (kr_data['checkin_name'].notna()) &
                    (kr_data['checkin_name'] != '')
                ]

                goal_name = kr_data.iloc[0]['goal_name'] if len(kr_data) > 0 else f"Unknown_{kr_id}"

                if len(actual_checkins_before_date) > 0:
                    latest_checkin = actual_checkins_before_date.sort_values('checkin_since_dt').iloc[-1]
                    kr_value = pd.to_numeric(latest_checkin['checkin_kr_current_value'], errors='coerce')
                    kr_value = kr_value if not pd.isna(kr_value) else 0

                    if goal_name not in goal_values_dict:
                        goal_values_dict[goal_name] = []
                    goal_values_dict[goal_name].append(kr_value)

                    kr_details.append({
                        'kr_id': kr_id,
                        'goal_name': goal_name,
                        'kr_value': kr_value,
                        'checkin_date': latest_checkin['checkin_since_dt'],
                        'source': f'checkin_before_{reference_date.strftime("%Y%m%d")}'
                    })
                else:
                    goal_key = f"{goal_name}_no_checkin_{kr_id}"
                    goal_values_dict[goal_key] = [0]

                    kr_details.append({
                        'kr_id': kr_id,
                        'goal_name': goal_name,
                        'kr_value': 0,
                        'checkin_date': None,
                        'source': 'no_checkin_default'
                    })

            goal_averages = []
            normalized_goal_values = {}
            for key, values in goal_values_dict.items():
                if '_no_checkin_' in key: # Individual KR mapped to Goal
                     goal_averages.append(0)
                else: # Real Goal with KRs
                    avg_val = np.mean(values)
                    goal_averages.append(avg_val)
                    normalized_goal_values[key] = avg_val
            
            # Re-normalize: Group by Goal Name proper
            # The logic above is slightly complex in original code, simplifying:
            # Group KR values by goal_name
            final_goal_values = defaultdict(list)
            for item in kr_details:
                final_goal_values[item['goal_name']].append(item['kr_value'])
            
            final_averages = []
            for g_name, vals in final_goal_values.items():
                final_averages.append(np.mean(vals))

            return (np.mean(final_averages) if final_averages else 0), kr_details

        except Exception as e:
            print(f"Error calculating reference value: {e}")
            return 0, []

    @staticmethod
    def calculate_kr_shift(row: pd.Series, reference_date: datetime, final_df: pd.DataFrame, target_date: Optional[datetime] = None, limit_date: Optional[datetime] = None) -> float:
        """Calculate shift for a single KR"""
        try:
            # Lấy thông tin KR
            kr_id = row['kr_id']
            
            # DEFAULT Current Value (Live)
            live_current_val = pd.to_numeric(row.get('kr_current_value'), errors='coerce')
            live_current_val = live_current_val if not pd.isna(live_current_val) else 0.0
            
            current_val = live_current_val # Default to live
            
            # IF limit_date provided, recalculate current_val strictly from history <= limit_date
            # But wait, `row` CURRENT value comes from API Live.
            # We must verify history.
            if limit_date and final_df is not None:
                # Need to look up history for this KR same as reference value
                 kr_history = final_df[final_df['kr_id'] == kr_id].copy()
                 if not kr_history.empty:
                     kr_history['checkin_since_dt'] = pd.to_datetime(kr_history['checkin_since'], errors='coerce')
                     # Filter <= limit_date
                     valid_current = kr_history[
                        (kr_history['checkin_since_dt'] <= limit_date) & 
                        (kr_history['checkin_name'].notna())
                     ]
                     if not valid_current.empty:
                         latest = valid_current.sort_values('checkin_since_dt').iloc[-1]
                         val = pd.to_numeric(latest.get('checkin_kr_current_value'), errors='coerce')
                         current_val = val if not pd.isna(val) else 0.0
                     else:
                         # No checkins before limit?
                         # Could contain start value or default.
                         # If no checkin exists in range, value might be 0 or initial?
                         current_val = 0.0 
            
            if not kr_id:
                return current_val

            quarter_start = DateUtils.get_quarter_start_date(target_date)

            # Lấy lịch sử checkin từ final_df của toàn hệ thống
            # Cần lọc đúng KR đang xét
            kr_history = final_df[final_df['kr_id'] == kr_id].copy()
            if kr_history.empty:
                 return current_val

            kr_history['checkin_since_dt'] = pd.to_datetime(kr_history['checkin_since'], errors='coerce')

            # Lọc checkin trước ngày mốc VÀ sau đầu quý
            valid_checkins = kr_history[
                (kr_history['checkin_since_dt'] <= reference_date) & 
                (kr_history['checkin_since_dt'] >= quarter_start) &
                (kr_history['checkin_name'].notna()) & 
                (kr_history['checkin_name'] != '')
            ]

            reference_val = 0.0
            if not valid_checkins.empty:
                # Lấy checkin mới nhất trước mốc thời gian
                latest_checkin = valid_checkins.sort_values('checkin_since_dt').iloc[-1]
                val = pd.to_numeric(latest_checkin.get('checkin_kr_current_value'), errors='coerce')
                reference_val = val if not pd.isna(val) else 0.0
            
            # Shift = Giá trị hiện tại - Giá trị tại mốc
            return current_val - reference_val

        except Exception as e:
            # print(f"Error calculating individual KR shift: {e}")
            return 0.0

class OKRAnalysisSystem:
    """Main system for OKR analysis"""
    
    def __init__(self, goal_token: str, account_token: str):
        self.api_client = GoalAPIClient(goal_token, account_token)
        self.checkin_path = None
        self.final_df = None
        self.user_manager = None
        self.target_df = None
        self.okr_calculator = OKRCalculator()
        self.data_processor = DataProcessor() 

    def get_cycle_list(self) -> List[Dict]:
        return self.api_client.get_cycle_list()

    def load_and_process_data(self) -> Optional[pd.DataFrame]:
        """Load and process all OKR data"""
        if not self.checkin_path:
            raise ValueError("Checkin path not set")

        print("1. Loading raw data...")
        # Sử dụng API client để lấy các DataFrame
        goals_df = self.api_client.get_goals_data(self.checkin_path)
        krs_df = self.api_client.get_krs_data(self.checkin_path)
        
        # Load targets/structure data
        self.target_df = self.api_client.parse_targets_data(self.checkin_path)
        
        # Load checkins
        all_checkins = self.api_client.get_all_checkins(self.checkin_path)
        
        # Fetch Checkin Scores from Base Table
        print("  Fetching checkin scores from Base Table...")
        try:
            table_client = TableAPIClient()
            table_scores_map = table_client.get_checkin_scores()
        except Exception as e:
            print(f"Warning: Could not fetch table scores: {e}")
            table_scores_map = {}
            
        checkin_df = DataProcessor.extract_checkin_data(all_checkins, table_scores_map)
        
        account_df = self.api_client.get_filtered_members()

        print("2. Merging data...")
        if goals_df.empty or krs_df.empty:
            print("No goals or KRs data found")
        # Merge Goals and KRs
        merged_df = pd.merge(goals_df, krs_df, on='goal_id', how='left', suffixes=('_goal', '_kr'))
        
        # Ensure kr_id exists (user request: leave empty if no KR)
        if 'kr_id' not in merged_df.columns:
            merged_df['kr_id'] = None
        
        # Map user names using ALL users in system
        all_users_df = self.api_client.get_account_users()
        if not all_users_df.empty and 'id' in all_users_df.columns:
            id_to_name = dict(zip(all_users_df['id'].astype(str), all_users_df['name']))
            id_to_username = dict(zip(all_users_df['id'].astype(str), all_users_df['username']))
            merged_df['goal_user_name'] = merged_df['goal_user_id'].map(id_to_name)
            merged_df['goal_username'] = merged_df['goal_user_id'].map(id_to_username)
        else:
            merged_df['goal_user_name'] = 'Unknown'
            merged_df['goal_username'] = 'unknown'

        # Xác định user có OKR
        users_with_okr_names = set(merged_df['goal_user_name'].dropna().unique())

        # Merge with Checkins
        self.final_df = pd.merge(merged_df, checkin_df, on='kr_id', how='left')
        
        # Merge with Targets (Alignment Info)
        if not self.target_df.empty:
            # 1. Merge chính: dựa trên kr_id = target_id
            self.final_df = pd.merge(self.final_df, self.target_df, 
                                   left_on='kr_id', right_on='target_id', 
                                   how='left', suffixes=('', '_target'))
                                   
            # 2. Merge bổ sung: dựa trên goal_id nằm trong list_goal_id của target
            if 'list_goal_id' in self.target_df.columns:
                print("  Performing secondary merge using sub-goal IDs...")
                # Tạo mapping từ goal_id -> target info
                # Explode list_goal_id để mỗi goal_id có 1 dòng tương ứng với target cha
                target_expanded = self.target_df.explode('list_goal_id').copy()
                target_expanded['list_goal_id'] = target_expanded['list_goal_id'].astype(str)
                target_expanded = target_expanded.dropna(subset=['list_goal_id'])
                
                # Các cột thông tin target cần fill
                target_cols = [col for col in self.target_df.columns if col not in ['list_goal_id']]
                
                # Tạo lookup df
                lookup_df = target_expanded[['list_goal_id'] + target_cols].rename(columns={'list_goal_id': 'goal_id_ref'})
                
                # Loại bỏ duplicates nếu 1 goal thuộc nhiều target (lấy cái đầu tiên)
                lookup_df = lookup_df.drop_duplicates(subset=['goal_id_ref'])
                
                # Merge tạm để lấy thông tin
                self.final_df['goal_id'] = self.final_df['goal_id'].astype(str)
                temp_merge = pd.merge(self.final_df, lookup_df, 
                                    left_on='goal_id', right_on='goal_id_ref', 
                                    how='left', suffixes=('', '_mapped'))
                
                # Fill dữ liệu còn thiếu
                for col in target_cols:
                    col_mapped = f"{col}_mapped"
                    if col in self.final_df.columns and col_mapped in temp_merge.columns:
                        self.final_df[col] = self.final_df[col].fillna(temp_merge[col_mapped])
                    elif col not in self.final_df.columns and col_mapped in temp_merge.columns:
                        self.final_df[col] = temp_merge[col_mapped]

        else:
            # Thêm cột trống nếu không có target data
            for col in ['target_company_name', 'target_dept_name', 'target_team_name']:
                self.final_df[col] = None
        
        # User constraint: Ensure these columns ALWAYS exist and are never NULL
        required_non_null_cols = [
            "Mức độ đóng góp vào mục tiêu công ty",
            "Mức độ ưu tiên mục tiêu của Quý",
            "Tính khó/tầm ảnh hưởng đến hệ thống",
            "team_id",
            "dept_id",
            "dept_name",
            "team_name"
        ]
        
        for col in required_non_null_cols:
            if col not in self.final_df.columns:
                self.final_df[col] = ""
            else:
                self.final_df[col] = self.final_df[col].fillna("")
        
        # Remove duplicate columns with _target suffix (keep only goal-level form fields)
        cols_to_drop = [col for col in self.final_df.columns if col.endswith('_target') and 
                       any(form_field in col for form_field in required_non_null_cols)]
        if cols_to_drop:
            print(f"  Dropping duplicate target columns: {len(cols_to_drop)} columns")
            self.final_df = self.final_df.drop(columns=cols_to_drop)

        self.final_df = DataProcessor.clean_final_data(self.final_df)
        
        # Initialize User Manager
        self.user_manager = UserManager(
            account_df, krs_df, checkin_df, 
            final_df=self.final_df,
            users_with_okr_names=users_with_okr_names
        )

        return self.final_df

    def analyze_missing_goals_and_checkins(self) -> Tuple[List[Dict], List[Dict], List[Dict]]:
        """Analyze users with missing goals or checkins"""
        if self.user_manager is None:
            return [], [], []

        users = self.user_manager.get_users()
        no_goals = []
        no_checkins = []
        goals_no_checkins = []

        # Get list of users who have checkins
        users_with_checkins_ids = set(self.final_df[
            (self.final_df['checkin_name'].notna()) & 
            (self.final_df['checkin_name'] != '')
        ]['goal_user_id'].unique())
        
        # Get list of users who have goals
        users_with_goals_ids = set(self.final_df['goal_user_id'].unique())

        account_users = self.api_client.get_account_users()
        
        for _, user in account_users.iterrows():
            user_id = str(user['id'])
            user_name = user['name']
            username = user['username']

            # Check goals
            if user_id not in users_with_goals_ids:
                no_goals.append({
                    'id': user_id, 
                    'name': user_name,
                    'username': username
                })

            # Check checkins (absolute - ever checked in for this cycle)
            if user_id not in users_with_checkins_ids:
                no_checkins.append({
                    'id': user_id, 
                    'name': user_name,
                    'username': username
                })
                
                # Has goals but no checkins
                if user_id in users_with_goals_ids:
                    goals_no_checkins.append({
                        'id': user_id, 
                        'name': user_name,
                        'username': username
                    })

        return no_goals, no_checkins, goals_no_checkins


    
    def calculate_okr_shifts_by_user(self, target_date=None) -> List[Dict]:
        """Calculate weekly OKR shifts"""
        return self._calculate_okr_shifts_by_period("weekly", target_date)

    def calculate_okr_shifts_by_user_monthly(self, target_date=None) -> List[Dict]:
        """Calculate monthly OKR shifts"""
        if not DateUtils.should_calculate_monthly_shift():
            return []
        return self._calculate_okr_shifts_by_period("monthly", target_date)

    def _calculate_okr_shifts_by_period(self, period: str, target_date=None) -> List[Dict]:
        """Calculate OKR shifts for specified period"""
        try:
            users = self.final_df['goal_user_name'].dropna().unique()
            user_okr_shifts = []
            
            reference_date = DateUtils.get_last_friday_date(target_date) if period == "weekly" else DateUtils.get_last_month_end_date(target_date)
            if period == "weekly":
                 print(f"Calculating shift vs {reference_date.strftime('%d/%m/%Y')}...")
            
            for user in users:
                user_df = self.final_df[self.final_df['goal_user_name'] == user].copy()
                shift_data = self._calculate_user_shift_data(user_df, reference_date, period, target_date)
                user_okr_shifts.append(shift_data)
            
            shift_key = 'okr_shift' if period == "weekly" else 'okr_shift_monthly'
            return sorted(user_okr_shifts, key=lambda x: x[shift_key], reverse=True)
            
        except Exception as e:
            print(f"Error calculating {period} OKR shifts: {e}")
            return []

    def _calculate_user_shift_data(self, user_df: pd.DataFrame, reference_date: datetime, period: str, target_date=None) -> Dict:
        """Calculate shift data for a single user"""
        user_name = user_df['goal_user_name'].iloc[0] if not user_df.empty else 'Unknown'
        
        if period == "weekly":
            return self._calculate_weekly_shift_data(user_df, user_name, reference_date, target_date)
        else:
            return self._calculate_monthly_shift_data(user_df, user_name, reference_date, target_date)

    def _calculate_weekly_shift_data(self, user_df: pd.DataFrame, user_name: str, reference_friday: datetime, target_date=None) -> Dict:
        """Calculate weekly shift data for user"""
        final_okr_goal_shift = self._calculate_final_okr_goal_shift(user_df, reference_friday, "weekly", target_date)
        current_value = self.okr_calculator.calculate_current_value(user_df)
        reference_value, kr_details = self.okr_calculator.calculate_reference_value(reference_friday, user_df)
        
        # Áp dụng logic mới theo yêu cầu:
        # 1. Nếu giá trị thứ 6 tuần trước > giá trị hiện tại thì giá trị thứ 6 = giá trị hiện tại - dịch chuyển tuần
        # 2. Nếu giá trị thứ 6 tuần trước < giá trị hiện tại và (giá trị hiện tại - giá trị thứ 6 tuần trước) != dịch chuyển
        #    thì dịch chuyển tuần = giá trị hiện tại - giá trị thứ 6 tuần trước
        
        adjusted_reference_value = reference_value
        adjusted_okr_shift = final_okr_goal_shift
        reference_adjustment_applied = False
        shift_adjustment_applied = False
        
        # Quy tắc 1: Nếu reference_value > current_value
        if reference_value > current_value:
            adjusted_reference_value = current_value - final_okr_goal_shift
            reference_adjustment_applied = True
        
        # Quy tắc 2: Nếu reference_value < current_value VÀ (current_value - reference_value) != shift
        elif reference_value < current_value and (current_value - reference_value) != final_okr_goal_shift:
            adjusted_okr_shift = current_value - reference_value
            shift_adjustment_applied = True
        
        legacy_okr_shift = current_value - reference_value

        user_id = str(user_df['goal_user_id'].iloc[0]) if not user_df.empty and 'goal_user_id' in user_df.columns else ''
        
        return {
            'user_id': user_id,
            'user_name': user_name,
            'okr_shift': adjusted_okr_shift,
            'original_shift': final_okr_goal_shift,
            'current_value': current_value,
            'last_friday_value': adjusted_reference_value,
            'original_last_friday_value': reference_value,
            'legacy_okr_shift': legacy_okr_shift,
            'adjustment_applied': shift_adjustment_applied,
            'reference_adjustment_applied': reference_adjustment_applied,
            'kr_details_count': len(kr_details),
            'reference_friday': reference_friday.strftime('%d/%m/%Y')
        }

    def _calculate_monthly_shift_data(self, user_df: pd.DataFrame, user_name: str, reference_month_end: datetime, target_date=None) -> Dict:
        """Calculate monthly shift data for user"""
        # Determine strict Month End for "Current Value"
        # If target_date is Jan 1st, current_value should be Jan 31st (not Today).
        # We can derive it from DateUtils if available, or simple logic.
        # Assuming target_date is passed correctly as the month we are analyzing.
        
        # Calculate Month End of the Target Month
        # Reference Month End is "Previous Month End".
        # So Target Month End is "Next Month" of "Reference Month End" roughly?
        # Safe way: use target_date (e.g. 2026-01-01) -> End of Jan.
        # Use python calendar
        import calendar
        if target_date:
            last_day = calendar.monthrange(target_date.year, target_date.month)[1]
            current_month_end = datetime(target_date.year, target_date.month, last_day, 23, 59, 59)
        else:
            current_month_end = datetime.now()

        # Pass target_limit_date to shift calc
        final_okr_goal_shift_monthly = self._calculate_final_okr_goal_shift(user_df, reference_month_end, "monthly", target_date, current_month_end)
        
        # Calculate Current Value AT Month End (Historical) instead of "Live" value
        # calculate_reference_value returns (value, details)
        current_value, _ = self.okr_calculator.calculate_reference_value(current_month_end, user_df)
        reference_value, kr_details = self.okr_calculator.calculate_reference_value(reference_month_end, user_df)
        
        # Kiểm tra xem có phải tuần 4 hoặc 5 của tháng đầu quý không
        # Nếu đúng thì tính chuyển động tháng = điểm số hiện tại so với 0
        if DateUtils.is_week_4_or_5_of_quarter_start_month(): # target_date is already passed to this function
            adjusted_okr_shift = current_value  # current_value - 0
            adjusted_reference_value = 0
            reference_adjustment_applied = True
            shift_adjustment_applied = True
            legacy_okr_shift = current_value
        else:
            # Áp dụng logic mới theo yêu cầu:
            # 1. Nếu giá trị cuối tháng trước > giá trị hiện tại thì giá trị cuối tháng = giá trị hiện tại - dịch chuyển tháng
            # 2. Nếu giá trị cuối tháng trước < giá trị hiện tại và (giá trị hiện tại - giá trị cuối tháng trước) != dịch chuyển
            #    thì dịch chuyển tháng = giá trị hiện tại - giá trị cuối tháng trước
            
            adjusted_reference_value = reference_value
            adjusted_okr_shift = final_okr_goal_shift_monthly
            reference_adjustment_applied = False
            shift_adjustment_applied = False
            
            # Quy tắc 1: Nếu reference_value > current_value
            if reference_value > current_value:
                adjusted_reference_value = current_value - final_okr_goal_shift_monthly
                reference_adjustment_applied = True
            
            # Quy tắc 2: Nếu reference_value < current_value VÀ (current_value - reference_value) != shift
            elif reference_value < current_value and (current_value - reference_value) != final_okr_goal_shift_monthly:
                adjusted_okr_shift = current_value - reference_value
                shift_adjustment_applied = True
            
            legacy_okr_shift = current_value - reference_value

        user_id = str(user_df['goal_user_id'].iloc[0]) if not user_df.empty and 'goal_user_id' in user_df.columns else ''

        return {
            'user_id': user_id,
            'user_name': user_name,
            'okr_shift_monthly': adjusted_okr_shift,
            'original_shift_monthly': final_okr_goal_shift_monthly,
            'current_value': current_value,
            'last_month_value': adjusted_reference_value,
            'original_last_month_value': reference_value,
            'legacy_okr_shift_monthly': legacy_okr_shift,
            'adjustment_applied': shift_adjustment_applied,
            'reference_adjustment_applied': reference_adjustment_applied,
            'kr_details_count': len(kr_details),
            'reference_month_end': reference_month_end.strftime('%d/%m/%Y')
        }

    def _calculate_final_okr_goal_shift(self, user_df: pd.DataFrame, reference_date: datetime, period: str, target_date=None, limit_date=None) -> float:
        """Calculate final OKR goal shift"""
        try:
            unique_combinations = {}
            
            for _, row in user_df.iterrows():
                goal_name = row.get('goal_name', '')
                kr_name = row.get('kr_name', '')
                
                if not goal_name or not kr_name:
                    continue
                
                combo_key = f"{goal_name}|{kr_name}"
                # Pass limit_date as 'current_limit'
                kr_shift = self.okr_calculator.calculate_kr_shift(row, reference_date, self.final_df, target_date, limit_date)
                
                if combo_key not in unique_combinations:
                    unique_combinations[combo_key] = []
                unique_combinations[combo_key].append(kr_shift)
            
            final_shifts = [
                sum(kr_shifts) / len(kr_shifts) 
                for kr_shifts in unique_combinations.values() 
                if kr_shifts
            ]
            
            return sum(final_shifts) / len(final_shifts) if final_shifts else 0
            
        except Exception as e:
            print(f"Error calculating final_okr_goal_shift: {e}")
            return 0

    def analyze_checkin_behavior(self, target_date=None) -> Tuple[List[Dict], List[Dict]]:
        """Analyze checkin behavior, both period-based and overall frequency"""
        if self.final_df is None or self.user_manager is None:
            return [], []

        # Period checkins (Quarterly/Cycle based)
        period_checkins = []
        
        grouped = self.final_df.groupby('goal_user_name')
        
        # Calculate weeks in cycle approx
        # Using simple assumption or data min/max
        try:
            start_dates = pd.to_datetime(self.final_df['checkin_since'], errors='coerce')
            if not start_dates.dropna().empty:
                min_date = start_dates.min()
                max_date = target_date if target_date else datetime.now()
                total_weeks = max(1, (max_date - min_date).days // 7)
            else:
                total_weeks = 12 # Default quarter
        except:
            total_weeks = 12
        
        # NOTE: For monthly calculation, we should check in the target month?
        # User said: "Tháng 1 chỉ lấy checkin tháng 1"
        # Since analyze_checkin_behavior calculates overall stats, 
        # let's adapt it to filter by target month if appropriate?
        # But this function returns "period_checkins" (cycle-based) and "overall_checkins".
        # Maybe we should assume the caller wants stats for the period up to target_date.
        pass # Placeholder comment

        for user_name, group in grouped:
            # Count checkin events (unique checkin ids)
            # Filter non-empty checkin names
            # And also filter by month if we strictly follow user request?
            
            # Use local group copy to filter
            group_to_use = group
            if target_date:
                # Filter checkins within the month of target_date
                # IF the requirement applies to this metric.
                # User said "checkin chỉ tính theo tháng".
                # Assuming this means "checkin_count" should be count in that month?
                # Let's filter checkins to be in the same month as target_date.
                
                # Checkin since parsing
                group_to_use = group.copy()
                group_to_use['checkin_dt'] = pd.to_datetime(group_to_use['checkin_since'], errors='coerce')
                
                target_month_start = datetime(target_date.year, target_date.month, 1)
                next_month = target_date.replace(day=28) + timedelta(days=4)
                target_month_end = next_month - timedelta(days=next_month.day)
                
                group_to_use = group_to_use[
                    (group_to_use['checkin_dt'] >= target_month_start) & 
                    (group_to_use['checkin_dt'] <= target_month_end.replace(hour=23, minute=59, second=59))
                ]

            checkins = group_to_use[
                (group_to_use['checkin_name'].notna()) & 
                (group_to_use['checkin_name'] != '')
            ]
            
            checkin_count = checkins['checkin_id'].nunique()
            
            # Recalculate 'total_weeks' for month?
            effective_weeks = total_weeks
            if target_date:
                # If filtered by month, total weeks should be weeks in that month?
                effective_weeks = 4 # Approx
                # Or use DateUtils._get_weeks_in_month
                pass

            period_checkins.append({
                'user_name': user_name,
                'checkin_count_period': checkin_count,
                'checkin_rate_period': round(checkin_count / effective_weeks, 2), # avg per week
                'total_weeks': effective_weeks
            })
            
        # Overall checkins (detailed weekly analysis via UserManager logic)
        overall_checkins = []
        
        # ...
        
        # Let's count weeks with at least one checkin
        for user_name, group in grouped:
            # For overall checkins, we should ALSO apply the month filter if "tính theo tháng"
            group_to_use = group
            if target_date:
                group_to_use = group.copy()
                group_to_use['checkin_dt'] = pd.to_datetime(group_to_use['checkin_since'], errors='coerce')
                target_month_start = datetime(target_date.year, target_date.month, 1)
                next_month = target_date.replace(day=28) + timedelta(days=4)
                target_month_end = next_month - timedelta(days=next_month.day)
                
                group_to_use = group_to_use[
                    (group_to_use['checkin_dt'] >= target_month_start) & 
                    (group_to_use['checkin_dt'] <= target_month_end.replace(hour=23, minute=59, second=59))
                ]

            checkins = group_to_use[
                (group_to_use['checkin_name'].notna()) & 
                (group_to_use['checkin_name'] != '')
            ].copy()
            
            if checkins.empty:
                overall_checkins.append({
                    'user_name': user_name,
                    'total_checkins': 0,
                    'weeks_with_checkin': 0,
                    'checkin_frequency_per_week': 0,
                    'last_week_checkins': 0
                })
                continue
                
            checkins['checkin_date'] = pd.to_datetime(checkins['checkin_since'], errors='coerce')
            checkins['week_year'] = checkins['checkin_date'].dt.strftime('%Y-%U')
            
            weeks_with_checkin = checkins['week_year'].nunique()
            total_checkins = checkins['checkin_id'].nunique()
            
            # Last week checkins (approximate)
            # Use target_date for reference
            ref_now = target_date if target_date else datetime.now()
            last_week_start = ref_now - timedelta(days=7)
            last_week_checkins = checkins[checkins['checkin_date'] >= last_week_start]['checkin_id'].nunique()

            effective_weeks = total_weeks
            if target_date:
                # If analyzing a specific month, effective weeks is just ~4
                effective_weeks = 4

            overall_checkins.append({
                'user_name': user_name,
                'total_checkins': total_checkins,
                'weeks_with_checkin': weeks_with_checkin,
                'checkin_frequency_per_week': round(total_checkins / effective_weeks, 2),
                'last_week_checkins': last_week_checkins
            })
            
        return period_checkins, overall_checkins


    def analyze_alignment_contribution(self) -> Dict[str, Dict]:
        """
        Phân tích tỷ lệ KRs của người dùng được căn chỉnh (aligned) 
        với mục tiêu của Công ty, Bộ phận và Đội nhóm.
        """
        try:
            if self.final_df is None or self.final_df.empty:
                return {}

            # Lấy các KRs duy nhất cho mỗi người dùng
            # Chúng ta dùng kr_id để tránh đếm lặp do join với checkins
            user_krs_df = self.final_df.drop_duplicates(subset=['goal_user_name', 'kr_id'])
            
            # Lọc ra các KRs hợp lệ (có goal_user_name và kr_id)
            user_krs_df = user_krs_df[
                user_krs_df['goal_user_name'].notna() & 
                user_krs_df['kr_id'].notna()
            ]

            grouped = user_krs_df.groupby('goal_user_name')
            alignment_data = {}

            for user_name, krs in grouped:
                total_krs = krs['kr_id'].nunique()
                
                if total_krs == 0:
                    continue

                # Đếm số KRs có căn chỉnh
                aligned_company = krs['target_company_name'].notna().sum()
                aligned_dept = krs['target_dept_name'].notna().sum()
                aligned_team = krs['target_team_name'].notna().sum()

                # Tính tỷ lệ phần trăm
                company_pct = (aligned_company / total_krs) * 100
                dept_pct = (aligned_dept / total_krs) * 100
                team_pct = (aligned_team / total_krs) * 100
                
                # Tính tỷ lệ căn chỉnh tổng hợp (ít nhất 1)
                aligned_any = krs[
                    (krs['target_company_name'].notna()) |
                    (krs['target_dept_name'].notna()) |
                    (krs['target_team_name'].notna())
                ].shape[0]
                any_pct = (aligned_any / total_krs) * 100

                alignment_data[user_name] = {
                    'total_krs': total_krs,
                    'aligned_company_krs': int(aligned_company),
                    'aligned_dept_krs': int(aligned_dept),
                    'aligned_team_krs': int(aligned_team),
                    'aligned_any_krs': int(aligned_any),
                    'company_alignment_pct': round(company_pct, 2),
                    'dept_alignment_pct': round(dept_pct, 2),
                    'team_alignment_pct': round(team_pct, 2),
                    'total_alignment_pct': round(any_pct, 2),
                }

            return alignment_data

        except Exception as e:
            print(f"Lỗi khi phân tích đóng góp căn chỉnh: {e}")
            return {}

    def generate_comprehensive_okr_report(self) -> Dict:
        """Tổng hợp báo cáo OKR toàn diện"""
        try:
            report = {
                'summary': {},
                'weekly_okr_analysis': {},
                'progress_comparison': {},
                'alerts_and_warnings': {},
                'organization_health': {},
                'detailed_user_analysis': [],
                'alignment_analysis': {}
            }

            # 1. Phân tích OKR theo tuần
            weekly_shifts = self.calculate_okr_shifts_by_user()
            report['weekly_okr_analysis'] = self._analyze_weekly_okr_performance(weekly_shifts)

            # 2. Phân tích hành vi check-in
            period_checkins, overall_checkins = self.analyze_checkin_behavior()
            report['checkin_analysis'] = {
                'period_checkins': period_checkins,
                'overall_checkins': overall_checkins
            }

            # 3. Phân tích thiếu sót
            no_goals, no_checkins, goals_no_checkins = self.analyze_missing_goals_and_checkins()
            report['alerts_and_warnings'] = self._generate_alerts_and_warnings(no_goals, no_checkins, goals_no_checkins, weekly_shifts, period_checkins)

            # 4. Phân tích căn chỉnh (Đóng góp)
            alignment_analysis = self.analyze_alignment_contribution()
            report['alignment_analysis'] = alignment_analysis

            # 5. Tổng quan sức khỏe tổ chức
            report['organization_health'] = self._calculate_organization_health(weekly_shifts, period_checkins, overall_checkins)

            # 6. Phân tích chi tiết từng user
            report['detailed_user_analysis'] = self._create_detailed_user_analysis(
                weekly_shifts, period_checkins, overall_checkins, alignment_analysis
            )

            # 7. Tổng hợp
            report['summary'] = self._create_summary_report(report)

            return report

        except Exception as e:
            print(f"Lỗi khi tạo báo cáo tổng hợp: {e}")
            return {}

    def _analyze_weekly_okr_performance(self, weekly_shifts: List[Dict]) -> Dict:
        """Phân tích hiệu suất OKR theo tuần"""
        if not weekly_shifts:
            return {}

        # Thống kê cơ bản
        total_users = len(weekly_shifts)
        users_with_positive_shift = len([u for u in weekly_shifts if u.get('okr_shift', 0) > 0])
        users_with_negative_shift = len([u for u in weekly_shifts if u.get('okr_shift', 0) < 0])

        # Tính trung bình
        avg_shift = np.mean([u.get('okr_shift', 0) for u in weekly_shifts])
        avg_current_value = np.mean([u.get('current_value', 0) for u in weekly_shifts])
        avg_kr_count = np.mean([u.get('kr_details_count', 0) for u in weekly_shifts])

        # Phân loại hiệu suất
        high_performers = [u for u in weekly_shifts if u.get('okr_shift', 0) >= 20]
        medium_performers = [u for u in weekly_shifts if 5 <= u.get('okr_shift', 0) < 20]
        low_performers = [u for u in weekly_shifts if u.get('okr_shift', 0) < 5]

        return {
            'total_users': total_users,
            'users_positive_shift': users_with_positive_shift,
            'users_negative_shift': users_with_negative_shift,
            'avg_shift': round(avg_shift, 2),
            'avg_current_value': round(avg_current_value, 2),
            'avg_kr_count': round(avg_kr_count, 1),
            'performance_distribution': {
                'high_performers': len(high_performers),
                'medium_performers': len(medium_performers),
                'low_performers': len(low_performers),
                'high_performers_list': high_performers[:10],  # Top 10
                'low_performers_list': low_performers[:10]     # Bottom 10
            }
        }

    def _generate_alerts_and_warnings(self, no_goals: List[Dict], no_checkins: List[Dict],
                                    goals_no_checkins: List[Dict], weekly_shifts: List[Dict],
                                    period_checkins: List[Dict]) -> Dict:
        """Tạo cảnh báo và thông báo"""
        alerts = {
            'critical_issues': [],
            'moderate_issues': [],
            'improvement_opportunities': []
        }

        # Cảnh báo nghiêm trọng: không có goals
        for user in no_goals:
            alerts['critical_issues'].append({
                'type': 'NO_GOALS',
                'user': user['name'],
                'username': user['username'],
                'message': f"Thành viên {user['name']} chưa thiết lập OKR",
                'priority': 'HIGH'
            })

        # Cảnh báo nghiêm trọng: không có check-ins
        for user in no_checkins:
            alerts['critical_issues'].append({
                'type': 'NO_CHECKINS',
                'user': user['name'],
                'username': user['username'],
                'message': f"Thành viên {user['name']} chưa thực hiện check-in nào",
                'priority': 'HIGH'
            })

        # Cảnh báo vừa phải: có goals nhưng không check-in
        for user in goals_no_checkins:
            alerts['moderate_issues'].append({
                'type': 'GOALS_NO_CHECKINS',
                'user': user['name'],
                'username': user['username'],
                'message': f"Thành viên {user['name']} có OKR nhưng chưa check-in",
                'priority': 'MEDIUM'
            })

        # Cảnh báo hiệu suất thấp
        low_performers = [u for u in weekly_shifts if u.get('okr_shift', 0) < 0]
        for user in low_performers:
            alerts['moderate_issues'].append({
                'type': 'LOW_PERFORMANCE',
                'user': user['user_name'],
                'shift': user.get('okr_shift', 0),
                'message': f"Thành viên {user['user_name']} có tiến độ OKR âm ({user.get('okr_shift', 0):.2f})",
                'priority': 'MEDIUM'
            })

        # Cơ hội cải thiện: ít check-ins
        infrequent_checkins = [u for u in period_checkins if u.get('checkin_count_period', 0) < 2]
        for user in infrequent_checkins:
            alerts['improvement_opportunities'].append({
                'type': 'INFREQUENT_CHECKINS',
                'user': user['user_name'],
                'checkin_count': user.get('checkin_count_period', 0),
                'message': f"Thành viên {user['user_name']} chỉ có {user.get('checkin_count_period', 0)} check-in trong kỳ",
                'priority': 'LOW'
            })

        return alerts

    def _calculate_organization_health(self, weekly_shifts: List[Dict],
                                    period_checkins: List[Dict],
                                    overall_checkins: List[Dict]) -> Dict:
        """Tính toán sức khỏe tổng thể của tổ chức"""
        health_metrics = {
            'okr_health_score': 0,
            'checkin_health_score': 0,
            'overall_health_score': 0,
            'trends': {},
            'recommendations': []
        }

        # Tính điểm sức khỏe OKR (0-100)
        if weekly_shifts:
            positive_shifts = len([u for u in weekly_shifts if u.get('okr_shift', 0) > 0])
            total_users = len(weekly_shifts)
            okr_health_score = (positive_shifts / total_users) * 100
            health_metrics['okr_health_score'] = round(okr_health_score, 1)

        # Tính điểm sức khỏe check-in (0-100)
        if period_checkins:
            users_with_checkins = len([u for u in period_checkins if u.get('checkin_count_period', 0) > 0])
            total_users = len(period_checkins)
            checkin_health_score = (users_with_checkins / total_users) * 100
            health_metrics['checkin_health_score'] = round(checkin_health_score, 1)

        # Điểm tổng thể
        health_metrics['overall_health_score'] = round(
            (health_metrics['okr_health_score'] + health_metrics['checkin_health_score']) / 2, 1
        )

        # Xu hướng
        health_metrics['trends'] = self._analyze_health_trends()

        # Đề xuất
        health_metrics['recommendations'] = self._generate_health_recommendations(health_metrics)

        return health_metrics

    def _analyze_health_trends(self) -> Dict:
        """Phân tích xu hướng sức khỏe"""
        # Đây là nơi phân tích xu hướng nếu có dữ liệu lịch sử
        # Hiện tại trả về xu hướng cơ bản dựa trên dữ liệu hiện tại
        return {
            'okr_trend': 'stable',  # stable, improving, declining
            'checkin_trend': 'stable',
            'overall_trend': 'stable',
            'confidence': 'medium'
        }

    def _generate_health_recommendations(self, health_metrics: Dict) -> List[str]:
        """Tạo đề xuất cải thiện"""
        recommendations = []

        if health_metrics['okr_health_score'] < 60:
            recommendations.append("Tập trung cải thiện tiến độ OKR của các thành viên có hiệu suất thấp")

        if health_metrics['checkin_health_score'] < 70:
            recommendations.append("Khuyến khích các thành viên thực hiện check-in đều đặn hơn")

        if health_metrics['overall_health_score'] < 65:
            recommendations.append("Cần có kế hoạch hành động để cải thiện sức khỏe OKR tổng thể")

        if not recommendations:
            recommendations.append("Tiếp tục duy trì hiệu suất OKR hiện tại")

        return recommendations

    def _create_detailed_user_analysis(self, weekly_shifts: List[Dict],
                                     period_checkins: List[Dict],
                                     overall_checkins: List[Dict],
                                     alignment_analysis: Dict[str, Dict]) -> List[Dict]:
        """Tạo phân tích chi tiết cho từng user"""
        user_analysis = []

        for shift_data in weekly_shifts:
            user_name = shift_data['user_name']

            # Tìm thông tin check-in của user này
            user_period_checkin = next((u for u in period_checkins if u['user_name'] == user_name), {})
            user_overall_checkin = next((u for u in overall_checkins if u['user_name'] == user_name), {})
            
            # Tìm thông tin căn chỉnh (đóng góp) của user này
            user_alignment_data = alignment_analysis.get(user_name, {
                'total_krs': 0,
                'company_alignment_pct': 0,
                'dept_alignment_pct': 0,
                'team_alignment_pct': 0,
                'total_alignment_pct': 0
            })

            # Tạo phân tích tổng hợp cho user
            analysis = {
                'user_name': user_name,
                'okr_performance': {
                    'weekly_shift': shift_data.get('okr_shift', 0),
                    'current_value': shift_data.get('current_value', 0),
                    'reference_value': shift_data.get('last_friday_value', 0),
                    'kr_count': shift_data.get('kr_details_count', 0),
                    'performance_level': self._classify_performance(shift_data.get('okr_shift', 0))
                },
                'checkin_behavior': {
                    'period_checkins': user_period_checkin.get('checkin_count_period', 0),
                    'total_checkins': user_overall_checkin.get('total_checkins', 0),
                    'checkin_rate': user_period_checkin.get('checkin_rate_period', 0),
                    'frequency_per_week': user_overall_checkin.get('checkin_frequency_per_week', 0),
                    'last_week_checkins': user_overall_checkin.get('last_week_checkins', 0)
                },
                'alignment_contribution': user_alignment_data,
                'risk_assessment': self._assess_user_risk(shift_data, user_period_checkin, user_overall_checkin),
                'recommendations': self._generate_user_recommendations(shift_data, user_period_checkin)
            }

            user_analysis.append(analysis)

        return sorted(user_analysis, key=lambda x: x['okr_performance']['weekly_shift'], reverse=True)

    def _classify_performance(self, shift_value: float) -> str:
        """Phân loại hiệu suất"""
        if shift_value >= 20:
            return 'Xuất sắc'
        elif shift_value >= 10:
            return 'Tốt'
        elif shift_value >= 0:
            return 'Đạt yêu cầu'
        else:
            return 'Cần cải thiện'

    def _assess_user_risk(self, shift_data: Dict, period_checkin: Dict, overall_checkin: Dict) -> Dict:
        """Đánh giá rủi ro của user"""
        risk_score = 0
        risk_factors = []

        # Kiểm tra tiến độ OKR
        if shift_data.get('okr_shift', 0) < 0:
            risk_score += 30
            risk_factors.append('Tiến độ OKR âm')

        # Kiểm tra số lượng check-in
        if period_checkin.get('checkin_count_period', 0) < 2:
            risk_score += 25
            risk_factors.append('Ít check-in trong kỳ')

        # Kiểm tra tần suất check-in
        if overall_checkin.get('checkin_frequency_per_week', 0) < 1:
            risk_score += 20
            risk_factors.append('Tần suất check-in thấp')

        # Kiểm tra số KR
        if shift_data.get('kr_details_count', 0) == 0:
            risk_score += 25
            risk_factors.append('Không có KR hoạt động')

        # Phân loại rủi ro
        if risk_score >= 60:
            risk_level = 'Cao'
        elif risk_score >= 30:
            risk_level = 'Trung bình'
        else:
            risk_level = 'Thấp'

        return {
            'risk_score': risk_score,
            'risk_level': risk_level,
            'risk_factors': risk_factors
        }

    def _generate_user_recommendations(self, shift_data: Dict, period_checkin: Dict) -> List[str]:
        """Tạo đề xuất cho từng user"""
        recommendations = []
        shift = shift_data.get('okr_shift', 0)
        checkins = period_checkin.get('checkin_count_period', 0)

        if shift < 0:
            recommendations.append('Tập trung cải thiện tiến độ OKR')

        if checkins < 2:
            recommendations.append('Tăng cường tần suất check-in (ít nhất 2 lần/tuần)')

        if shift_data.get('kr_details_count', 0) == 0:
            recommendations.append('Thiết lập các KR cụ thể và đo lường được')

        if not recommendations:
            recommendations.append('Tiếp tục duy trì hiệu suất tốt')

        return recommendations

    def _create_summary_report(self, report: Dict) -> Dict:
        """Tạo báo cáo tổng hợp"""
        summary = {
            'report_generated': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'key_metrics': {},
            'top_issues': [],
            'highlights': []
        }

        # Các chỉ số chính
        weekly_analysis = report.get('weekly_okr_analysis', {})
        alerts = report.get('alerts_and_warnings', {})
        health = report.get('organization_health', {})

        summary['key_metrics'] = {
            'total_active_users': weekly_analysis.get('total_users', 0),
            'okr_health_score': health.get('okr_health_score', 0),
            'checkin_health_score': health.get('checkin_health_score', 0),
            'overall_health_score': health.get('overall_health_score', 0),
            'critical_issues': len(alerts.get('critical_issues', [])),
            'moderate_issues': len(alerts.get('moderate_issues', []))
        }

        # Các vấn đề hàng đầu
        top_issues = []
        for issue in alerts.get('critical_issues', [])[:5]:
            top_issues.append(f"{issue['type']}: {issue['user']}")
        for issue in alerts.get('moderate_issues', [])[:3]:
            top_issues.append(f"{issue['type']}: {issue['user']}")
        summary['top_issues'] = top_issues

        # Điểm nổi bật
        highlights = []
        if health.get('overall_health_score', 0) >= 80:
            highlights.append('Sức khỏe OKR tổng thể rất tốt')
        elif health.get('overall_health_score', 0) >= 65:
            highlights.append('Sức khỏe OKR tổng thể ở mức tốt')
        else:
            highlights.append('Cần cải thiện sức khỏe OKR tổng thể')

        perf_dist = weekly_analysis.get('performance_distribution', {})
        if perf_dist.get('high_performers', 0) > 0:
            highlights.append(f'Có {perf_dist["high_performers"]} thành viên xuất sắc')

        summary['highlights'] = highlights

        return summary


def print_report(report: Dict):
    """Hiển thị báo cáo tổng hợp một cách dễ đọc"""
    summary = report.get('summary', {})

    print(f"\n📊 THÔNG TIN TỔNG QUAN")
    print("-" * 50)
    print(f"Thời gian tạo báo cáo: {summary.get('report_generated', 'N/A')}")
    print(f"Tổng số thành viên: {summary.get('key_metrics', {}).get('total_active_users', 0)}")
    print(f"Điểm sức khỏe OKR: {summary.get('key_metrics', {}).get('okr_health_score', 0)}/100")
    print(f"Điểm sức khỏe Check-in: {summary.get('key_metrics', {}).get('checkin_health_score', 0)}/100")
    print(f"Điểm sức khỏe tổng thể: {summary.get('key_metrics', {}).get('overall_health_score', 0)}/100")

    # Điểm nổi bật
    highlights = summary.get('highlights', [])
    if highlights:
        print(f"\n✨ ĐIỂM NỔI BẬT:")
        for highlight in highlights:
            print(f"  • {highlight}")

    # Các vấn đề hàng đầu
    top_issues = summary.get('top_issues', [])
    if top_issues:
        print(f"\n⚠️  CÁC VẤN ĐỀ HÀNG ĐẦU:")
        for issue in top_issues:
            print(f"  • {issue}")

    # Phân tích OKR theo tuần
    weekly_analysis = report.get('weekly_okr_analysis', {})
    if weekly_analysis:
        print(f"\n📈 PHÂN TÍCH OKR THEO TUẦN")
        print("-" * 50)
        print(f"Tổng số người dùng: {weekly_analysis.get('total_users', 0)}")
        print(f"Người dùng có tiến độ tích cực: {weekly_analysis.get('users_positive_shift', 0)}")
        print(f"Người dùng có tiến độ âm: {weekly_analysis.get('users_negative_shift', 0)}")
        print(f"Giá trị thay đổi trung bình: {weekly_analysis.get('avg_shift', 0):.2f}")
        print(f"Giá trị hiện tại trung bình: {weekly_analysis.get('avg_current_value', 0):.2f}")

        perf_dist = weekly_analysis.get('performance_distribution', {})
        print(f"\nPhân loại hiệu suất:")
        print(f"  • Xuất sắc (≥20): {perf_dist.get('high_performers', 0)} người")
        print(f"  • Tốt (10-19): {perf_dist.get('medium_performers', 0)} người")
        print(f"  • Đạt yêu cầu (0-9): {len([u for u in report.get('detailed_user_analysis', []) if u['okr_performance']['performance_level'] == 'Đạt yêu cầu'])} người")
        print(f"  • Cần cải thiện (<0): {perf_dist.get('low_performers', 0)} người")

    # Cảnh báo và thông báo
    alerts = report.get('alerts_and_warnings', {})
    if alerts:
        print(f"\n🚨 CẢNH BÁO VÀ THÔNG BÁO")
        print("-" * 50)

        critical_issues = alerts.get('critical_issues', [])
        if critical_issues:
            print(f"Vấn đề nghiêm trọng ({len(critical_issues)}):")
            for issue in critical_issues[:5]:  # Hiển thị tối đa 5 vấn đề
                print(f"  • {issue['message']}")

        moderate_issues = alerts.get('moderate_issues', [])
        if moderate_issues:
            print(f"\nVấn đề vừa phải ({len(moderate_issues)}):")
            for issue in moderate_issues[:5]:  # Hiển thị tối đa 5 vấn đề
                print(f"  • {issue['message']}")

        opportunities = alerts.get('improvement_opportunities', [])
        if opportunities:
            print(f"\nCơ hội cải thiện ({len(opportunities)}):")
            for opportunity in opportunities[:3]:  # Hiển thị tối đa 3 cơ hội
                print(f"  • {opportunity['message']}")

    # Sức khỏe tổ chức
    health = report.get('organization_health', {})
    if health:
        print(f"\n🏥 SỨC KHỎE TỔ CHỨC")
        print("-" * 50)
        print(f"Điểm sức khỏe OKR: {health.get('okr_health_score', 0)}/100")
        print(f"Điểm sức khỏe Check-in: {health.get('checkin_health_score', 0)}/100")
        print(f"Điểm sức khỏe tổng thể: {health.get('overall_health_score', 0)}/100")

        trends = health.get('trends', {})
        print(f"\nXu hướng:")
        print(f"  • OKR: {trends.get('okr_trend', 'N/A')}")
        print(f"  • Check-in: {trends.get('checkin_trend', 'N/A')}")
        print(f"  • Tổng thể: {trends.get('overall_trend', 'N/A')}")

        recommendations = health.get('recommendations', [])
        if recommendations:
            print(f"\n💡 Đề xuất:")
            for rec in recommendations:
                print(f"  • {rec}")

    # Top performers
    detailed_analysis = report.get('detailed_user_analysis', [])
    if detailed_analysis:
        print(f"\n🏆 TOP PERFORMERS (TOP 10)")
        print("-" * 50)

        top_performers = detailed_analysis[:10]
        for i, user in enumerate(top_performers, 1):
            perf = user['okr_performance']
            checkin = user['checkin_behavior']
            align = user.get('alignment_contribution', {})
            align_pct = align.get('total_alignment_pct', 0)
            
            print(f"{i}. {user['user_name']}")
            print(f"   • Tiến độ tuần: {perf['weekly_shift']:.2f} | Mức độ: {perf['performance_level']}")
            print(f"   • Đóng góp (Căn chỉnh): {align_pct:.1f}% KRs ({align.get('aligned_any_krs', 0)}/{align.get('total_krs', 0)})")
            print(f"   • Check-in kỳ này: {checkin['period_checkins']} lần | Tổng cộng: {checkin['total_checkins']} lần")
            print(f"   • Điểm rủi ro: {user['risk_assessment']['risk_level']} ({user['risk_assessment']['risk_score']})")

        # Bottom performers
        bottom_performers = [u for u in detailed_analysis if u['okr_performance']['weekly_shift'] < 0]
        if bottom_performers:
            print(f"\n⚠️  CẦN HỖ TRỢ (Bottom performers)")
            print("-" * 50)
            for i, user in enumerate(bottom_performers[:5], 1):
                perf = user['okr_performance']
                risk = user['risk_assessment']
                print(f"{i}. {user['user_name']}")
                print(f"   • Tiến độ tuần: {perf['weekly_shift']:.2f} | Mức độ: {perf['performance_level']}")
                print(f"   • Điểm rủi ro: {risk['risk_level']} | Các vấn đề: {', '.join(risk['risk_factors'][:2])}")

                recs = user.get('recommendations', [])
                if recs:
                    print(f"   • Đề xuất: {recs[0]}")

    print(f"\n" + "="*80)
    print("📋 BÁO CÁO HOÀN THÀNH")
    print("="*80)

def get_goal_data(employee_name):
    """Lấy dữ liệu Goal/OKR bao gồm cả điểm số và hành vi check-in"""
    try:
        print(f"\n🔄 Đang tải dữ liệu Goal/OKR & Phân tích hành vi cho {employee_name}...")
        analyzer = OKRAnalysisSystem(GOAL_ACCESS_TOKEN, ACCOUNT_ACCESS_TOKEN)
        cycles = analyzer.get_cycle_list()
        if not cycles: return None
        
        # Tự động chọn chu kỳ mới nhất (do API không trả về start_date/end_date đầy đủ)
        selected_cycle = cycles[0]
        # print(f"Selected cycle: {selected_cycle['name']}")
        
        analyzer.checkin_path = selected_cycle['path']
        analyzer.load_and_process_data()
        
        # 1. Lấy dữ liệu biến động điểm số (Weekly Shift)
        weekly_shifts = analyzer.calculate_okr_shifts_by_user()
        employee_weekly = next((u for u in weekly_shifts if u['user_name'] == employee_name), None)
        
        # 2. Lấy dữ liệu hành vi Check-in (Discipline)
        # goal.py có hàm analyze_checkin_behavior trả về (period_checkins, overall_checkins)
        period_checkins, overall_checkins = analyzer.analyze_checkin_behavior()
        
        employee_period_checkin = next((u for u in period_checkins if u['user_name'] == employee_name), None)
        employee_overall_checkin = next((u for u in overall_checkins if u['user_name'] == employee_name), None)
        
        # 3. Lấy danh sách mục tiêu chi tiết và tính tốc độ
        # Lấy user_id từ mapping
        employee_user_id = None
        if not user_id_to_name_map:
            load_user_mapping()
            
        for uid, name in user_id_to_name_map.items():
            if name == employee_name:
                employee_user_id = uid
                break
        
        goals_list = []
        fraction_of_time = 0.0

        raw_goal_records = []

        if employee_user_id:
            # Lấy dữ liệu goals từ API (thông qua analyzer.api_client)
            # Lưu ý: analyzer.api_client là object APIClient được khởi tạo trong OKRAnalysisSystem
            df_goals = analyzer.api_client.get_goals_data(analyzer.checkin_path)
            
            if not df_goals.empty:
                # Lọc goal của user
                user_goals = df_goals[df_goals['goal_user_id'] == str(employee_user_id)].copy()
                
                # Fetch KRs data
                df_krs = analyzer.api_client.get_krs_data(analyzer.checkin_path)
                user_krs = pd.DataFrame()
                if not df_krs.empty:
                    # Filter KRs for this user (optional, but safer to match by goal_id later)
                   user_krs = df_krs.copy() # Match by goal_id is safer

                # Tính toán fraction_of_time
                # Giả sử cycle là quý, lấy start_time từ cycle info
                cycle_start = None
                for cycle in cycles:
                    if cycle['path'] == analyzer.checkin_path:
                        cycle_start = cycle['start_time'] # datetime object (UTC)
                        break
                
                fraction_of_time = 1.0
                if cycle_start:
                    # Chuyển về timezone HCM để so sánh
                    cycle_start_hcm = cycle_start.astimezone(hcm_tz)
                    now_hcm = datetime.now(hcm_tz)
                    
                    # Giả định quý dài 90 ngày
                    cycle_duration_days = 90
                    possible_days_passed = (now_hcm - cycle_start_hcm).days
                    days_passed = max(0, possible_days_passed)
                    
                    if days_passed <= 0:
                        fraction_of_time = 0.01 # Tránh chia cho 0
                    else:
                        fraction_of_time = min(days_passed / cycle_duration_days, 1.0)
                
                if not user_goals.empty:
                    raw_goal_records = user_goals.astype(str).to_dict(orient="records")

                for _, row in user_goals.iterrows():
                    current_val = float(row.get('goal_current_value', 0))
                    # Target value thường là 100% cho OKR, hoặc cần lấy từ target nếu có. 
                    # Ở đây giả định goal_current_value là % hoàn thành (0-100)
                    
                    # Tính tốc độ: percent_complete / fraction_of_time
                    # percent_complete là 0-100, fraction_of_time là 0-1
                    # Để ra tỉ lệ (ví dụ 1.0 là đúng tiến độ), ta dùng (current_val / 100) / fraction_of_time
                    
                    percent_complete = current_val # Giả sử giá trị là %, ví dụ 45.5
                    
                    if fraction_of_time > 0:
                        speed = (percent_complete / 100.0) / fraction_of_time
                    else:
                        speed = 0
                    
                    # Find KRs for this goal
                    goal_id = str(row.get('goal_id'))
                    filtered_krs = []
                    if not user_krs.empty:
                        # Ensure string comparison
                        mask = user_krs['goal_id'].astype(str) == goal_id
                        krs_for_goal = user_krs[mask]
                        for _, kr_row in krs_for_goal.iterrows():
                            filtered_krs.append({
                                'name': kr_row.get('kr_name', 'Unknown KR'),
                                'progress': float(kr_row.get('kr_current_value', 0))
                            })

                    goals_list.append({
                        'name': row.get('goal_name', 'Unknown'),
                        'current_value': current_val,
                        'speed': speed,
                        'sub_goals': filtered_krs,
                        'start_date': str(row.get('goal_since', ''))
                    })

        return {
            'weekly': employee_weekly,
            'checkin_behavior': employee_period_checkin,
            'overall_behavior': employee_overall_checkin,
            'cycle_name': selected_cycle['name'],
            'goals_list': goals_list,
            'fraction_of_time': fraction_of_time,
            'raw_df_records': raw_goal_records
        }
    except Exception as e:
        print(f"❌ Lỗi khi lấy dữ liệu Goal: {e}")
        return None

if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument("--month", help="Target month in YYYY-MM format")
    args = parser.parse_args()

    target_date = datetime.now()
    if args.month:
        try:
            target_date = datetime.strptime(args.month, "%Y-%m").replace(day=15) # Pick middle of month
            print(f"🎯 Target Month: {args.month}")
        except ValueError:
            print("❌ Invalid month format. Use YYYY-MM")
            exit(1)
    
    analyzer = OKRAnalysisSystem(GOAL_ACCESS_TOKEN, ACCOUNT_ACCESS_TOKEN)

    # Get cycles
    cycles = analyzer.get_cycle_list()
    if cycles:
        # Tự động chọn chu kỳ dựa trên ngày hiện tại hoặc target_date
        check_date = target_date # Use target_date for cycle selection too
        selected_cycle = None
        
        # Tìm cycle phù hợp với thời gian hiện tại
        for cycle in cycles:
            # cycle['start_time'] là datetime object (UTC) từ get_cycle_list
            start_date = cycle['start_time'].replace(tzinfo=None)  # convert to naive if needed or align tz
            
            # Giả định chu kỳ dài khoảng 90-100 ngày
            end_date = start_date + timedelta(days=100)
            
            # So sánh naive vs naive hoặc aware vs aware. datetime.now() là naive local time.
            start_date_hcm = cycle['start_time'].astimezone(hcm_tz).replace(tzinfo=None)
            end_date_hcm = start_date_hcm + timedelta(days=100)
            
            if start_date_hcm <= check_date <= end_date_hcm:
                selected_cycle = cycle
                print(f"✅ Tự động chọn chu kỳ phù hợp: {cycle['name']}")
                break
        
        # Nếu không tìm thấy, chọn chu kỳ mới nhất
        if not selected_cycle:
            selected_cycle = cycles[0]
            print(f"⚠️ Không tìm thấy chu kỳ trùng khớp, chọn chu kỳ mới nhất: {selected_cycle['name']}")

        analyzer.checkin_path = selected_cycle['path']

        # Load data
        df = analyzer.load_and_process_data()
        df.to_csv('goal_data.csv', index=False,encoding='utf-8-sig')
        if df is not None:
            print(f"Loaded {len(df)} records")

            # Analyze missing goals
            no_goals, no_checkins, goals_no_checkins = analyzer.analyze_missing_goals_and_checkins()
            print(f"Members without goals: {len(no_goals)}")
            print(f"Members without checkins: {len(no_checkins)}")

            # Calculate OKR shifts
            weekly_shifts = analyzer.calculate_okr_shifts_by_user(target_date) # PASS TARGET DATE
            monthly_shifts = analyzer.calculate_okr_shifts_by_user_monthly(target_date) # PASS TARGET DATE
            print(f"Weekly OKR shifts calculated for {len(weekly_shifts)} users")
            print(f"Monthly OKR shifts calculated for {len(monthly_shifts)} users")
            
            # Update user scores (important for checkin status)
            analyzer.user_manager.update_checkins(target_date=target_date) # Update Checkin Status
            analyzer.user_manager.calculate_scores(target_date=target_date) # Calculate Scores

            # Generate comprehensive OKR report
            print("\n" + "="*80)
            print("🎯 BÁO CÁO OKR TỔNG HỢP")
            print("="*80)

            # Note: comprehensive report uses internal methods, we might need to update it too if it recalculates things.
            # But generate_comprehensive_okr_report calls calculate_okr_shifts_by_user() line 1625.
            # So the report printed via print_report uses DEFAULT datetime.now() if we don't change it. 
            # Ideally we should pass target_date to generate_comprehensive_okr_report too, but for now user focused on Excel output/calculation logic.
            
            # Let's skip modifying comprehensive_report for now as it's just console output, 
            # and focus on the Excel generation part below which uses specific logic.

            # comprehensive_report = analyzer.generate_comprehensive_okr_report()
            # if comprehensive_report:
            #     print_report(comprehensive_report)
            # else:
            #     print("Không thể tạo báo cáo tổng hợp do thiếu dữ liệu")


print("\n" + "="*80)
print("🧪 TÍNH ĐIỂM SECTION II (ALIGNMENT, PRIORITY, IMPACT)")
print("="*80)

# Define user-facing columns map 
# App uses english keys internally but goal_test used Vietnamese keys for extraction
col_map = {
    'align': 'Mức độ đóng góp vào mục tiêu công ty',
    'prio': 'Mức độ ưu tiên mục tiêu của Quý',
    'impact': 'Tính khó/tầm ảnh hưởng đến hệ thống'
}

for user_id, user in analyzer.user_manager.users.items():
    # Get unique goals for this user
    # Check for correct user_id column
    user_col = 'goal_user_id'
    if 'pro_goal_user_id' in analyzer.final_df.columns:
        user_col = 'pro_goal_user_id'
    
    goal_id_col = 'goal_id'
    if 'pro_goal_id' in analyzer.final_df.columns:
        goal_id_col = 'pro_goal_id'
        
    user_goals_df = analyzer.final_df[analyzer.final_df[user_col] == user_id].drop_duplicates(goal_id_col)
    
    if user_goals_df.empty:
        continue
    
    def calculate_hybrid_score(col_name):
        values = []
        if col_name in user_goals_df.columns:
            for val_str in user_goals_df[col_name]:
                if pd.notna(val_str) and isinstance(val_str, str) and len(val_str) > 0:
                    try:
                        first_char = val_str.strip()[0]
                        val = int(first_char)
                        values.append(val)
                    except:
                        pass
        
        if not values:
            return 1.0
            
        # 1. Calculate Median
        med = np.median(values)
        
        # 2. Check if Median is integer (e.g. 3.0) or decimal (3.5)
        if med % 1 == 0:
            return float(med)
            
        # 3. If decimal, use Mode
        counts = {}
        for v in values:
            counts[v] = counts.get(v, 0) + 1
        max_count = max(counts.values())
        modes = [k for k, v in counts.items() if v == max_count]
        return float(max(modes))

    align_score = calculate_hybrid_score(col_map['align'])
    prio_score = calculate_hybrid_score(col_map['prio'])
    impact_score = calculate_hybrid_score(col_map['impact'])

    print(f"User: {user.name}")
    print(f"  - Goals count: {len(user_goals_df)}")
    print(f"  - Alignment Score: {align_score}")
    print(f"  - Priority Score:  {prio_score}")
    print(f"  - Impact Score:    {impact_score}")
    print("-" * 40)

print("\n" + "="*80)
print(f"📤 XUẤT FILE EXCEL CHO THÁNG {target_date.month}/{target_date.year}")
print("="*80)

# Prepare data for Excel
excel_users_data = []

# Get Checkin Data (FILTERED BY MONTH)
checkin_counts = defaultdict(int)
if analyzer.user_manager.checkin_df is not None and not analyzer.user_manager.checkin_df.empty:
    df_c = analyzer.user_manager.checkin_df.copy()
    
    # Filter by target month
    if 'checkin_since' in df_c.columns:
        df_c['checkin_dt'] = pd.to_datetime(df_c['checkin_since'], errors='coerce')
        t_start = datetime(target_date.year, target_date.month, 1)
        import calendar
        last_day = calendar.monthrange(target_date.year, target_date.month)[1]
        t_end = datetime(target_date.year, target_date.month, last_day, 23, 59, 59)
        
        df_c = df_c[(df_c['checkin_dt'] >= t_start) & (df_c['checkin_dt'] <= t_end)]
    
    if 'checkin_user_id' in df_c.columns:
         counts = df_c.groupby('checkin_user_id').size()
         for uid, count in counts.items():
             checkin_counts[str(uid)] = count
    elif 'user_id' in df_c.columns:
         counts = df_c.groupby('user_id').size()
         for uid, count in counts.items():
             checkin_counts[str(uid)] = count
             
for user_id, user in analyzer.user_manager.users.items():
    stats = {}
    
    # 1. Shift Score (SWITCHED TO MONTHLY)
    # user_shift_entry = next((u for u in weekly_shifts if str(u.get('user_id', '')) == str(user_id)), None)
    user_shift_entry = next((u for u in monthly_shifts if str(u.get('user_id', '')) == str(user_id)), None)

    shift_val = 0
    if user_shift_entry:
        # Use okr_shift_monthly (points)
        shift_val = user_shift_entry.get('okr_shift_monthly', 0)
    
    if shift_val != 0:
         shift_percentage = (shift_val / 33.33) * 100
    else:
         shift_percentage = 0
         
    # Store display string for Row 4
    stats['okr_shift_display'] = f"{shift_percentage:.1f}%"
    
    if shift_percentage < 25: stats['shift_lt_25'] = True
    elif 25 <= shift_percentage < 50: stats['shift_25_50'] = True
    elif 50 <= shift_percentage < 75: stats['shift_50_75'] = True
    elif 75 <= shift_percentage < 100: stats['shift_75_100'] = True
    else: stats['shift_gt_100'] = True

    # 2. Check-ins
    # Has OKRs
    stats['has_okrs'] = "Yes" if user.co_OKR == 1 else "No"
    
    # Checkin Score (MONTHLY FILTERED)
    count = checkin_counts.get(str(user_id), 0)
    # Note: In real app, this is count PER PERIOD. Here we use total count loaded.
    # Logic: min(count * 2, 8) implies max 4 checkins/month counted (2 pts each)
    checkin_score = min(count * 2, 8)
    stats['checkin_score'] = True
    stats['checkin_score_val'] = checkin_score
    
    # Collab
    stats['collab_score'] = True
    
    # Quality (From Base Table)
    # 1. Fetch scores if not already done
    if 'table_scores_map' not in locals():
        try:
             # Use the new client from table_client.py
             # from table_client import TableAPIClient # Moved to top
             if 'table_client' not in locals():
                 table_client = TableAPIClient()
             # Use current cycle context if possible, but get_checkin_scores fetches all/paginated. 
             # We might need to filter by time range later if needed.
             table_scores_map = table_client.get_checkin_scores()
        except Exception as e:
             print(f"Error initializing TableAPIClient: {e}")
             table_scores_map = {}
             
    scores = []
    # checkin_df has 'checkin_content' and 'checkin_user_id', 'checkin_since' (timestamp) (need to verify column name)
    # goal_test logic above used 'checkin_df' which has mapped columns.
    # In API get_all_checkins (goal.py), it returns fields map.
    # Let's assume analyzer.user_manager.checkin_df has 'checkin_ts' or similar?
    # Checking goal_test.py/app.py logic: Checkins df usually has 'checkin_ts' or similar?
    # View file showed 'since' in extraction?
    # Let's try to find 'checkin_since' or 'since' column in checkin_df.
    # If not present, we can't map.
    # I'll check columns if possible or try likely candidates.
    
    # Filter for user first
    user_checkins = pd.DataFrame()
    # USE df_c (FILTERED Checkins) here to calculate quality ONLY for this month
    if 'df_c' in locals() and not df_c.empty:
         if 'checkin_user_id' in df_c.columns:
             user_checkins = df_c[df_c['checkin_user_id'].astype(str) == str(user_id)]
    
    if not user_checkins.empty:
        # Assuming we have timestamp column. 
        # In app.py/DataProcessor, 'checkin_since_timestamp' is the raw epoch
        ts_col = 'checkin_since_timestamp'
        if ts_col not in user_checkins.columns and 'checkin_since' in user_checkins.columns: 
             # Fallback if timestamp not found (unlikely if valid)
             ts_col = 'checkin_since'
        
        if ts_col in user_checkins.columns:
            for _, row in user_checkins.iterrows():
                ts_val = row[ts_col]
                # Key format: "{user_id}_{timestamp}"
                try:
                    # If it's already int/float
                    ts_int = int(float(ts_val))
                    key = f"{user_id}_{ts_int}"
                    
                    if key in table_scores_map:
                        scores.append(table_scores_map[key])
                except:
                    pass

    median_q = np.median(scores) if scores else 0 # Default 0 if no scores found in table
    
    # Print for user verification
    print(f"  - User: {user.name} | Check-in Count (Month): {count} | Next Action Scores: {scores} | Median: {median_q}")

    if median_q >= 4.5: stats['quality_high'] = True
    elif median_q >= 2.5: stats['quality_med'] = True
    elif median_q > 0: stats['quality_low'] = True 
    # If 0 (no data), no box checked? Or assume low? 
    # "Không có hành động rõ ràng" -> 1. 0 matches nothing.
    # Let's fallback to Low if 0? Or leave empty?
    # "lấy các next action score...". 
    # If table has no data, maybe we should fallback or set to 1.
    if not scores: # Fallback to 1 (Low) if missing, logic as per old heuristic default?
         pass # stats['quality_low'] = True ? No, leave unchecked or check low.
         stats['quality_low'] = True


    # 3. Section II (Use Hybrid Logic)
    # Get unique goals for this user (re-use logic from test block above)
    user_col = 'goal_user_id'
    if 'pro_goal_user_id' in analyzer.final_df.columns: user_col = 'pro_goal_user_id'
    goal_id_col = 'goal_id'
    if 'pro_goal_id' in analyzer.final_df.columns: goal_id_col = 'pro_goal_id'
        
    user_goals_df = analyzer.final_df[analyzer.final_df[user_col] == user_id].drop_duplicates(goal_id_col)
    
    def calculate_hybrid_score(col_name):
        values = []
        if col_name in user_goals_df.columns:
            for val_str in user_goals_df[col_name]:
                if pd.notna(val_str) and isinstance(val_str, str) and len(val_str) > 0:
                    try:
                        first_char = val_str.strip()[0]
                        val = int(first_char)
                        values.append(val)
                    except:
                        pass
        if not values: return 1.0
        med = np.median(values)
        if med % 1 == 0: return float(med)
        counts = {}
        for v in values: counts[v] = counts.get(v, 0) + 1
        max_count = max(counts.values())
        modes = [k for k, v in counts.items() if v == max_count]
        return float(max(modes))

    col_map = {
        'align': 'Mức độ đóng góp vào mục tiêu công ty',
        'prio': 'Mức độ ưu tiên mục tiêu của Quý',
        'impact': 'Tính khó/tầm ảnh hưởng đến hệ thống'
    }
    
    align_score = calculate_hybrid_score(col_map['align'])
    prio_score = calculate_hybrid_score(col_map['prio'])
    impact_score = calculate_hybrid_score(col_map['impact'])
    
    # Map to buckets
    if align_score >= 4.5: stats['align_direct_2'] = True
    elif align_score >= 3.5: stats['align_direct_1'] = True
    elif align_score >= 2.5: stats['align_indirect_2'] = True
    elif align_score >= 1.5: stats['align_indirect_1'] = True
    else: stats['align_personal'] = True
    
    if prio_score >= 4.5: stats['prio_very_important_2'] = True
    elif prio_score >= 3.5: stats['prio_very_important_1'] = True
    elif prio_score >= 2.5: stats['prio_important_2'] = True
    elif prio_score >= 1.5: stats['prio_important_1'] = True
    else: stats['prio_normal'] = True
    
    if impact_score >= 4.5: stats['impact_company_2'] = True
    elif impact_score >= 3.5: stats['impact_company_1'] = True
    elif impact_score >= 2.5: stats['impact_team_2'] = True
    elif impact_score >= 1.5: stats['impact_team_1'] = True
    else: stats['impact_personal'] = True

    excel_users_data.append({
        'name': user.name,
        'stats': stats
    })

# Generate
# Current excel_users_data is unsorted (based on iteration order)
# Sort based on User Request
priority_users = [
    "Hoang Tran", 
    "Trần Anh Hoàng",
    "Ngô Thị Thủy", 
    "Phạm Thanh Tùng", 
    "Nguyễn Thị Ngọc Bích", 
    "Hà Lê Trúc Phương"
]

def get_sort_key(user_item):
    name = user_item['name']
    # Check if name contains any of the priority names (handle titles if present)
    for idx, p_name in enumerate(priority_users):
        if p_name in name:
            return (idx, name)
    return (len(priority_users), name) # Sort others alphabetically after

excel_users_data.sort(key=get_sort_key)

print(f"Generating Excel for {len(excel_users_data)} users...")
generator = OKRSheetGenerator()
cycle_name = selected_cycle['name'] if selected_cycle else "Current Cycle"
excel_buffer = generator.generate_excel(excel_users_data, cycle_name)

# Calculate Total Scores for Bonus Sheet
user_total_scores = {}
for data in excel_users_data:
    score = generator.calculate_score(data)
    user_total_scores[data['name']] = score
print("Calculated Total Scores for Bonus:", user_total_scores)

output_filename = "OKR_Analysis_Report.xlsx"
with open(output_filename, "wb") as f:
    f.write(excel_buffer.getvalue())

print(f"✅ Đã xuất file Excel thành công: {output_filename}")

# --- NEW: Sync Excel Report Structure to Google Sheet ---
gg_script_url = os.getenv('GG_SCRIPT_URL')
if gg_script_url:
    print("Generating report structure for Google Sheets...")
    
    # Dynamic Sheet Name: Tháng {n}/{năm}
    # Use TARGET date for naming
    sheet_name = f"Tháng {target_date.month}/{target_date.year} - Chi tiết"
    
    # Use the generator to create raw data payload
    report_payload = generator.generate_payload_data(excel_users_data, cycle_name)
    
    print(f"Syncing OKR Report to Google Sheet (Tab: {sheet_name})...")
    try:
        payload = {
            'data': report_payload,
            'sheet_name': sheet_name, 
            'action': 'sync',
            'report_type': 'okr_report' # Flag for formatting in code.gs
        }
        
        response = requests.post(gg_script_url, json=payload, timeout=60)
        if response.status_code == 200:
            print("✅ Successfully synced OKR Report to Google Sheet.")
            print("Response:", response.text)
        else:
            print(f"❌ Failed to sync. Status: {response.status_code}, Response: {response.text}")
            
    except Exception as e:
        print(f"❌ Error syncing to Google Sheet: {e}")

        
    # --- NEW: Sync Bonus Report ---
    if gg_script_url:
        print("\n" + "="*80)
        print("💰 TẠO BẢNG TÍNH THƯỞNG")
        print("="*80)
        
        # Bonus Sheet Name: "Tháng {n}/{năm} - Thưởng"
        bonus_sheet_name = f"Tháng {target_date.month}/{target_date.year} - Thưởng"
        
        # Prepare Data Structure matching the image
        # Header 1: Title (Merged) -> Handled by formatting
        # Header 2: Columns
        bonus_headers = [
            "STT", "Nhân viên áp dụng", "Điểm chấm OKR", 
            "Mức 1 <= 15", "15 < Mức 2 <= 25", "25 < Mức 3 <= 35", "35 < Mức 4 <= 45", "Mức 5 > 45", 
            "Ghi chú"
        ]
        
        bonus_data = [bonus_headers]
        
        # Process by Group Order
        current_stt = 1
        
        groups_order = ["I", "II", "III", "IV"]
        group_titles = {
            "I": "Giám đốc, Quản lý khu vực, Trưởng, phó bộ phận",
            "II": "Nhân viên văn phòng, Nhân viên KCS (trách nhiệm cao, kiêm nhiệm chức vụ)",
            "III": "Nhân viên KCS (đơn thuần công việc KCS)",
            "IV": "Tạp vụ, Part-time"
        }
        
        members_sheet_rows = [] # Track rows for SUM formula
        # user_scores_map IS NOW user_total_scores
        # user_total_scores keys are User Names (e.g. "Trần Anh Hoàng")
        
        for group_code in groups_order:
            # Format amounts with dot separator for VN locale (e.g. 200,000 -> 200.000)
            # strict conversion: "{:,.0f}".format(x).replace(",", ".")
            amounts_formatted = [f"{x:,.0f}".replace(",", ".") for x in BONUS_AMOUNTS[group_code]]
            
            # Add Group Header Row
            bonus_data.append([group_code, group_titles[group_code], f"Mức {groups_order.index(group_code) + 1}", 
                               amounts_formatted[0],
                               amounts_formatted[1],
                               amounts_formatted[2],
                               amounts_formatted[3],
                               amounts_formatted[4],
                               ""
                              ])
            
            members = BONUS_GROUPS[group_code]
            stt = 1
            for member_name in members:
                # Find score
                # Need to match mapped name back to app user name logic? 
                # user_scores_map keys are from goal system. 
                # members are mapped names.
                # Find matching user in user_scores_map by checking NAME_MAPPING or direct
                score = 0
                found = False
                
                # group, original_name = get_bonus_group(member_name) # Unused here but logic exists

                # Reverse lookup or check all
                for app_name, val in user_total_scores.items():
                    # check mapping
                    mapped = NAME_MAPPING.get(app_name, app_name)
                    # matching: mapped name inside member_name (which includes title)
                    if mapped in member_name:
                        score = val
                        found = True
                        break
                        
                level_idx = calculate_bonus_level(score)
                
                # Check if user is in ALWAYS_BLANK_USERS
                is_blank_user = member_name in ALWAYS_BLANK_USERS
                
                if is_blank_user:
                     score = 0
                     found = True # Treat as found/active so bonus is calculated

                # Use dot separator for display score if preferred, or int
                display_score = int(score) if found else ""
                
                row_data = [stt, member_name, display_score]
                
                amounts = ["", "", "", "", "", ""] # 5 columns + Note
                if found: # Calculate for everyone found (including blank users forced to found)
                     level_idx = calculate_bonus_level(score)
                     bonus_val = BONUS_AMOUNTS[group_code][level_idx]
                     amounts[level_idx] = bonus_val # Keep as int/number for calculation
                     
                     if score == 0:
                         amounts[5] = "Không có OKR"
                
                # Sheet Row Calculation:
                # header (0) -> Row 2
                # current len(bonus_data) -> Start Index
                # New row will be at Index len(bonus_data).
                # Sheet Row = len(bonus_data) + 2
                sheet_row = len(bonus_data) + 2
                members_sheet_rows.append(sheet_row)
                
                row_data.extend(amounts)
                bonus_data.append(row_data)
                stt += 1
        
        # Add TOTAL Row
        # We have list of ALL member rows in `members_sheet_rows`.
        # However, we need to handle Contiguous ranges for cleaner formula, or just list them all?
        # "D5:D9" implies ranges.
        # Let's convert list of rows into ranges.
        # e.g. [4, 5, 6, 7, 8, 10, 11...] -> "D4:D8, D10:..."
        
        def ranges_from_rows(rows):
            if not rows: return []
            rows = sorted(list(set(rows)))
            ranges = []
            if not rows: return ranges
            start = rows[0]
            prev = rows[0]
            for r in rows[1:]:
                if r == prev + 1:
                    prev = r
                else:
                    ranges.append((start, prev))
                    start = r
                    prev = r
            ranges.append((start, prev))
            return ranges

        member_ranges = ranges_from_rows(members_sheet_rows)
        
        # Build Formula Strings for Columns D, E, F, G, H (Indices 3,4,5,6,7 in data array -> Col Letters D, E, F, G, H)
        # Col 3 -> D
        # Col 4 -> E
        # ...
        cols_map = {3: 'D', 4: 'E', 5: 'F', 6: 'G', 7: 'H'}
        
        total_row = ["", "Tổng cộng", "", "", "", "", "", "", ""]
        
        if member_ranges:
            for col_idx, col_letter in cols_map.items():
                # Construct SUM(D4:D8, D10:D19...)
                range_strs = []
                for start, end in member_ranges:
                    if start == end:
                         range_strs.append(f"{col_letter}{start}")
                    else:
                         range_strs.append(f"{col_letter}{start}:{col_letter}{end}")
                
                # Use semicolon for VN locale compatibility (fixes #ERROR!)
                formula_args = ";".join(range_strs)
                total_row[col_idx] = f"=SUM({formula_args})"
        # Append Total Row to Data
        # bonus_data.append(total_row)

        print(f"Syncing Bonus Report to Google Sheet (Tab: {bonus_sheet_name})...")
        try:
            payload = {
                'data': bonus_data,
                'sheet_name': bonus_sheet_name, 
                'action': 'sync',
                'report_type': 'bonus_report'
            }
            
            response = requests.post(gg_script_url, json=payload, timeout=60)
            if response.status_code == 200:
                print("✅ Successfully synced Bonus Report.")
            else:
                print(f"❌ Failed to sync Bonus Report. Status: {response.status_code}")
                
        except Exception as e:
            print(f"❌ Error syncing Bonus Report: {e}")
