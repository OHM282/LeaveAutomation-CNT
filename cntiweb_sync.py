"""
CNTIWEB Integration Module for CNT STAFF TIME Automation Suite
Author: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK)
Version: 1.4.0
"""

import os
import json
import re
from datetime import datetime, date
import requests
import urllib3
import pandas as pd

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

DEFAULT_CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".cntiweb_auth.json")
BASE_URL = "https://cntiweb2.cn-thai.co.th"
LOGIN_URL = f"{BASE_URL}/login/user_login2"
LEAVE_URL = f"{BASE_URL}/HR_Leaved/list_cashier"
ATTENDANCE_URL = f"{BASE_URL}/HR_work_time/repost2"

DEFAULT_DEPARTMENTS = [
    {"code": "1856", "name": "BU20-Pineapple Data Center (11856)"},
    {"code": "1867", "name": "BU20-Coconut 1 (11867)"},
    {"code": "1845", "name": "BU20-Marvel Project (11845)"},
    {"code": "40", "name": "ฝ่ายก่อสร้าง (40)"},
    {"code": "40", "name": "ฝ่ายก่อสร้าง ( 40 - Operation )"}
]


def normalize_dept_code(raw_code):
    """
    แปลงรหัสหน่วยงานให้ถูกต้องตามกฎของ CNTIWEB:
    กฎบริษัท: 'ค้นหาแบบรหัสหน่วยงาน ตย. เช่น 11210 ให้ใส่ 1210'
    - ถ้ารหัสเป็นตัวเลข 5 หลักที่ขึ้นต้นด้วย 1 (เช่น 11856, 11210, 11867) -> ตัดเลข 1 ตัวแรกออกเหลือ 4 หลัก (1856, 1210, 1867)
    - ถ้ารหัสอยู่ในวงเล็บ [1856] หรือ (11856) -> ดึงเฉพาะตัวเลขและแปลงตามกฎ
    - ถ้ารหัสเป็น 2-4 หลักอยู่แล้ว (เช่น 40, 1856, 1210) -> คงเดิมไว้
    """
    if not raw_code:
        return "1856"
    s = str(raw_code).strip()
    m_bracket = re.search(r'\[(\d+)\]', s)
    if m_bracket:
        s = m_bracket.group(1)
    else:
        m_paren = re.search(r'\((\d+)\)', s)
        if m_paren:
            s = m_paren.group(1)
        else:
            m_digits = re.findall(r'\d+', s)
            if m_digits:
                s = m_digits[0]
                
    if len(s) == 5 and s.startswith('1'):
        return s[1:]
    return s


def load_saved_credentials(filepath=DEFAULT_CONFIG_PATH):
    """Load saved user credentials from local JSON config."""
    try:
        if os.path.exists(filepath):
            with open(filepath, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return {"username": "A04323", "password": "", "remember": True, "last_dept": "1856"}


def save_credentials(username, password, remember=True, last_dept="1856", filepath=DEFAULT_CONFIG_PATH):
    """Save user credentials to local JSON config."""
    try:
        data = {
            "username": username.strip(),
            "password": password if remember else "",
            "remember": remember,
            "last_dept": last_dept
        }
        with open(filepath, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False


def create_session():
    """Create requests Session with browser-like headers."""
    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8",
        "Accept-Language": "th,en-US;q=0.9,en;q=0.8",
    })
    return session


def login_cntiweb(session, username, password, timeout=25):
    """
    Authenticate against CNTIWEB.
    Returns (success: bool, message: str)
    """
    payload = {
        "username": username.strip(),
        "password": password,
        "btn_login": ""
    }
    try:
        res = session.post(LOGIN_URL, data=payload, timeout=timeout, verify=False)
        if res.status_code != 200:
            return False, f"เซิร์ฟเวอร์ตอบกลับรหัสข้อผิดพลาด HTTP {res.status_code}"
            
        # Verify if session cookie was set
        cookies = session.cookies.get_dict()
        if not any(k for k in cookies if 'eronuv' in k.lower() or 'session' in k.lower() or 'ci_' in k.lower()):
            # Check response text
            if "alert" in res.text.lower() or "รหัสผ่านไม่ถูกต้อง" in res.text or "username" in res.text.lower():
                return False, "รหัสพนักงานหรือรหัสผ่านไม่ถูกต้อง"
                
        # Confirm login by visiting cnt2 home
        res_cnt2 = session.get(f"{BASE_URL}/cnt2", timeout=timeout, verify=False)
        if res_cnt2.status_code == 200 and ("logout" in res_cnt2.text.lower() or "CNTIWEB" in res_cnt2.text):
            return True, "เข้าสู่ระบบสำเร็จ"
        else:
            return False, "ไม่สามารถตรวจสอบสิทธิ์การเข้าใช้งาน CNTIWEB ได้"
    except requests.exceptions.Timeout:
        return False, "การเชื่อมต่อหมดเวลา (Timeout) กรุณาตรวจสอบการเชื่อมต่อเครือข่าย/VPN บริษัท"
    except requests.exceptions.ConnectionError:
        return False, "ไม่สามารถเชื่อมต่อไปยังเซิร์ฟเวอร์ CNTIWEB ได้ (กรุณาต่อ VPN หรือ Wi-Fi บริษัท)"
    except Exception as e:
        return False, f"เกิดข้อผิดพลาดในการเชื่อมต่อ: {str(e)}"


def fetch_department_list(session, timeout=25):
    """
    Fetch live list of departments from list_cashier page.
    Falls back to DEFAULT_DEPARTMENTS if error.
    """
    try:
        res = session.get(LEAVE_URL, timeout=timeout, verify=False)
        if res.status_code == 200:
            # Parse <select name="dept">
            m_select = re.search(r'<select[^>]*name=["\']dept["\'][^>]*>(.*?)</select>', res.text, re.DOTALL | re.IGNORECASE)
            if m_select:
                options = re.findall(r'<option[^>]*value=["\']([^"\']*)["\'][^>]*>(.*?)</option>', m_select.group(1), re.DOTALL | re.IGNORECASE)
                depts = []
                for val, label in options:
                    val = val.strip()
                    label = re.sub(r'<[^>]+>', '', label).replace('&nbsp;', ' ').strip()
                    if val and label and not label.startswith("--"):
                        depts.append({"code": val, "name": label})
                if depts:
                    return depts
    except Exception:
        pass
    return DEFAULT_DEPARTMENTS


def parse_html_table_to_dataframe(html_content, table_id="tb1"):
    """
    Extract table rows from HTML into a pandas DataFrame matching DataTables export structure.
    """
    m = re.search(r'<table[^>]*id=["\']?' + table_id + r'["\']?[^>]*>(.*?)</table>', html_content, re.DOTALL | re.IGNORECASE)
    if not m:
        m = re.search(r'<table[^>]*>(.*?)</table>', html_content, re.DOTALL | re.IGNORECASE)
    if not m:
        return pd.DataFrame()

    table_html = m.group(1)
    
    # Headers
    headers = []
    thead_m = re.search(r'<thead[^>]*>(.*?)</thead>', table_html, re.DOTALL | re.IGNORECASE)
    if thead_m:
        th_matches = re.findall(r'<th[^>]*>(.*?)</th>', thead_m.group(1), re.DOTALL | re.IGNORECASE)
        headers = [re.sub(r'<[^>]+>', '', th).strip() for th in th_matches]

    # Rows
    tbody_m = re.search(r'<tbody[^>]*>(.*?)</tbody>', table_html, re.DOTALL | re.IGNORECASE)
    rows_data = []
    if tbody_m:
        tr_matches = re.findall(r'<tr[^>]*>(.*?)</tr>', tbody_m.group(1), re.DOTALL | re.IGNORECASE)
        for tr in tr_matches:
            td_matches = re.findall(r'<td[^>]*>(.*?)</td>', tr, re.DOTALL | re.IGNORECASE)
            td_clean = [re.sub(r'<[^>]+>', '', td).replace('&nbsp;', ' ').strip() for td in td_matches]
            if any(td_clean):
                rows_data.append(td_clean)

    if headers and rows_data:
        # Standardize number of columns
        max_cols = max(len(headers), max(len(r) for r in rows_data))
        headers += [""] * (max_cols - len(headers))
        padded_rows = []
        for r in rows_data:
            padded_rows.append(r + [""] * (max_cols - len(r)))
        all_data = [headers] + padded_rows
        return pd.DataFrame(all_data)
    elif rows_data:
        return pd.DataFrame(rows_data)
    return pd.DataFrame()


def fetch_leave_data_from_cntiweb(session, year, dept_code, timeout=60):
    """
    Fetch approved leave data for specified year and department code.
    Returns (success: bool, df: DataFrame, total_rows: int, message: str)
    """
    norm_dept = normalize_dept_code(dept_code)
    url = f"{LEAVE_URL}?year={year}&dept={norm_dept}&st=2"
    try:
        res = session.get(url, timeout=timeout, verify=False)
        if res.status_code != 200:
            return False, pd.DataFrame(), 0, f"HTTP Error {res.status_code} จากหน้าค้นหาการลา"
        
        df = parse_html_table_to_dataframe(res.text, table_id="tb1")
        if df.empty or len(df) <= 1:
            return True, df, 0, f"ไม่พบข้อมูลวันลาที่ได้รับการอนุมัติของหน่วยงาน {dept_code} ประจำปี {year}"
        
        total_records = len(df) - 1 # excluding header row
        return True, df, total_records, f"ดึงข้อมูลวันลาอนุมัติสำเร็จ {total_records:,} รายการ"
    except requests.exceptions.Timeout:
        return False, pd.DataFrame(), 0, "การดึงข้อมูลวันลาหมดเวลา (Server ใช้เวลาประมวลผลนานเกินกำหนด)"
    except Exception as e:
        return False, pd.DataFrame(), 0, f"เกิดข้อผิดพลาดในการดึงข้อมูลวันลา: {str(e)}"


def fetch_attendance_data_from_cntiweb(session, dept_code, start_date_str, end_date_str, timeout=45):
    """
    Fetch attendance confirmation requests for specified department and date range.
    Returns (success: bool, df: DataFrame, total_rows: int, message: str)
    """
    norm_dept = normalize_dept_code(dept_code)
    url = f"{ATTENDANCE_URL}?type=4&name={norm_dept}&date1={start_date_str}&date2={end_date_str}"
    try:
        res = session.get(url, timeout=timeout, verify=False)
        if res.status_code != 200:
            return False, pd.DataFrame(), 0, f"HTTP Error {res.status_code} จากหน้ารายงานแจ้งเวลาทำงาน"
            
        df = parse_html_table_to_dataframe(res.text, table_id="tb1")
        if df.empty or len(df) <= 1:
            return True, df, 0, f"ไม่พบข้อมูลใบแจ้งเวลาทำงานของหน่วยงาน {dept_code} ช่วงวันที่ {start_date_str} ถึง {end_date_str}"
            
        total_records = len(df) - 1 # excluding header row
        return True, df, total_records, f"ดึงข้อมูลใบแจ้งเวลาทำงานสำเร็จ {total_records:,} รายการ"
    except requests.exceptions.Timeout:
        return False, pd.DataFrame(), 0, "การดึงข้อมูลใบแจ้งเวลาทำงานหมดเวลา"
    except Exception as e:
        return False, pd.DataFrame(), 0, f"เกิดข้อผิดพลาดในการดึงข้อมูลใบแจ้งเวลา: {str(e)}"


def export_dataframe_to_excel(df, output_filepath):
    """
    Save DataFrame to standard .xlsx file.
    Creates parent directories if necessary.
    """
    try:
        os.makedirs(os.path.dirname(os.path.abspath(output_filepath)), exist_ok=True)
        # Write DataFrame without pandas index and header (since header is already row 0)
        df.to_excel(output_filepath, index=False, header=False, engine='openpyxl')
        return True, output_filepath
    except Exception as e:
        return False, str(e)
