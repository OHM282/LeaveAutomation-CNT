"""
CNTIWEB Integration Module for CNT STAFF TIME Automation Suite
Author: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK)
Version: 1.4.2
"""

import os
import io
import zipfile
import json
import re
from datetime import datetime, date, timedelta, time
import requests
import urllib3
import pandas as pd
import openpyxl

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


def convert_year_to_ce(y):
    """
    แปลงปีเป็น ค.ศ. 4 หลัก รองรับทั้งปี พ.ศ. และ ค.ศ. (ทั้ง 2 หลัก และ 4 หลัก)
    """
    if y >= 2500:
        return y - 543
    if 40 <= y < 100:
        return 2500 + y - 543
    if y < 40:
        return 2000 + y
    return y


def load_wb_safe(filepath, data_only=True):
    """Load openpyxl workbook safely with automatic styling repair."""
    try:
        with open(filepath, 'rb') as f:
            raw = f.read()
        if raw[:4] == b'PK\x03\x04':
            zin = zipfile.ZipFile(io.BytesIO(raw), 'r')
            zout = io.BytesIO()
            with zipfile.ZipFile(zout, 'w') as zf:
                for item in zin.infolist():
                    b = zin.read(item.filename)
                    if item.filename == 'xl/styles.xml':
                        b = b.decode('utf-8', errors='ignore').replace('<fill/>', '<fill><patternFill patternType="gray125"/></fill>').encode('utf-8')
                    zf.writestr(item, b)
            zout.seek(0)
            return openpyxl.load_workbook(zout, data_only=data_only)
    except Exception:
        pass
    return openpyxl.load_workbook(filepath, data_only=data_only)


def extract_shift_and_grace_from_wb(wb):
    """
    ตรวจจับ Shift (กะทำงาน) และ Grace (ระยะผ่อนผัน) จากชีทสรุป หรือชีทใดๆ ในไฟล์ STAFF TIME
    คืนค่า dict:
        'shift_raw': str,
        'grace_raw': str,
        'start_str': str,
        'end_str': str,
        'grace_mins': int,
        'cutoff_str': str,
        'rule_desc': str
    """
    shift_val = ""
    grace_val = ""
    
    # 1. ค้นหาในทุกชีท (สแกนแถว 1-6 คอลัมน์ 1-45)
    for sname in wb.sheetnames:
        ws = wb[sname]
        for r in range(1, 12):
            for c in range(1, 60):
                cell_v = str(ws.cell(r, c).value or "").strip()
                if not cell_v:
                    continue
                if ("SELECT SHIFT" in cell_v.upper() or "กะทำงาน" in cell_v) and not shift_val:
                    for dr, dc in [(1, 0), (1, 1), (0, 1), (1, 2), (2, 0)]:
                        cand = str(ws.cell(r+dr, c+dc).value or "").strip()
                        if cand and not any(k in cand.upper() for k in ["STEP", "SELECT", "กะ"]):
                            shift_val = cand
                            break
                if ("GRACE" in cell_v.upper() or "ระยะผ่อนผัน" in cell_v) and not grace_val:
                    for dr, dc in [(1, 0), (1, 1), (0, 1), (1, 2), (2, 0)]:
                        cand = str(ws.cell(r+dr, c+dc).value or "").strip()
                        if cand and not any(k in cand.upper() for k in ["STEP", "GRACE", "ผ่อนผัน"]):
                            grace_val = cand
                            break
        if shift_val and grace_val:
            break
            
    # 2. ถ้ายังไม่พบ shift_val ให้ลองตรวจสูตรในชีทรายวัน
    if not shift_val:
        for sname in wb.sheetnames:
            if re.match(r'^\d{1,2}[\.\-]\d{1,2}[\.\-]\d{2,4}$', sname.strip()):
                ws = wb[sname]
                formula_i2 = str(ws['I2'].value or '')
                m_t = re.search(r'TIME\((\d+),(\d+),\d+\)', formula_i2)
                if m_t:
                    h, m = int(m_t.group(1)), int(m_t.group(2))
                    shift_val = f"Normal ({h:02d}:{m:02d} - {(h+9):02d}:{m:02d})"
                break

    if not shift_val:
        shift_val = "Normal (07:30 - 16:30)"
    if not grace_val:
        grace_val = "ตรงเวลา (0 นาที)"

    m_hours = re.findall(r'(\d{1,2}):(\d{2})', shift_val)
    if len(m_hours) >= 2:
        h1, m1 = int(m_hours[0][0]), int(m_hours[0][1])
        h2, m2 = int(m_hours[1][0]), int(m_hours[1][1])
        start_str = f"{h1:02d}:{m1:02d}"
        end_str = f"{h2:02d}:{m2:02d}"
    else:
        h1, m1 = 7, 30
        h2, m2 = 16, 30
        start_str = "07:30"
        end_str = "16:30"

    m_grace = re.search(r'(\d+)\s*นาที', grace_val)
    grace_mins = int(m_grace.group(1)) if m_grace else (5 if "5" in grace_val else 0)
    
    t_start = datetime(2000, 1, 1, h1, m1)
    t_cutoff = t_start + timedelta(minutes=grace_mins)
    cutoff_str = t_cutoff.strftime("%H:%M")
    
    grace_label = f"สายได้ {grace_mins} นาที" if grace_mins > 0 else "ตรงเวลา 0 นาที"
    
    rule_desc = f"ตัดรอบสาย {cutoff_str} น. ({grace_label}) | เวลาทำงานปกติ {start_str} - {end_str} น."
    
    return {
        'shift_raw': shift_val,
        'grace_raw': grace_val,
        'start_str': start_str,
        'end_str': end_str,
        'grace_mins': grace_mins,
        'cutoff_str': cutoff_str,
        'rule_desc': rule_desc
    }


def extract_project_info_from_staff_time(filepath):
    """
    ตรวจจับชื่อโครงการ รหัสหน่วยงาน (แปลงเป็น 4 หลัก) และช่วงเวลางวดงาน
    จากไฟล์ STAFF TIME โดยอัตโนมัติ (อ่านจาก Row 4, Row 5 และชื่อชีท)
    
    คืนค่าเป็น dict:
        'project_name': str,
        'dept_code': str,
        'year': str,
        'start_date': str (YYYY-MM-DD),
        'end_date': str (YYYY-MM-DD),
        'detected': bool
    """
    now = datetime.now()
    year_now = str(now.year)
    result = {
        'project_name': '',
        'dept_code': '1856',
        'year': year_now,
        'start_date': f"{year_now}-11-01",
        'end_date': f"{year_now}-11-14",
        'work_rule_desc': '',
        'sheet_count': 0,
        'detected': False
    }
    
    if not filepath or not os.path.exists(filepath):
        return result

    try:
        wb = load_wb_safe(filepath, data_only=True)
        detected_dates = []

        # 1. ตรวจสอบชื่อชีทรายวันทั้งหมด เช่น 25.10.26
        for name in wb.sheetnames:
            m = re.match(r'^(\d{1,2})[\.\-](\d{1,2})[\.\-](\d{2,4})$', name.strip())
            if m:
                d, mo, y_raw = int(m.group(1)), int(m.group(2)), int(m.group(3))
                y = convert_year_to_ce(y_raw)
                try:
                    detected_dates.append(date(y, mo, d))
                except Exception:
                    pass

        if detected_dates:
            detected_dates.sort()
            result['start_date'] = detected_dates[0].strftime('%Y-%m-%d')
            result['end_date'] = detected_dates[-1].strftime('%Y-%m-%d')
            result['year'] = str(detected_dates[0].year)
            result['sheet_count'] = len(detected_dates)
            result['detected'] = True

        # 2. ค้นหาชีทสรุปภาพรวม (เช่น WK.3-4-5.1856) หรือชีทแรกที่ไม่ใช่คู่มือ/ชีทรายวัน
        summary_sheet = None
        for name in wb.sheetnames:
            clean_low = name.strip().lower()
            if 'wk' in clean_low or 'summary' in clean_low or 'ภาพรวม' in clean_low or 'report' in clean_low:
                summary_sheet = name
                break
        if not summary_sheet:
            for name in wb.sheetnames:
                clean_low = name.strip().lower()
                if not re.match(r'^\d{1,2}[\.\-]\d{1,2}[\.\-]\d{2,4}$', clean_low) and 'คู่มือ' not in clean_low and 'manual' not in clean_low and 'demo' not in clean_low and 'hours' != clean_low:
                    summary_sheet = name
                    break
        if not summary_sheet and wb.sheetnames:
            summary_sheet = wb.sheetnames[0]

        if summary_sheet:
            # ดึงรหัสจากชื่อชีท เช่น WK.3-4-5.1856
            m_s = re.search(r'(\d{4,5})', summary_sheet)
            if m_s:
                result['dept_code'] = normalize_dept_code(m_s.group(1))
                result['detected'] = True

            ws = wb[summary_sheet]
            # สแกนเฉพาะส่วนหัวตารางแถว 1-6 เท่านั้น เพื่อไม่ให้ชนกับชื่อตำแหน่งพนักงาน (เช่น ผู้จัดการโครงการ ในแถว 10+)
            for r in range(1, 7):
                row_vals = [str(ws.cell(r, c).value or '') for c in range(1, 26)]
                row_str = ' '.join(row_vals).strip()
                if not row_str:
                    continue

                # แถวโครงการ/หน่วยงาน (Row 4 เช่น 'โครงการหน่วยงาน : CN.11856 Pineapple Data Center')
                if ('โครงการ' in row_str or 'หน่วยงาน' in row_str or 'cn.' in row_str.lower()) and not result['project_name']:
                    m_cn = re.search(r'CN\.?\s*(\d+)\s+(.*)', row_str, re.IGNORECASE)
                    if m_cn:
                        result['dept_code'] = normalize_dept_code(m_cn.group(1))
                        clean_name = m_cn.group(2).strip()
                        clean_name = re.sub(r'งวด.*|ประจำเดือน.*', '', clean_name).strip().rstrip(' -:')
                        if clean_name:
                            result['project_name'] = clean_name
                            result['detected'] = True
                    else:
                        m_d = re.findall(r'\b\d{4,5}\b', row_str)
                        if m_d:
                            result['dept_code'] = normalize_dept_code(m_d[0])
                        clean_p = re.sub(r'โครงการหน่วยงาน|โครงการ|หน่วยงาน|CN\.?\d+|[:：\-\(\)]', ' ', row_str, flags=re.IGNORECASE)
                        clean_p = re.sub(r'\s+', ' ', clean_p).strip().rstrip(' -:')
                        if clean_p and len(clean_p) > 2:
                            result['project_name'] = clean_p
                            result['detected'] = True

                # แถวช่วงเวลางวดงาน (Row 5 เช่น 'งวดประจำวันที่ 25/10/2026 - 14/11/2026')
                if 'งวด' in row_str or 'ประจำวันที่' in row_str:
                    d_matches = re.findall(r'(\d{1,2})/(\d{1,2})/(\d{4})', row_str)
                    if len(d_matches) >= 2:
                        d1_d, d1_m, d1_y = int(d_matches[0][0]), int(d_matches[0][1]), int(d_matches[0][2])
                        d2_d, d2_m, d2_y = int(d_matches[1][0]), int(d_matches[1][1]), int(d_matches[1][2])
                        d1_y = convert_year_to_ce(d1_y)
                        d2_y = convert_year_to_ce(d2_y)
                        result['start_date'] = f'{d1_y:04d}-{d1_m:02d}-{d1_d:02d}'
                        result['end_date'] = f'{d2_y:04d}-{d2_m:02d}-{d2_d:02d}'
                        result['year'] = str(d1_y)
                        result['detected'] = True
        # ตรวจจับกะทำงานและระยะผ่อนผัน (Shift & Grace Period)
        shift_info = extract_shift_and_grace_from_wb(wb)
        result['work_rule_desc'] = shift_info.get('rule_desc', '')
        wb.close()
    except Exception:
        pass

    return result


def match_department_option(options_list, dept_code, project_name=""):
    """
    จับคู่ตัวเลือกใน Dropdown ของหน่วยงานให้ตรงกับรหัสหรือชื่อโครงการที่ตรวจพบจาก Excel
    """
    if not options_list:
        return ""
    norm_target = normalize_dept_code(dept_code) if dept_code else ""

    # 1. จับคู่จากรหัสที่แปลงตรงกัน เช่น 1856
    if norm_target:
        for opt in options_list:
            if normalize_dept_code(opt) == norm_target:
                return opt
        for opt in options_list:
            if norm_target in opt or (dept_code and dept_code in opt):
                return opt

    # 2. จับคู่จากคำสำคัญในชื่อโครงการ เช่น Pineapple
    if project_name:
        clean_words = re.sub(r'[^\w\s]', ' ', project_name).split()
        for w in clean_words:
            if len(w) >= 4 and not w.isdigit():
                for opt in options_list:
                    if w.lower() in opt.lower():
                        return opt

    return options_list[0]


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

    def _clean_cell_text(raw_html):
        txt = re.sub(r'<[^>]+>', ' ', raw_html).replace('&nbsp;', ' ')
        return " ".join(txt.split()).strip()

    # Headers
    headers = []
    thead_m = re.search(r'<thead[^>]*>(.*?)</thead>', table_html, re.DOTALL | re.IGNORECASE)
    if thead_m:
        th_matches = re.findall(r'<th[^>]*>(.*?)</th>', thead_m.group(1), re.DOTALL | re.IGNORECASE)
        headers = [_clean_cell_text(th) for th in th_matches]

    # Rows
    tbody_m = re.search(r'<tbody[^>]*>(.*?)</tbody>', table_html, re.DOTALL | re.IGNORECASE)
    rows_data = []
    if tbody_m:
        tr_matches = re.findall(r'<tr[^>]*>(.*?)</tr>', tbody_m.group(1), re.DOTALL | re.IGNORECASE)
        for tr in tr_matches:
            td_matches = re.findall(r'<td[^>]*>(.*?)</td>', tr, re.DOTALL | re.IGNORECASE)
            td_clean = [_clean_cell_text(td) for td in td_matches]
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


def is_excluded_leave_status(status_text):
    """คืนค่า True หากสถานะเป็นการยกเลิก ไม่อนุมัติ หรือปฏิเสธคำขอ"""
    s = str(status_text or "").strip().lower()
    if not s:
        return False
    excluded_kws = (
        "cancel", "reject", "disapprove", "denied", "not approve",
        "ยกเลิก", "ไม่อนุมัติ", "ปฏิเสธ"
    )
    return any(k in s for k in excluded_kws)


def is_waiting_leave_status(status_text):
    """คืนค่า True หากสถานะเป็นการรออนุมัติ (เช่น Waiting Approve, Waiting for approve, รออนุมัติ)"""
    s = str(status_text or "").strip().lower()
    if not s or is_excluded_leave_status(s):
        return False
    return any(k in s for k in ("wait", "pending", "รออนุมัติ", "รอตรวจสอบ", "รอดำเนินการ"))


def parse_leave_status_options(html_text):
    """
    วิเคราะห์ตัวเลือกสถานะจากแท็ก <select name="st"> หรือ <select name="status"> บนหน้าเว็บ CNTIWEB
    คืนค่า dict: {'approved': [...], 'waiting': [...], 'all': [...], 'excluded': [...]}
    """
    res = {'approved': [], 'waiting': [], 'all': [], 'excluded': []}
    if not html_text:
        return res

    m_sel = re.search(
        r'<select[^>]*name=["\'](?:st|status)["\'][^>]*>(.*?)</select>',
        html_text,
        re.DOTALL | re.IGNORECASE
    )
    if not m_sel:
        return res

    options = re.findall(r'<option[^>]*value=["\']([^"\']*)["\'][^>]*>(.*?)</option>', m_sel.group(1), re.DOTALL | re.IGNORECASE)
    for val, raw_lbl in options:
        v = val.strip()
        lbl = " ".join(re.sub(r'<[^>]+>', ' ', raw_lbl).replace('&nbsp;', ' ').split()).strip()
        lbl_low = lbl.lower()

        if is_excluded_leave_status(lbl):
            res['excluded'].append(v)
        elif is_waiting_leave_status(lbl):
            res['waiting'].append(v)
        elif any(k in lbl_low for k in ("all", "ทั้งหมด", "ทุกสถานะ")) or (v in ("", "0", "all") and lbl.startswith("--")):
            res['all'].append(v)
        elif any(k in lbl_low for k in ("complete", "approve", "อนุมัติ")):
            res['approved'].append(v)

    return res


def _find_status_col_index(headers_row):
    """ค้นหาดัชนีคอลัมน์ 'สถานะ' / 'Status' ในตาราง CNTIWEB"""
    for idx, h in enumerate(headers_row):
        h_low = str(h or "").strip().lower()
        if "สถานะ" in h_low or "status" in h_low:
            return idx
    return -1


def _merge_and_filter_cntiweb_tables(dfs, include_waiting=True):
    """
    รวมผลลัพธ์ตาราง HTML จากหลายสถานะเข้าด้วยกัน ลบแถวซ้ำซ้อน
    และกรองแถวสถานะยกเลิก/ไม่อนุมัติออก
    คืนค่า (merged_df, approved_cnt, waiting_cnt, excluded_cnt)
    """
    headers = None
    seen_rows = set()
    kept_rows = []
    approved_cnt = 0
    waiting_cnt = 0
    excluded_cnt = 0

    for df in dfs:
        if df is None or df.empty:
            continue
        first_row = [str(x or "").strip() for x in df.iloc[0].tolist()]
        has_header = any(
            k in " ".join(first_row).lower()
            for k in ("ชื่อพนักงาน", "ประเภทการลา", "ชื่อ-นามสกุล", "วันที่", "สถานะ", "status")
        )
        start_idx = 1 if has_header else 0
        if headers is None and has_header:
            headers = first_row
        col_status = _find_status_col_index(first_row if has_header else (headers or []))

        for i in range(start_idx, len(df)):
            row_vals = [str(x or "").strip() for x in df.iloc[i].tolist()]
            if not any(row_vals):
                continue
            # ข้ามแถว 'No data available in table' ของ DataTables
            if len(row_vals) >= 1 and "no data available" in row_vals[0].lower():
                continue

            status_txt = row_vals[col_status] if (0 <= col_status < len(row_vals)) else ""
            if is_excluded_leave_status(status_txt):
                excluded_cnt += 1
                continue

            is_wait = is_waiting_leave_status(status_txt)
            if is_wait and not include_waiting:
                continue

            dedup_key = tuple(row_vals[:max(1, min(len(row_vals), 7))])
            if dedup_key in seen_rows:
                continue
            seen_rows.add(dedup_key)
            kept_rows.append(row_vals)
            if is_wait:
                waiting_cnt += 1
            else:
                approved_cnt += 1

    if headers is None and not kept_rows:
        return pd.DataFrame(), 0, 0, excluded_cnt

    if headers is not None:
        max_cols = max(len(headers), max((len(r) for r in kept_rows), default=len(headers)))
        hdr_padded = headers + [""] * (max_cols - len(headers))
        rows_padded = [r + [""] * (max_cols - len(r)) for r in kept_rows]
        return pd.DataFrame([hdr_padded] + rows_padded), approved_cnt, waiting_cnt, excluded_cnt

    return pd.DataFrame(kept_rows), approved_cnt, waiting_cnt, excluded_cnt


def fetch_leave_data_from_cntiweb(session, year, dept_code, include_waiting=True, timeout=60):
    """
    Fetch leave data (both Complete/Approved and optionally Waiting Approve) for specified year and department code.
    Returns (success: bool, df: DataFrame, total_rows: int, message: str)
    """
    norm_dept = normalize_dept_code(dept_code)
    base_params = f"year={year}&dept={norm_dept}"
    url_approved = f"{LEAVE_URL}?{base_params}&st=2"
    try:
        res_primary = session.get(url_approved, timeout=timeout, verify=False)
        if res_primary.status_code != 200:
            return False, pd.DataFrame(), 0, f"HTTP Error {res_primary.status_code} จากหน้าค้นหาการลา"

        collected_dfs = [parse_html_table_to_dataframe(res_primary.text, table_id="tb1")]

        if include_waiting:
            st_opts = parse_leave_status_options(res_primary.text)
            extra_st_vals = [v for v in st_opts['waiting'] if v != "2"]
            # หากไม่พบ option ที่มีคำว่า waiting แต่พบ dropdown ที่รองรับ "ทั้งหมด"
            if not extra_st_vals and st_opts['all']:
                extra_st_vals = [v for v in st_opts['all'] if v != "2"]
            # Fallback มาตรฐานของ CNTIWEB CodeIgniter: st=1 คือ Waiting Approve
            if not extra_st_vals and "1" not in st_opts['excluded'] and "1" not in st_opts['approved']:
                extra_st_vals = ["1"]

            for st_val in extra_st_vals:
                try:
                    url_extra = f"{LEAVE_URL}?{base_params}&st={st_val}"
                    res_extra = session.get(url_extra, timeout=timeout, verify=False)
                    if res_extra.status_code == 200:
                        df_extra = parse_html_table_to_dataframe(res_extra.text, table_id="tb1")
                        if df_extra is not None and not df_extra.empty:
                            collected_dfs.append(df_extra)
                except Exception:
                    pass

        merged_df, app_cnt, wait_cnt, excl_cnt = _merge_and_filter_cntiweb_tables(
            collected_dfs,
            include_waiting=include_waiting
        )

        total_records = app_cnt + wait_cnt
        if total_records == 0:
            return True, merged_df, 0, f"ไม่พบข้อมูลวันลาของหน่วยงาน {dept_code} ประจำปี {year}"

        if include_waiting:
            msg = f"ดึงข้อมูลวันลาสำเร็จ {total_records:,} รายการ (อนุมัติแล้ว {app_cnt:,} • รออนุมัติ {wait_cnt:,})"
        else:
            msg = f"ดึงข้อมูลวันลาอนุมัติสำเร็จ {total_records:,} รายการ"
        return True, merged_df, total_records, msg
    except requests.exceptions.Timeout:
        return False, pd.DataFrame(), 0, "การดึงข้อมูลวันลาหมดเวลา (Server ใช้เวลาประมวลผลนานเกินกำหนด)"
    except Exception as e:
        return False, pd.DataFrame(), 0, f"เกิดข้อผิดพลาดในการดึงข้อมูลวันลา: {str(e)}"


def fetch_attendance_data_from_cntiweb(session, dept_code, start_date_str, end_date_str, include_waiting=True, timeout=45):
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

        df_raw = parse_html_table_to_dataframe(res.text, table_id="tb1")
        merged_df, app_cnt, wait_cnt, _ = _merge_and_filter_cntiweb_tables(
            [df_raw],
            include_waiting=include_waiting
        )
        total_records = app_cnt + wait_cnt
        if total_records == 0:
            return True, merged_df, 0, f"ไม่พบข้อมูลใบแจ้งเวลาทำงานของหน่วยงาน {dept_code} ช่วงวันที่ {start_date_str} ถึง {end_date_str}"

        return True, merged_df, total_records, f"ดึงข้อมูลใบแจ้งเวลาทำงานสำเร็จ {total_records:,} รายการ"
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
