# -*- coding: utf-8 -*-
"""
Pure Time, Scan, Leave, Holiday & Employee Name Rules for CNT STAFF TIME AUTOMATION.
Zero UI / zero disk-write module extracted cleanly from app.py.
"""

import re
from datetime import datetime, timedelta, time, date
import pandas as pd


def get_default_column_config():
    """คืนค่าคอนฟิกตำแหน่งคอลัมน์มาตรฐาน"""
    return {
        'emp_id_col': 'A',
        'emp_name_col': 'B',
        'scan_col': 'E',
        'leave_type_col': 'G',
        'time_in_col': 'J',
        'time_out_col': 'K',
        'checkin_col': 'L',
        'checkout_col': 'M',
        'leave_code_col': 'Q',
        'start_row': 2
    }


def extract_emp_id(emp_str):
    """
    ดึงเฉพาะรหัสพนักงานที่เป็นตัวเลข ตัด 0 นำหน้าออก เช่น 'A05114 : นายนพดล' -> '5114'
    """
    if not emp_str or str(emp_str) == 'nan':
        return ""
    match = re.search(r'\d+', str(emp_str))
    if match:
        digits = match.group(0)
        return digits.lstrip('0')
    return str(emp_str).strip()


def to_decimal_hours(val):
    """
    แปลงค่าเวลาในเซลล์เป็นตัวเลขชั่วโมง เช่น 7:30 -> 7.5, 18:30 -> 18.5
    """
    if val is None or str(val) == 'nan':
        return None
    if isinstance(val, time):
        return val.hour + val.minute / 60.0 + val.second / 3600.0
    if isinstance(val, datetime):
        return val.hour + val.minute / 60.0 + val.second / 3600.0
    if isinstance(val, (int, float)):
        if 0 <= val <= 1.0:
            return val * 24.0
        if 1.0 < val < 24.0:
            return float(val)
        return None
    if isinstance(val, str):
        val = val.strip()
        m = re.search(r'(\d{1,2}):(\d{2})(?::(\d{2}))?', val)
        if m:
            h = int(m.group(1))
            mi = int(m.group(2))
            return h + mi / 60.0
    return None


AFTER_MIDNIGHT_CHECKOUT_CUTOFF = 4.0  # เวลา 00:00 - 04:00 น. ถือเป็นเวลาเลิกงานหลังเที่ยงคืนของวันเดิม


def is_after_midnight_checkout(t_dec):
    """คืนค่า True หากเป็นเวลาหลังเที่ยงคืนถึง 04:00 น. ของวันถัดไป (00:00 - 04:00)"""
    return t_dec is not None and 0.0 <= t_dec <= AFTER_MIDNIGHT_CHECKOUT_CUTOFF


def normalize_workday_decimal(t_dec):
    """แปลงเวลาช่วง 00:00 - 04:00 น. เป็น 24.0 - 28.0 ชม. เพื่อเรียงลำดับและคำนวณชั่วโมงทำงานต่อเนื่องข้ามเที่ยงคืน"""
    if is_after_midnight_checkout(t_dec):
        return t_dec + 24.0
    return t_dec


def _extract_scan_tokens(scan_val):
    """แยกเวลาสแกนรูปแบบ HH:MM จากค่าในเซลล์ โดยคงลำดับเดิมไว้"""
    if scan_val is None:
        return []
    if isinstance(scan_val, (time, datetime)):
        return [f"{scan_val.hour:02d}:{scan_val.minute:02d}"]
    s = str(scan_val).strip()
    if not s or s.lower() in ('none', 'nan', '-', 'ไม่ได้แสกน', 'ไม่ได้สแกน'):
        return []
    tokens = []
    for part in re.findall(r'\b\d{1,2}:\d{2}\b', s):
        hh, mm = part.split(':')
        h_int, m_int = int(hh), int(mm)
        if 0 <= h_int <= 23 and 0 <= m_int <= 59:
            tokens.append(f"{h_int:02d}:{m_int:02d}")
    return tokens


def split_leading_after_midnight_scans(scan_val):
    """
    แยกเวลาสแกนช่วงหลังเที่ยงคืนถึง 04:00 น. ที่อยู่ต้นรายการของอีกวัน (D+1)
    ก่อนจะพบเวลาเข้างานภาคกลางวัน (> 04:00) เช่น:
    - '01:25' -> (['01:25'], [])
    - '01:25 07:30 18:30' -> (['01:25'], ['07:30', '18:30'])
    - '07:20 01:25' -> ([], ['07:20', '01:25'])
    """
    tokens = _extract_scan_tokens(scan_val)
    leading_night = []
    remaining = []
    seen_daytime = False
    for tok in tokens:
        td = to_decimal_hours(tok)
        if not seen_daytime and is_after_midnight_checkout(td):
            leading_night.append(tok)
        else:
            seen_daytime = True
            remaining.append(tok)
    return leading_night, remaining


def _has_daytime_scan_token(tokens):
    """คืนค่า True หากมีเวลาสแกนที่ไม่ใช่ช่วงหลังเที่ยงคืนถึง 04:00 น. (> 04:00)"""
    for tok in tokens:
        td = to_decimal_hours(tok)
        if td is not None and not is_after_midnight_checkout(td):
            return True
    return False


def _has_after_midnight_scan_token(tokens):
    """คืนค่า True หากมีเวลาสแกนช่วงหลังเที่ยงคืนถึง 04:00 น. (00:00 - 04:00)"""
    for tok in tokens:
        if is_after_midnight_checkout(to_decimal_hours(tok)):
            return True
    return False


def calculate_checkout_time(time_val):
    """
    คำนวณเวลาออก (Check-out) ตามระเบียบบริษัท:
    - เริ่มต้นที่ 16:30 เป็นต้นไป (และรองรับเลิกงานหลังเที่ยงคืนถึง 04:00 น. ของอีกวัน)
    - ปัดเศษนาทีลงเป็นช่วงละ 30 นาที (:00 หรือ :30)
      เช่น 16:55 -> 16:30
          17:00 -> 17:00
          17:10 -> 17:00 (ปัดเศษลงตามหลักเกณฑ์)
          17:33 -> 17:30
          18:01 -> 18:00
          18:31 -> 18:30
          01:25 -> 01:00
          02:45 -> 02:30
    """
    h, m = None, None
    if isinstance(time_val, (time, datetime)):
        h = time_val.hour
        m = time_val.minute
    elif isinstance(time_val, (int, float)):
        if 0 <= time_val < 1.0:
            tot_sec = int(round(time_val * 86400))
            h = (tot_sec // 3600) % 24
            m = (tot_sec % 3600) // 60
        else:
            h = int(time_val)
            m = int(round((time_val - h) * 60))
    elif isinstance(time_val, str):
        match = re.search(r'(\d{1,2}):(\d{2})', time_val)
        if match:
            h = int(match.group(1))
            m = int(match.group(2))
            
    if h is None or m is None:
        return time(16, 30)

    rounded_m = 0 if m < 30 else 30

    # รองรับเวลาเลิกงานหลังเที่ยงคืนจนถึง 04:00 น. ของอีกวัน
    t_dec = h + m / 60.0
    if is_after_midnight_checkout(t_dec):
        if h == 4:
            return time(4, 0)
        return time(h, rounded_m)
        
    # เวลาปกติเริ่มต้นที่ 16:30 เป็นต้นไป
    if h < 16 or (h == 16 and m < 30):
        return time(16, 30)
        
    # ปัดเศษลงเป็นช่วงละ 30 นาที (:00 หรือ :30)
    return time(h, rounded_m)


def calculate_holiday_checkout_time(latest_dec):
    """
    คำนวณเวลาออกสำหรับวันหยุด/วันอาทิตย์ (ช่วงบ่าย 12:00 - 16:00 น.)
    หรือแปลงชั่วโมงทศนิยม (เช่น 24.5 -> 00:30, 25.417 -> 01:00) เป็น datetime.time
    ปัดเศษนาทีลงช่วงละ 30 นาที (:00 หรือ :30) สอดคล้องกับสูตร FLOOR ของ Excel
    """
    if latest_dec is None:
        return None
    total_mins = int(round((latest_dec % 24.0) * 60))
    h = (total_mins // 60) % 24
    m = total_mins % 60
    return time(h, 30 if m >= 30 else 0)


def calculate_checkin_time_ceiling(time_val):
    """
    คำนวณเวลาเข้างาน (Check-in) ปัดเศษขึ้นเป็นช่วงละ 30 นาที ขั้นต่ำ 07:30 น.
    สอดคล้องกับสูตร Time-In ของ Excel: MAX(07:30, 07:30 + CEILING((t - 07:30), 0.5))
    เช่น 07:25 -> 07:30, 07:33 -> 08:00, 09:29 -> 09:30, 09:31 -> 10:00, 12:55 -> 13:00
    """
    t_dec = to_decimal_hours(time_val)
    if t_dec is None:
        return time(7, 30)
    total_mins = int(round((t_dec % 24.0) * 60))
    base_mins = 7 * 60 + 30
    if total_mins <= base_mins:
        return time(7, 30)
    diff = total_mins - base_mins
    ceiled_diff = ((diff + 29) // 30) * 30
    res_mins = base_mins + ceiled_diff
    h = (res_mins // 60) % 24
    m = res_mins % 60
    return time(h, m)


def check_fingerprint_scans(val):
    """
    ตรวจสอบข้อมูลการสแกนนิ้วดิบ (ช่อง E / Time ของไฟล์ STAFF TIME)
    - ช่วงเช้า: หลัง 04:00 - 11:59 น. (has_in)
    - ช่วงบ่าย/เย็น/ดึกข้ามวัน: ตั้งแต่ 12:00 น. เป็นต้นไป และหลังเที่ยงคืนถึง 04:00 น. (has_out)
    คืนค่าเป็น (has_in, has_out, scans_list, earliest_dec, latest_dec)
    โดย earliest_dec / latest_dec แปลงช่วง 00:00 - 04:00 เป็น 24.0 - 28.0 เพื่อเรียงลำดับข้ามเที่ยงคืนถูกต้อง
    """
    if val is None or str(val) == 'nan':
        return False, False, [], None, None

    raw_hm_pairs = []
    val_str = str(val).strip()
    matches = re.findall(r'(\d{1,2}):(\d{2})', val_str)
    if matches:
        for h_str, m_str in matches:
            raw_hm_pairs.append((int(h_str), int(m_str)))
    elif isinstance(val, (datetime, time)):
        raw_hm_pairs.append((val.hour, val.minute))

    scans_list = []
    has_in = False
    has_out = False
    dec_times = []

    for h, mi in raw_hm_pairs:
        time_str = f"{h:02d}:{mi:02d}"
        if time_str not in scans_list:
            scans_list.append(time_str)
        t_dec = h + mi / 60.0
        dec_times.append(normalize_workday_decimal(t_dec))
        if AFTER_MIDNIGHT_CHECKOUT_CUTOFF < t_dec < 12.0:
            has_in = True
        elif t_dec >= 12.0 or is_after_midnight_checkout(t_dec):
            has_out = True

    earliest_dec = min(dec_times) if dec_times else None
    latest_dec = max(dec_times) if dec_times else None

    return has_in, has_out, scans_list, earliest_dec, latest_dec


def is_valid_time(val):
    """
    ตรวจสอบว่าเป็นเวลาที่ถูกต้อง (ไม่ใช่ None, ไม่ใช่ 'ไม่ได้แสกน'/'ไม่ได้สแกน', และไม่ใช่ 0:00)
    รองรับทั้ง time, datetime, float/int (decimal fraction ของวันใน Excel), และ string
    """
    if val is None:
        return False
    if isinstance(val, (time, datetime)):
        return not (val.hour == 0 and val.minute == 0)
    if isinstance(val, (int, float)):
        return val > 0.001
    s = str(val).strip()
    if not s or s in ['None', 'ไม่ได้แสกน', 'ไม่ได้สแกน', '0:00', '00:00', '0:00:00', '0', '#VALUE!', '-']:
        return False
    m = re.match(r'^(\d{1,2}):(\d{2})', s)
    if m:
        h, mi = int(m.group(1)), int(m.group(2))
        return not (h == 0 and mi == 0)
    return False


def format_time_val(val):
    """จัดรูปแบบค่าเวลาให้เป็น HH:MM สำหรับแสดงผลและใส่ในหมายเหตุ"""
    if isinstance(val, (time, datetime)):
        return f"{val.hour:02d}:{val.minute:02d}"
    s = str(val).strip()
    m = re.match(r'^(\d{1,2}):(\d{2})', s)
    if m:
        return f"{int(m.group(1)):02d}:{int(m.group(2)):02d}"
    return s


def calculate_net_work_hours(start_dec, end_dec):
    """
    คำนวณชั่วโมงทำงานสุทธิ (ชั่วโมง) โดยไม่นับเวลาพักเที่ยง 12:00 - 13:00 น. (สูงสุด 1 ชม.)
    สอดคล้องกับสูตรคอลัมน์ Total ของไฟล์ STAFF TIME:
    (End - Start) - MAX(0, MIN(End, 13:00) - MAX(Start, 12:00))
    """
    if start_dec is None or end_dec is None or end_dec <= start_dec:
        return None
    gross_hours = end_dec - start_dec
    lunch_overlap = max(0.0, min(end_dec, 13.0) - max(start_dec, 12.0))
    return max(0.0, gross_hours - lunch_overlap)


def _resolve_time_component(adj_val, has_adj, actual_val, has_actual, raw_dec, scans_list, pick_earliest=True):
    """คืนค่า (dec_hours, hhmm_str) โดยยึด Check-in/Out -> Time-In/Out -> สแกนดิบ (รองรับช่วงหลังเที่ยงคืนถึง 04:00 น.)"""
    is_checkout = not pick_earliest
    if has_adj:
        d = to_decimal_hours(adj_val)
        return (normalize_workday_decimal(d) if is_checkout else d), format_time_val(adj_val)
    if has_actual:
        d = to_decimal_hours(actual_val)
        return (normalize_workday_decimal(d) if is_checkout else d), format_time_val(actual_val)
    if raw_dec is not None:
        raw_pairs = []
        for s in (scans_list or []):
            sd = to_decimal_hours(s)
            if sd is not None:
                sort_sd = normalize_workday_decimal(sd)
                raw_pairs.append((sort_sd, s))
        if raw_pairs:
            chosen = min(raw_pairs, key=lambda x: x[0]) if pick_earliest else max(raw_pairs, key=lambda x: x[0])
            return raw_dec, chosen[1]
        h = int(raw_dec)
        mi = int(round((raw_dec - h) * 60))
        if mi >= 60:
            h += 1
            mi = 0
        return raw_dec, f"{h % 24:02d}:{mi:02d}"
    return None, ""


def is_partial_leave_afternoon(hrs, e_min, e_max, start_time_raw=""):
    """
    จำแนกว่าการลาไม่เต็มวัน (Partial Leave) เป็นการลาช่วงบ่าย (True) หรือลาช่วงเช้า (False)
    อิงจากเวลาสแกนดิบจริงและจำนวนชั่วโมงที่ลา:
    - มีสแกนอย่างน้อย 2 ช่วงเวลา (e_max - e_min >= 0.5 ชม.):
        * เริ่มเข้างานตั้งแต่ 11:30 น. ขึ้นไป -> ลาช่วงเช้า (False)
        * สแกนออกตั้งแต่ 16:00 น. (รวมหลังเที่ยงคืนถึง 04:00 น.) -> ลาช่วงเช้า (False)
        * เข้างานช่วงเช้า (< 11:30 น.) และสแกนออกก่อน 16:00 น. -> ลาช่วงบ่าย (True)
    - มีสแกนเพียงเวลาเดียว หรือเวลาซ้ำกัน (เช่น '09:29 09:29' หรือ '07:20'):
        * เข้า >= 12:00 น. -> ลาช่วงเช้า (False)
        * เทียบเวลาสแกนกับ 'เวลาเริ่มงานหลังลาเช้า' (07:30 + hrs [+1 ชม. หากข้าม 12:00-13:00]) กับ 'เวลาเข้าปกติ 07:30'
    """
    if e_min is None or e_max is None:
        m_t = re.search(r'(\d{1,2}):(\d{2})', str(start_time_raw or ''))
        return (int(m_t.group(1)) >= 12) if m_t else True

    if (e_max - e_min) >= 0.5:
        if e_min >= 11.5:
            return False
        if e_max >= 16.0:
            return False
        return True

    if e_min >= 12.0:
        return False

    if hrs is not None and hrs > 0:
        expected_late_in = 7.5 + hrs
        if expected_late_in > 12.0:
            expected_late_in += 1.0
        if abs(e_min - expected_late_in) <= abs(e_min - 7.5):
            return False

    return e_min < 12.0


def evaluate_half_day_leave_requirement(t_in_dec, t_out_dec, checkout_explicit_missing=False):
    """
    ตรวจจับเฉพาะพนักงานที่มาทำงานไม่ครบ 8 ชม. (ไม่นับพัก 1 ชม.) และเข้าข่ายต้องมีใบลาครึ่งวัน:
    - ต้องลาครึ่งวันเช้า: เข้างานตั้งแต่ 12:00 น. ขึ้นไป (ขาดช่วงเช้า) และทำงานสุทธิ < 8.0 ชม.
    - ต้องลาครึ่งวันบ่าย: เข้าช่วงเช้า (< 12:00 น.) และออก <= 14:00 น.
      (หรือออก < 16:00 น. โดยช่อง Check-Out ระบุว่า 'ไม่ได้แสกน') และทำงานสุทธิ < 8.0 ชม.
    ไม่ติดตามกรณีเข้าสายช่วงเช้า (< 12:00 น.) ที่อยู่ทำงานจนถึงเวลาเลิกงานปกติ (>= 16:00 น.)
    คืนค่า dict {'half_type': 'morning'|'afternoon', 'net_hours': float} หรือ None
    """
    net_hours = calculate_net_work_hours(t_in_dec, t_out_dec)
    if net_hours is None or net_hours >= (8.0 - 1e-6):
        return None

    clean_hours = round(net_hours, 1) if abs(net_hours - round(net_hours, 1)) < 1e-4 else round(net_hours, 2)

    if t_in_dec >= 12.0:
        return {'half_type': 'morning', 'net_hours': clean_hours}

    if t_out_dec <= 14.0 or (t_out_dec < 16.0 and checkout_explicit_missing):
        return {'half_type': 'afternoon', 'net_hours': clean_hours}

    return None


def clean_thai_name(name):
    """
    ตัดคำนำหน้าชื่อภาษาไทยและภาษาอังกฤษ และตัดช่องว่างส่วนเกินออก
    เพื่อใช้เปรียบเทียบชื่อพนักงานอย่างแม่นยำ (Double-check)
    """
    if not name or str(name) == 'nan':
        return ""
    s = str(name).strip()
    s = re.sub(r'^[A-Za-z]?\d+\s*[:\-\.]\s*', '', s).strip()
    prefixes = [
        'นางสาว', 'น.ส.', 'น.ส', 'นาย', 'นาง', 
        'MR.', 'MR ', 'MISS.', 'MISS ', 'MRS.', 'MRS '
    ]
    upper_s = s.upper()
    for prefix in prefixes:
        if upper_s.startswith(prefix.upper()):
            s = s[len(prefix):].strip()
            break
    return re.sub(r'\s+', ' ', s).strip()


def check_name_similarity(name1, name2):
    """
    ตรวจสอบความสอดคล้องกันของชื่อพนักงานเพื่อทำ Double-Check
    ป้องกันการบันทึกผิดคนกรณีชีท STAFF TIME พิมพ์รหัสพนักงานผิด
    """
    c1 = clean_thai_name(name1)
    c2 = clean_thai_name(name2)
    if not c1 or not c2:
        return True  # ถ้าไม่มีชื่อในชีท ให้ถือว่าผ่านการตรวจ
        
    parts1 = c1.split()
    parts2 = c2.split()
    
    first1 = parts1[0] if parts1 else ""
    first2 = parts2[0] if parts2 else ""
    
    if first1 and first2 and first1 == first2:
        return True
    if (len(first1) >= 3 and first1 in c2) or (len(first2) >= 3 and first2 in c1):
        return True
        
    return False


def convert_year_to_ce(y):
    """
    แปลงปีเป็น ค.ศ. 4 หลัก รองรับทั้ง:
    - ปี พ.ศ. 4 หลัก (เช่น 2569 -> 2026)
    - ปี พ.ศ. 2 หลัก (เช่น 69 -> 2026, 70 -> 2027)
    - ปี ค.ศ. 2 หลัก (เช่น 26 -> 2026, 27 -> 2027)
    - ปี ค.ศ. 4 หลัก (เช่น 2026 -> 2026)
    """
    if y >= 2500:
        return y - 543
    if 40 <= y < 100:
        return 2500 + y - 543
    if y < 40:
        return 2000 + y
    return y


def clean_leave_text(raw_val):
    """
    ตัดชื่อวันลาภาษาไทยเอาเฉพาะข้อความก่อนเครื่องหมาย '-' เช่น 'ลาป่วย - Sick Leave' -> 'ลาป่วย'
    """
    if not raw_val or str(raw_val) == 'nan':
        return ""
    text = str(raw_val).strip()
    if '-' in text:
        text = text.split('-')[0].strip()
    return text


def get_leave_code(leave_name):
    """
    แปลงประเภทการลาเป็นตัวอักษรลงช่อง Q:
    - ลาพักร้อน -> พ
    - ลาป่วย -> ป
    - ลากิจ -> อ
    - ลาไม่รับเงินเดือน / ลาโดยไม่ได้รับค่าจ้าง / อื่นๆ -> อ
    """
    if "ลาพักร้อน" in leave_name:
        return "พ"
    elif "ลาป่วย" in leave_name:
        return "ป"
    elif "ลากิจ" in leave_name:
        return "อ"
    elif "ไม่รับเงินเดือน" in leave_name or "ไม่ได้รับค่าจ้าง" in leave_name or "ไม่รับค่าจ้าง" in leave_name or "without pay" in str(leave_name).lower() or "unpaid" in str(leave_name).lower():
        return "อ"
    return "อ"


def is_unpaid_leave(leave_type_text):
    """
    ตรวจสอบว่าเป็นการลาแบบไม่ได้รับค่าจ้าง (Leave without pay / Unpaid leave) หรือไม่
    ครอบคลุมทั้ง 'ลาไม่ได้รับค่าจ้าง', 'ไม่รับค่าจ้าง', 'ไม่รับเงินเดือน', 'without pay', 'unpaid', 'no pay'
    """
    if not leave_type_text or str(leave_type_text).lower() in ['none', 'nan', '']:
        return False
    t = str(leave_type_text).strip().lower()
    return any(kw in t for kw in [
        "ไม่ได้รับค่าจ้าง",
        "ไม่รับค่าจ้าง",
        "ไม่รับเงินเดือน",
        "without pay",
        "unpaid",
        "no pay"
    ])


def is_partial_unpaid_leave_text(leave_type_text):
    """
    ตรวจสอบว่าข้อความในช่องประเภทการลาเป็นการลาไม่เต็มวันแบบไม่ได้รับค่าจ้างหรือไม่
    เช่น 'ลาโดยไม่ได้รับค่าจ้าง 3.5 ชม.' (ไม่รวมลาเต็มวันที่ไม่มีระบุชั่วโมง/ครึ่งวัน)
    """
    if not is_unpaid_leave(leave_type_text):
        return False
    s = str(leave_type_text).strip()
    return any(tok in s for tok in ("ชม.", "ชั่วโมง", "ครึ่งวัน"))


def parse_leave_duration(dur_raw):
    """
    แยกวิเคราะห์ระยะเวลาการลา เช่น '0 วัน 4 ชั่วโมง 150 นาที' -> is_partial=True, hrs=4.25
    แก้ปัญหาระบบภายนอกส่งนาทีมีเลขศูนย์ต่อท้าย (150 -> 15 นาที, 450 -> 45 นาที, 300 -> 30 นาที)
    """
    if dur_raw is None:
        return False, None
    dur_str = str(dur_raw).strip()
    if not dur_str or dur_str.lower() == 'nan':
        return False, None

    m_d = re.search(r'(\d+)\s*วัน', dur_str)
    m_h = re.search(r'(\d+)\s*ชั่วโมง', dur_str)
    m_m = re.search(r'(\d+)\s*นาที', dur_str)

    if m_d or m_h or m_m:
        days_cnt = int(m_d.group(1)) if m_d else 0
        hours_cnt = int(m_h.group(1)) if m_h else 0
        mins_cnt = int(m_m.group(1)) if m_m else 0
        # แก้ปัญหาระบบภายนอกส่งนาทีมีเลข 0 เกินมา เช่น 150 นาที = 15 นาที, 450 นาที = 45 นาที
        if mins_cnt in [150, 450, 300] or (mins_cnt >= 60 and mins_cnt % 10 == 0 and (mins_cnt // 10) < 60):
            mins_cnt = mins_cnt // 10
        if days_cnt == 0 and (hours_cnt > 0 or mins_cnt > 0):
            hrs = round(hours_cnt + mins_cnt / 60.0, 2)
            return True, hrs
        return False, None

    try:
        f_dur = float(dur_str)
        if 0 < f_dur < 1.0:
            hrs = round(f_dur * 8.0, 2)
            return True, hrs
    except Exception:
        pass

    return False, None


COMPANY_HOLIDAYS_2026 = {
    # ประกาศ บมจ.คริสเตียนีและนีลเส็น (ไทย) ที่ HR/A019/2025 (15 วัน)
    date(2026, 1, 1): "วันขึ้นปีใหม่",
    date(2026, 1, 2): "วันหยุดทำการเพิ่มเป็นกรณีพิเศษ",
    date(2026, 3, 3): "วันมาฆบูชา",
    date(2026, 4, 13): "วันสงกรานต์",
    date(2026, 4, 14): "วันสงกรานต์",
    date(2026, 4, 15): "วันสงกรานต์",
    date(2026, 5, 1): "วันแรงงานแห่งชาติ",
    date(2026, 6, 1): "ชดเชยวันวิสาขบูชา",
    date(2026, 6, 3): "วันเฉลิมพระชนมพรรษา สมเด็จพระนางเจ้าสุทิดาฯ",
    date(2026, 7, 28): "วันเฉลิมพระชนมพรรษา พระบาทสมเด็จพระเจ้าอยู่หัว",
    date(2026, 8, 12): "วันเฉลิมพระชนมพรรษา สมเด็จพระนางเจ้าสิริกิติ์ฯ และวันแม่แห่งชาติ",
    date(2026, 10, 13): "วันนวมินทรมหาราช",
    date(2026, 10, 23): "วันปิยมหาราช",
    date(2026, 12, 5): "วันคล้ายวันพระบรมราชสมภพ ร.9 / วันชาติ / วันพ่อแห่งชาติ",
    date(2026, 12, 31): "วันสิ้นปี",
}


COMPANY_HOLIDAYS_2027 = {
    # ประกาศ บมจ.คริสเตียนีและนีลเส็น (ไทย) ที่ HR/A031/2026 (15 วัน)
    date(2027, 1, 1): "วันขึ้นปีใหม่",
    date(2027, 2, 22): "ชดเชยวันมาฆบูชา",
    date(2027, 4, 6): "วันจักรี",
    date(2027, 4, 13): "วันสงกรานต์",
    date(2027, 4, 14): "วันสงกรานต์",
    date(2027, 4, 15): "วันสงกรานต์",
    date(2027, 5, 1): "วันแรงงานแห่งชาติ",
    date(2027, 5, 20): "วันวิสาขบูชา",
    date(2027, 6, 3): "วันเฉลิมพระชนมพรรษา สมเด็จพระนางเจ้าสุทิดาฯ",
    date(2027, 7, 19): "ชดเชยวันอาสาฬหบูชา",
    date(2027, 7, 28): "วันเฉลิมพระชนมพรรษา พระบาทสมเด็จพระเจ้าอยู่หัว",
    date(2027, 8, 12): "วันเฉลิมพระชนมพรรษา สมเด็จพระนางเจ้าสิริกิติ์ฯ และวันแม่แห่งชาติ",
    date(2027, 10, 13): "วันนวมินทรมหาราช",
    date(2027, 12, 6): "ชดเชยวันคล้ายวันพระบรมราชสมภพ ร.9 / วันชาติ / วันพ่อแห่งชาติ",
    date(2027, 12, 31): "วันสิ้นปี",
}


def is_company_holiday(target_date, ws=None, leave_code_col=None):
    """
    ตรวจสอบว่าเป็นวันหยุดบริษัทหรือไม่:
    1. ตรวจสอบตามปฏิทินวันหยุดประจำปี 2569 (2026) ของ บมจ.คริสเตียนีและนีลเส็น (ไทย)
    2. ตรวจสอบจากในชีทว่ามีการกรอก 'น' ในช่องสถานะวันลา (Q หรือ P) เป็นจำนวนมาก (>= 3 แถว) หรือไม่
    """
    if isinstance(target_date, datetime):
        target_date = target_date.date()
    elif not isinstance(target_date, date):
        return False, None

    if target_date in COMPANY_HOLIDAYS_2026:
        return True, COMPANY_HOLIDAYS_2026[target_date]

    if target_date in COMPANY_HOLIDAYS_2027:
        return True, COMPANY_HOLIDAYS_2027[target_date]

    # ตรวจสอบวันหยุดประจำปีแบบระบุเดือน-วัน
    month_day_holidays = {
        (1, 1): "วันขึ้นปีใหม่",
        (1, 2): "วันหยุดทำการเพิ่มเป็นกรณีพิเศษ",
        (4, 13): "วันสงกรานต์",
        (4, 14): "วันสงกรานต์",
        (4, 15): "วันสงกรานต์",
        (5, 1): "วันแรงงานแห่งชาติ",
        (6, 3): "วันเฉลิมพระชนมพรรษา สมเด็จพระนางเจ้าสุทิดาฯ",
        (7, 28): "วันเฉลิมพระชนมพรรษา พระบาทสมเด็จพระเจ้าอยู่หัว",
        (8, 12): "วันเฉลิมพระชนมพรรษา สมเด็จพระนางเจ้าสิริกิติ์ฯ และวันแม่แห่งชาติ",
        (10, 13): "วันนวมินทรมหาราช",
        (10, 23): "วันปิยมหาราช",
        (12, 5): "วันพ่อแห่งชาติ / วันชาติ",
        (12, 31): "วันสิ้นปี",
    }
    md = (target_date.month, target_date.day)
    if md in month_day_holidays:
        return True, month_day_holidays[md]

    # ตรวจสอบจากข้อมูลในชีท หากมีตัวย่อ 'น' ในช่องสถานะวันลา ตั้งแต่ 3 แถวขึ้นไป
    if ws is not None:
        check_cols = [leave_code_col] if leave_code_col else ['Q', 'P']
        for c_col in check_cols:
            if not c_col:
                continue
            count_nor = 0
            max_check = min(ws.max_row, 30)
            for r in range(2, max_check + 1):
                val_q = str(ws[f"{c_col}{r}"].value or '').strip()
                if val_q == 'น':
                    count_nor += 1
                    if count_nor >= 3:
                        return True, "วันหยุดบริษัท (ตรวจพบ 'น' ในชีท)"

    return False, None


def parse_date_to_date_obj(val):
    """
    แปลงค่าวันที่เป็น datetime.date รองรับทุกรูปแบบ:
    - DD/MM/YYYY, DD.MM.YYYY, DD-MM-YYYY (ทั้งปี พ.ศ. และ ค.ศ.)
    - YYYY-MM-DD (ISO format)
    - datetime, pd.Timestamp, date
    """
    if val is None or str(val) == 'nan':
        return None
    if isinstance(val, date) and not isinstance(val, datetime):
        return val
    if isinstance(val, (datetime, pd.Timestamp)):
        return val.date()
    val_str = str(val).strip()
    if not val_str or val_str.lower() in ('none', 'nan', '-'):
        return None

    # 1. รูปแบบ ISO: YYYY-MM-DD
    m_iso = re.match(r'^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})', val_str)
    if m_iso:
        y_raw = int(m_iso.group(1))
        y = convert_year_to_ce(y_raw)
        mo = int(m_iso.group(2))
        d = int(m_iso.group(3))
        try:
            return date(y, mo, d)
        except ValueError:
            pass

    # 2. รูปแบบมาตรฐาน: DD/MM/YYYY หรือ DD.MM.YYYY หรือ DD-MM-YYYY
    m_dmy = re.match(r'^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})', val_str)
    if m_dmy:
        d = int(m_dmy.group(1))
        mo = int(m_dmy.group(2))
        y_raw = int(m_dmy.group(3))
        y = convert_year_to_ce(y_raw)
        try:
            return date(y, mo, d)
        except ValueError:
            pass

    return None


def normalize_emp_id(val):
    """ทำความสะอาดรหัสพนักงานให้เปรียบเทียบตรงกัน 100% (เช่น ตัด .0 หรือช่องว่างส่วนเกิน)"""
    if val is None:
        return ""
    val_str = str(val).strip()
    if not val_str or val_str.lower() in ('none', 'nan', '-'):
        return ""
    if val_str.endswith('.0'):
        val_str = val_str[:-2]
    return val_str


def merge_scan_times(existing_str, new_str):
    """
    รวมเวลาสแกนหลายรายการของคนเดียวกันในวันเดียวกันเข้าด้วยกัน โดยเรียงตามลำดับเวลาและตัดค่าซ้ำ
    รองรับทั้งกรณีไฟล์สแกนมี 1 สแกนต่อแถว (เช่น สแกนเข้าและสแกนออกคนละแถว) หรือมีหลายสแกนในแถวเดียว
    """
    times = []
    for s in [existing_str, new_str]:
        if not s or str(s).lower() in ('none', 'nan', '-', 'ไม่ได้แสกน'):
            continue
        parts = re.findall(r'\b\d{1,2}:\d{2}\b', str(s))
        times.extend(parts)
    if not times:
        return new_str or ""
    unique_times = []
    for t in times:
        hh, mm = t.split(':')
        fmt_t = f"{int(hh):02d}:{int(mm):02d}"
        if fmt_t not in unique_times:
            unique_times.append(fmt_t)
    unique_times.sort(key=lambda t: normalize_workday_decimal(to_decimal_hours(t)) or 0.0)
    return " ".join(unique_times)


