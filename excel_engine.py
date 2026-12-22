# -*- coding: utf-8 -*-
"""
Safe Excel I/O, OOXML Drawing Preservation, Timestamped Backup, Formula Helpers,
and Fingerprint Scan Injection Engine for CNT STAFF TIME AUTOMATION.
"""

import os
import sys
import io
import re
import csv
import json
import shutil
import zipfile
from datetime import datetime, timedelta, time, date
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd

from time_rules import (
    get_default_column_config,
    extract_emp_id,
    to_decimal_hours,
    AFTER_MIDNIGHT_CHECKOUT_CUTOFF,
    is_after_midnight_checkout,
    normalize_workday_decimal,
    _extract_scan_tokens,
    split_leading_after_midnight_scans,
    _has_daytime_scan_token,
    _has_after_midnight_scan_token,
    calculate_checkout_time,
    calculate_holiday_checkout_time,
    calculate_checkin_time_ceiling,
    check_fingerprint_scans,
    is_valid_time,
    format_time_val,
    calculate_net_work_hours,
    _resolve_time_component,
    is_partial_leave_afternoon,
    evaluate_half_day_leave_requirement,
    clean_thai_name,
    check_name_similarity,
    convert_year_to_ce,
    clean_leave_text,
    get_leave_code,
    is_unpaid_leave,
    is_partial_unpaid_leave_text,
    parse_leave_duration,
    COMPANY_HOLIDAYS_2026,
    COMPANY_HOLIDAYS_2027,
    is_company_holiday,
    parse_date_to_date_obj,
    normalize_emp_id,
    merge_scan_times,
)


def get_settings_file_path():
    """ดึง Path ของไฟล์ settings.json วางข้าง .exe หรือสคริปต์หลัก"""
    if hasattr(sys, '_MEIPASS'):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_dir, "settings.json")


def load_app_settings():
    """โหลดการตั้งค่าที่บันทึกไว้ล่าสุด"""
    try:
        p = get_settings_file_path()
        if os.path.exists(p):
            with open(p, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return {}


def save_app_settings(data):
    """บันทึกการตั้งค่าลง settings.json"""
    try:
        p = get_settings_file_path()
        with open(p, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def set_cell_time(cell, target_time):
    """
    เขียนค่าเวลาลงเซลล์ให้เป็น datetime.time พร้อมฟอร์แมต 'h:mm'
    เพื่อให้ Excel แสดงผลเป็น 7:30, 16:30, 18:30 ตรงตามต้นฉบับทุกจุด
    """
    cell.value = target_time
    cell.number_format = 'h:mm'


def read_excel_safely(filepath):
    """
    อ่านไฟล์ Excel อย่างปลอดภัย โดยซ่อมแซมแท็ก <fill/> ที่ผิดรูปแบบของระบบภายนอก
    ในหน่วยความจำก่อนโหลด แก้ปัญหา expected <class 'openpyxl.styles.fills.Fill'>
    และรองรับไฟล์ .xls ผ่าน xlrd และ HTML fallback
    """
    ext = os.path.splitext(filepath)[1].lower() if filepath else ""
    if ext == '.xls':
        try:
            return pd.read_excel(filepath, header=None, engine='xlrd')
        except Exception:
            try:
                dfs = pd.read_html(filepath)
                if dfs:
                    return dfs[0]
            except Exception:
                pass
            try:
                return pd.read_excel(filepath, header=None)
            except Exception:
                pass

    try:
        with open(filepath, "rb") as f:
            raw_bytes = f.read()

        if raw_bytes[:4] == b"PK\x03\x04":
            zin = zipfile.ZipFile(io.BytesIO(raw_bytes), "r")
            zout_buf = io.BytesIO()
            with zipfile.ZipFile(zout_buf, "w") as zout:
                for item in zin.infolist():
                    buf = zin.read(item.filename)
                    if item.filename == "xl/styles.xml":
                        content = buf.decode("utf-8", errors="ignore")
                        content = content.replace("<fill/>", '<fill><patternFill patternType="gray125"/></fill>')
                        buf = content.encode("utf-8")
                    zout.writestr(item, buf)
            zin.close()
            zout_buf.seek(0)
            return pd.read_excel(zout_buf, header=None)
        else:
            try:
                return pd.read_excel(filepath, header=None, engine='xlrd')
            except Exception:
                return pd.read_excel(filepath, header=None)
    except Exception:
        try:
            return pd.read_excel(filepath, header=None, engine='xlrd')
        except Exception:
            return pd.read_excel(filepath, header=None)


def detect_daily_sheet_columns(ws, default_cfg=None):
    """
    ตรวจจับตำแหน่งคอลัมน์จากหัวตารางในชีทรายวันโดยอัตโนมัติ
    รองรับทั้งโครงสร้างฟอร์มเดิม (A, B, E, G, J, K, L, M, Q)
    และโครงสร้างฟอร์มใหม่ (A, B, E, F, I, J, K, L, P) รวมถึงฟอร์มอื่น ๆ ในอนาคต
    """
    cfg = dict(default_cfg or get_default_column_config())
    if ws is None:
        return cfg

    detected = {}
    left_col_idx = None

    header_row = 1
    r1_str = " ".join([str(ws.cell(1, c).value or '') for c in range(1, 10)]).lower()
    if 'ac-no' not in r1_str and 'รหัส' not in r1_str and 'name' not in r1_str:
        r2_str = " ".join([str(ws.cell(2, c).value or '') for c in range(1, 10)]).lower()
        if 'ac-no' in r2_str or 'รหัส' in r2_str or 'name' in r2_str:
            header_row = 2
            cfg['start_row'] = 3

    for c in range(1, min(ws.max_column + 1, 35)):
        val = str(ws.cell(header_row, c).value or '').strip()
        if not val or val.lower() == 'none':
            continue
        v_lower = val.lower()
        col_letter = openpyxl.utils.get_column_letter(c)

        if v_lower in ['ac-no', 'ac_no', 'ac no', 'รหัส', 'รหัสพนักงาน', 'no', 'id']:
            detected['emp_id_col'] = col_letter
        elif v_lower in ['name', 'ชื่อ', 'ชื่อ-สกุล', 'ชื่อ-นามสกุล', 'ชื่อพนักงาน']:
            detected['emp_name_col'] = col_letter
        elif v_lower in ['time', 'scan', 'เวลาสแกน'] and 'time-in' not in v_lower and 'time-out' not in v_lower:
            detected['scan_col'] = col_letter
        elif v_lower in ['time-in', 'time in', 'เวลาเข้าจริง']:
            detected['time_in_col'] = col_letter
        elif v_lower in ['time-out', 'time out', 'เวลาออกจริง']:
            detected['time_out_col'] = col_letter
        elif v_lower in ['check-in', 'check in', 'เข้างาน', 'เวลาเข้า']:
            detected['checkin_col'] = col_letter
        elif v_lower in ['check-out', 'check out', 'ออกงาน', 'เวลาออก']:
            detected['checkout_col'] = col_letter
        elif v_lower in ['total', 'รวม', 'ชม.รวม', 'ชั่วโมงรวม', 'รหัสการลา', 'รหัสวันลา', 'รหัสลา', 'leave code', 'code', 'status', 'สถานะ']:
            detected['leave_code_col'] = col_letter
        elif v_lower in ['leave', 'การลา', 'ประเภทการลา', 'หมายเหตุการลา']:
            detected['leave_type_col'] = col_letter
        elif v_lower == 'left':
            left_col_idx = c

    # กรณีไม่มีคอลัมน์ชื่อ 'leave' ให้ใช้คอลัมน์ที่อยู่ติดด้านซ้ายของ 'Left' (ช่องวันลาตามฟอร์ม CNT)
    if 'leave_type_col' not in detected and left_col_idx is not None and left_col_idx > 1:
        detected['leave_type_col'] = openpyxl.utils.get_column_letter(left_col_idx - 1)

    cfg.update(detected)
    return cfg


def resolve_workbook_columns(wb_or_path, col_config=None):
    """
    ดึงคอนฟิกคอลัมน์ที่ตรงกับไฟล์จริง โดยค้นหาชีทรายวันแผ่นแรกแล้วอ่านหัวตาราง
    """
    cfg = dict(col_config or get_default_column_config())
    close_needed = False
    wb = None
    if isinstance(wb_or_path, str):
        if not wb_or_path or not os.path.exists(wb_or_path):
            return cfg
        try:
            wb = openpyxl.load_workbook(wb_or_path, read_only=True, data_only=True)
            close_needed = True
        except Exception:
            return cfg
    elif isinstance(wb_or_path, openpyxl.Workbook):
        wb = wb_or_path
    else:
        return cfg

    try:
        sheet_map = map_workbook_sheets(wb)
        if sheet_map:
            first_sname = next(iter(sheet_map.values()))
            if first_sname in wb.sheetnames:
                cfg = detect_daily_sheet_columns(wb[first_sname], default_cfg=cfg)
        else:
            ignored_keywords = ['ไม่มีแจ้งในระบบ', 'รายงาน', 'ชั่วโมง', 'summary', 'wk.', 'wk ', 'demo', 'hours']
            for sname in wb.sheetnames:
                clean = sname.strip().lower()
                if any(kw in clean for kw in ignored_keywords):
                    continue
                cfg = detect_daily_sheet_columns(wb[sname], default_cfg=cfg)
                break
    finally:
        if close_needed and wb is not None:
            wb.close()

    return cfg


def _find_existing_col_formula_pattern(ws, col_letter, start_row=2, max_rows=30):
    """ค้นหาสูตรจริงที่มีอยู่ในคอลัมน์เป้าหมาย เพื่อใช้คืนค่าสูตรอย่างปลอดภัย (คืนค่า None หากไม่มีสูตรในคอลัมน์นั้น)"""
    if ws is None or not col_letter:
        return None
    for r in range(start_row, min(ws.max_row + 1, start_row + max_rows)):
        val = str(ws[f"{col_letter}{r}"].value or '').strip()
        if val.startswith('='):
            return re.sub(rf'(?<=[A-Za-z$]){r}\b', '{row}', val)
    return None


def get_formula_pattern_for_col(ws, col_letter, start_row=2, max_rows=30):
    """
    ตรวจจับสูตรคำนวณมาตรฐานในคอลัมน์เป้าหมาย เพื่อใช้คืนค่าสูตรอย่างถูกต้อง (ไม่ทำให้เกิด Circular Reference)
    เช่น ฟอร์มเดิม =+P{row}-1 หรือ ฟอร์มใหม่ =IF(O{row}=0, 0, O{row}-1)
    """
    found = _find_existing_col_formula_pattern(ws, col_letter, start_row, max_rows)
    if found:
        return found
    if str(col_letter).upper() == 'P':
        return '=IF(O{row}=0, 0, O{row}-1)'
    return '=+P{row}-1'


def _is_cell_matching_time(cell_val, target_time_obj):
    """ตรวจว่าค่าในเซลล์ตรงกับเวลา datetime.time เป้าหมายพอดี (หลีกเลี่ยงการปนระหว่างเลข 0 กับ 00:00)"""
    if isinstance(cell_val, (time, datetime)):
        return cell_val.hour == target_time_obj.hour and cell_val.minute == target_time_obj.minute
    if isinstance(cell_val, str):
        m = re.match(r'^(\d{1,2}):(\d{2})(?::\d{2})?$', cell_val.strip())
        if m:
            return int(m.group(1)) == target_time_obj.hour and int(m.group(2)) == target_time_obj.minute
    return False


def _adapt_overnight_row_formulas(ws, row, checkin_col, checkout_col):
    """
    ปรับสูตรคำนวณชั่วโมงทำงานในแถวที่เลิกงานหลังเที่ยงคืน (Check-Out 00:00 - 04:00 น.)
    เพื่อป้องกันค่าเวลาติดลบ / #NUM! ใน Excel และหักพักเที่ยง 12:00-13:00 น. อย่างถูกต้อง:
    - ช่องผลต่างเวลา (checkout_col + 2): แปลง L2-K2 เป็น MOD(L2-K2,1)
    - ช่องชั่วโมงสุทธิ (checkout_col + 4): หากใช้ MIN(L2, TIME(13,0,0)) ให้แปลงเป็น MIN(L2+IF(L2<K2,1,0), TIME(13,0,0))
    """
    updates = {}
    if ws is None:
        return updates
    try:
        co_idx = openpyxl.utils.column_index_from_string(checkout_col)
    except Exception:
        return updates

    ci_ref = f"{checkin_col}{row}"
    co_ref = f"{checkout_col}{row}"

    diff_coord = f"{get_column_letter(co_idx + 2)}{row}"
    diff_val = str(ws[diff_coord].value or '').strip()
    if diff_val.startswith('=') and 'MOD(' not in diff_val.upper():
        pat_sub = re.compile(rf'(?<![A-Za-z0-9_]){re.escape(co_ref)}\s*-\s*{re.escape(ci_ref)}(?![A-Za-z0-9_])', re.IGNORECASE)
        if pat_sub.search(diff_val):
            new_diff = pat_sub.sub(f"MOD({co_ref}-{ci_ref},1)", diff_val)
            if new_diff != diff_val:
                updates[diff_coord] = new_diff

    tot_coord = f"{get_column_letter(co_idx + 4)}{row}"
    tot_val = str(ws[tot_coord].value or '').strip()
    if tot_val.startswith('=') and f'+IF({co_ref}<{ci_ref}' not in tot_val.upper().replace(' ', ''):
        pat_min = re.compile(rf'MIN\(\s*{re.escape(co_ref)}\s*,', re.IGNORECASE)
        if pat_min.search(tot_val):
            new_tot = pat_min.sub(f"MIN({co_ref}+IF({co_ref}<{ci_ref},1,0),", tot_val)
            if new_tot != tot_val:
                updates[tot_coord] = new_tot

    return updates


def build_lunch_aware_total_formula(row, checkin_col, checkout_col, hours_col):
    """
    สร้างสูตรช่อง Total รุ่นใหม่ที่หักเวลาพักเที่ยงตามช่วงเวลาทับซ้อนจริง 12:00 - 13:00 น.
    รองรับทั้งการทำงานครึ่งวัน (เช่น 08:00-12:00 = 4.00 ชม., 13:00-16:30 = 3.50 ชม.)
    และการเลิกงานหลังเที่ยงคืนถึง 04:00 น. (เช่น 07:30-01:00 = 16.50 ชม.)
    """
    ci = f"{checkin_col}{row}"
    co = f"{checkout_col}{row}"
    hr = f"{hours_col}{row}"
    return (
        f'=IF(OR({ci}="ไม่ได้แสกน", {co}="ไม่ได้แสกน", {hr}=0), 0, '
        f'IFERROR({hr} - MAX(0, (MIN({co}+IF({co}<{ci},1,0), TIME(13,0,0)) - MAX({ci}, TIME(12,0,0)))*24), 0))'
    )


def is_legacy_flat_lunch_formula(formula_val, hours_col, row):
    """
    ตรวจจับสูตรช่อง Total รุ่นเก่าที่หักพักเที่ยงแบบลบ 1 ชั่วโมงคงที่ทุกแถว
    เช่น '=IF(O2=0, 0, O2-1)', '=+P2-1', '=O2-1', '=IFERROR(O2-1, 0)'
    (จะคืนค่า False สำหรับรหัสวันลา พ/ป/อ/น, ตัวเลขคีย์มือ, หรือสูตรรุ่นใหม่ที่เช็ก TIME(13,0,0) แล้ว)
    """
    if not isinstance(formula_val, str):
        return False
    s = formula_val.strip()
    if not s.startswith('='):
        return False
    up = re.sub(r'\s+', '', s).upper()
    if 'TIME(13,0,0)' in up or 'MAX(0,' in up:
        return False
    hr = f"{str(hours_col).upper()}{row}"
    hr_re = re.escape(hr)
    patterns = [
        rf'^=\+?{hr_re}-1(?:\.0+)?$',
        rf'^=IF\({hr_re}=0,0,\+?{hr_re}-1(?:\.0+)?\)$',
        rf'^=IF\({hr_re}<=0,0,\+?{hr_re}-1(?:\.0+)?\)$',
        rf'^=IF\({hr_re}>0,\+?{hr_re}-1(?:\.0+)?,0\)$',
        rf'^=IFERROR\(\+?{hr_re}-1(?:\.0+)?,0\)$',
        rf'^=IFERROR\(IF\({hr_re}=0,0,\+?{hr_re}-1(?:\.0+)?\),0\)$',
    ]
    return any(re.match(p, up) for p in patterns)


def upgrade_legacy_total_formulas_in_workbook(wb, sheet_date_map=None, col_config=None):
    """
    อัปเกรดสูตรช่อง Total รุ่นเก่า (ลบ 1 ชม. คงที่ เช่น =IF(O2=0, 0, O2-1) หรือ =+P2-1)
    ให้เป็นสูตรหักพักเที่ยงตามช่วงเวลาจริง 12:00 - 13:00 น. ทั้งในชีตรายวันทั้งหมดและชีต DEMO
    โดยไม่แตะต้องเซลล์รหัสวันลา (พ/ป/อ/น), ตัวเลขที่คีย์มือ, หรือสูตรที่อัปเกรดแล้ว
    คืนค่า dict {'daily_upgraded', 'demo_upgraded', 'total_upgraded', 'sheets_upgraded'}
    """
    res = {
        'daily_upgraded': 0,
        'demo_upgraded': 0,
        'total_upgraded': 0,
        'sheets_upgraded': [],
    }
    if wb is None:
        return res

    base_cfg = resolve_workbook_columns(wb, col_config)
    s_map = sheet_date_map if sheet_date_map is not None else map_workbook_sheets(wb)
    target_sheets = []
    seen_s = set()

    for sname in s_map.values():
        if sname in wb.sheetnames and sname not in seen_s:
            target_sheets.append((sname, False))
            seen_s.add(sname)

    for sname in wb.sheetnames:
        if sname.strip().upper() == "DEMO" and sname not in seen_s:
            target_sheets.append((sname, True))
            seen_s.add(sname)

    for sname, is_demo in target_sheets:
        ws = wb[sname]
        scfg = detect_daily_sheet_columns(ws, default_cfg=base_cfg)
        checkin_col = scfg.get('checkin_col', 'L').upper().strip() or 'L'
        checkout_col = scfg.get('checkout_col', 'M').upper().strip() or 'M'
        total_col = scfg.get('leave_code_col', 'Q').upper().strip() or 'Q'
        try:
            start_row = int(scfg.get('start_row', 2))
        except Exception:
            start_row = 2
        try:
            co_idx = openpyxl.utils.column_index_from_string(checkout_col)
            hours_col = get_column_letter(co_idx + 3)
        except Exception:
            continue

        upgraded_in_sheet = 0
        for row in range(start_row, ws.max_row + 1):
            cell = ws[f"{total_col}{row}"]
            if is_legacy_flat_lunch_formula(cell.value, hours_col, row):
                cell.value = build_lunch_aware_total_formula(row, checkin_col, checkout_col, hours_col)
                upgraded_in_sheet += 1

        if upgraded_in_sheet > 0:
            res['sheets_upgraded'].append(sname)
            if is_demo:
                res['demo_upgraded'] += upgraded_in_sheet
            else:
                res['daily_upgraded'] += upgraded_in_sheet
            res['total_upgraded'] += upgraded_in_sheet

    return res


def map_workbook_sheets(wb):
    """
    สแกนหาชีทรายวันทั้งหมดในไฟล์ STAFF TIME แล้วจับคู่กับ datetime.date
    รองรับทั้งปี ค.ศ. (เช่น 26, 2026) และปี พ.ศ. (เช่น 69, 2569)
    และคัดกรองข้ามชีทที่ไม่ใช่ชีทบันทึกเวลารายวัน (เช่น 'ไม่มีแจ้งในระบบ', 'ชั่วโมง', 'WK.', 'DEMO')
    """
    sheet_date_map = {}
    ignored_keywords = [
        'ไม่มีแจ้งในระบบ', 'รายงาน', 'ชั่วโมง', 'summary', 'wk.', 'wk ', 'demo', 'setting', 'config', 'hours'
    ]

    for name in wb.sheetnames:
        clean = name.strip()
        lower_name = clean.lower()
        if any(kw in lower_name for kw in ignored_keywords):
            continue

        # 1. รูปแบบ DD.MM.YY หรือ DD.MM.YYYY
        m = re.match(r"^(\d{1,2})\.(\d{1,2})\.(\d{2,4})$", clean)
        if m:
            d = int(m.group(1)); mo = int(m.group(2)); y_raw = int(m.group(3))
            y = convert_year_to_ce(y_raw)
            try:
                sheet_date_map[date(y, mo, d)] = name
                continue
            except ValueError:
                pass

        # 2. รูปแบบ DD-MM-YY หรือ DD/MM/YY
        m2 = re.match(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})$", clean)
        if m2:
            d = int(m2.group(1)); mo = int(m2.group(2)); y_raw = int(m2.group(3))
            y = convert_year_to_ce(y_raw)
            try:
                sheet_date_map[date(y, mo, d)] = name
                continue
            except ValueError:
                pass

        # 3. ตรวจสอบเนื้อหาในเซลล์หัวตารางเฉพาะชีทที่มีฟอร์มพนักงาน
        ws = wb[name]
        r1_text = " ".join([str(ws.cell(1, c).value or '') for c in range(1, 10)])
        if not any(k in r1_text.lower() for k in ['ac-no', 'name', 'check-in', 'time']):
            continue

        found_cell_date = None
        for cell_coord in ["D2", "D3", "E2", "C2", "B2"]:
            cval = ws[cell_coord].value
            if cval is None:
                continue
            if isinstance(cval, datetime):
                found_cell_date = cval.date()
                break
            elif isinstance(cval, date):
                found_cell_date = cval
                break
            else:
                m_str = re.search(r"(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})", str(cval))
                if m_str:
                    cd = int(m_str.group(1)); cmo = int(m_str.group(2)); cy = convert_year_to_ce(int(m_str.group(3)))
                    try:
                        found_cell_date = date(cy, cmo, cd)
                        break
                    except ValueError:
                        pass
        if found_cell_date:
            sheet_date_map[found_cell_date] = name

    return sheet_date_map


def _build_workbook_day_scan_index(wb, sheet_date_map, col_config=None, detect_per_sheet=False):
    """สร้างดัชนีแถวและเวลาสแกนรายวันจากทุกชีทในสมุดงานสำหรับจับคู่ข้ามวัน (D <-> D+1)"""
    base_cfg = dict(col_config or get_default_column_config())
    sheets_rows = {}
    for dt, sheet_name in sorted(sheet_date_map.items()):
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        s_cfg = detect_daily_sheet_columns(ws, default_cfg=base_cfg) if detect_per_sheet else base_cfg
        emp_id_col = s_cfg.get('emp_id_col', 'A').upper().strip() or 'A'
        emp_name_col = s_cfg.get('emp_name_col', 'B').upper().strip() or 'B'
        scan_col = s_cfg.get('scan_col', 'E').upper().strip() or 'E'
        checkin_col = s_cfg.get('checkin_col', 'L').upper().strip() or 'L'
        try:
            start_row = int(s_cfg.get('start_row', 2))
        except Exception:
            start_row = 2

        entries = []
        by_eid = {}
        by_name = {}
        for row in range(start_row, ws.max_row + 1):
            val_id = ws[f"{emp_id_col}{row}"].value
            val_name = ws[f"{emp_name_col}{row}"].value
            eid = extract_emp_id(val_id) if val_id is not None else ""
            eid_norm = normalize_emp_id(val_id).lstrip('0') if val_id is not None else ""
            raw_name = str(val_name).strip() if val_name is not None and str(val_name) != 'nan' else ""
            name_clean = clean_thai_name(raw_name)
            if not eid and not eid_norm and not name_clean:
                continue
            tokens = _extract_scan_tokens(ws[f"{scan_col}{row}"].value)
            entry = {
                'sheet': sheet_name,
                'date': dt,
                'row': row,
                'eid': eid,
                'eid_norm': eid_norm,
                'raw_name': raw_name,
                'name_clean': name_clean,
                'tokens': tokens,
                'has_checkin': is_valid_time(ws[f"{checkin_col}{row}"].value),
            }
            entries.append(entry)
            if eid and eid not in by_eid:
                by_eid[eid] = entry
            if eid_norm and eid_norm not in by_eid:
                by_eid[eid_norm] = entry
            if name_clean and name_clean not in by_name:
                by_name[name_clean] = entry

        sheets_rows[dt] = {
            'sheet': sheet_name,
            'entries': entries,
            'by_eid': by_eid,
            'by_name': by_name,
        }
    return sheets_rows


def _collect_cross_day_overnight_transfers(wb, sheet_date_map, col_config=None):
    """
    ตรวจจับเวลาสแกนช่วง 00:00 - 04:00 น. ที่ถูกบันทึกอยู่ต้นแถวของวันถัดไป (D+1)
    แล้วจำลองการย้ายกลับไปต่อท้ายเวลาของวันก่อนหน้า (D = D+1 - 1 วัน) หากวัน D มีเวลาเข้า/สแกนภาคกลางวันอยู่
    """
    cfg = col_config if col_config is not None else resolve_workbook_columns(wb)
    sheets_rows = _build_workbook_day_scan_index(wb, sheet_date_map, cfg, detect_per_sheet=False)

    cur_tokens = {}
    for dt, info in sheets_rows.items():
        s_name = info['sheet']
        for ent in info['entries']:
            cur_tokens[(s_name, ent['row'])] = list(ent['tokens'])

    effective_scans = {}
    moved_in_info = {}
    moved_out_info = {}

    for next_dt in sorted(sheets_rows.keys()):
        prev_dt = next_dt - timedelta(days=1)
        prev_info = sheets_rows.get(prev_dt)
        next_info = sheets_rows.get(next_dt)
        if not prev_info or not next_info:
            continue

        prev_sheet = prev_info['sheet']
        next_sheet = next_info['sheet']
        for ent in next_info['entries']:
            next_key = (next_sheet, ent['row'])
            next_cur_str = " ".join(cur_tokens.get(next_key, []))
            leading_night, remaining = split_leading_after_midnight_scans(next_cur_str)
            if not leading_night:
                continue

            prev_ent = None
            if ent['eid']:
                prev_ent = prev_info['by_eid'].get(ent['eid'])
            if not prev_ent and ent['eid_norm']:
                prev_ent = prev_info['by_eid'].get(ent['eid_norm'])
            if not prev_ent and ent['name_clean']:
                prev_ent = prev_info['by_name'].get(ent['name_clean'])
            if not prev_ent:
                continue

            prev_key = (prev_sheet, prev_ent['row'])
            prev_toks = cur_tokens.get(prev_key, [])
            prev_has_entry = _has_daytime_scan_token(prev_toks) or prev_ent['has_checkin']
            prev_already_overnight = _has_after_midnight_scan_token(prev_toks)
            if not prev_has_entry or prev_already_overnight:
                continue

            merged_prev_str = merge_scan_times(" ".join(prev_toks), " ".join(leading_night))
            cur_tokens[prev_key] = _extract_scan_tokens(merged_prev_str)
            cur_tokens[next_key] = list(remaining)

            in_rec = moved_in_info.setdefault(prev_key, {
                'moved_tokens': [],
                'from_sheet': next_sheet,
                'from_date': next_dt,
            })
            for tok in leading_night:
                if tok not in in_rec['moved_tokens']:
                    in_rec['moved_tokens'].append(tok)

            moved_out_info[next_key] = {
                'moved_tokens': list(leading_night),
                'to_sheet': prev_sheet,
                'to_date': prev_dt,
            }

    for key in set(moved_in_info.keys()) | set(moved_out_info.keys()):
        val_str = " ".join(cur_tokens.get(key, [])) or None
        effective_scans[key] = val_str
        if key in moved_in_info:
            moved_in_info[key]['new_scan'] = val_str
        if key in moved_out_info:
            moved_out_info[key]['new_scan'] = val_str

    return {
        'effective_scans': effective_scans,
        'moved_in_info': moved_in_info,
        'moved_out_info': moved_out_info,
    }


def _carry_after_midnight_import_records(wb, sheet_date_map, scan_records, col_config=None):
    """
    ย้ายเวลาสแกนช่วงหลังเที่ยงคืนถึง 04:00 น. (ที่นำเข้าในวันที่ D+1) กลับไปต่อท้ายในวันที่ D
    หากพนักงานมีเวลาเข้างานภาคกลางวันในวันที่ D (จากไฟล์ที่นำเข้าหรือในสมุดงานเดิม)
    คืนค่า (adjusted_records, carried_count)
    """
    cfg = dict(col_config or get_default_column_config())
    wb_index = _build_workbook_day_scan_index(wb, sheet_date_map, cfg, detect_per_sheet=True)

    grouped = {}
    passthrough = []
    for rec in scan_records:
        d = rec.get('date')
        if not d:
            passthrough.append(dict(rec))
            continue
        id_raw = normalize_emp_id(rec.get('ac_no'))
        id_key = id_raw.lstrip('0') or id_raw
        name_clean = clean_thai_name(rec.get('name', ''))
        if not id_key and not name_clean:
            passthrough.append(dict(rec))
            continue
        pkey = ('id', id_key) if id_key else ('name', name_clean)
        d_map = grouped.setdefault(d, {})
        if pkey not in d_map:
            d_map[pkey] = {
                'ac_no': id_raw,
                'name': (rec.get('name') or '').strip(),
                'dept': (rec.get('dept') or '').strip(),
                'date': d,
                'raw_items': [],
                'tokens': [],
                'modified': False,
            }
        else:
            if id_raw and not d_map[pkey]['ac_no']:
                d_map[pkey]['ac_no'] = id_raw
            if rec.get('name') and not d_map[pkey]['name']:
                d_map[pkey]['name'] = rec['name'].strip()
            if rec.get('dept') and not d_map[pkey]['dept']:
                d_map[pkey]['dept'] = rec['dept'].strip()
        d_map[pkey]['raw_items'].append(rec)

    for d, d_map in grouped.items():
        for pkey, g in d_map.items():
            # เรียงตามเวลาจริงในวันปฏิทินก่อน (ไม่เลื่อน +24) เพื่อให้ 01:25 ของ D+1 อยู่หน้า 07:30 ของ D+1 เสมอ
            def _earliest_raw_dec(item):
                toks = _extract_scan_tokens(item.get('time'))
                if not toks:
                    return 99.0
                vals = [to_decimal_hours(t) for t in toks if to_decimal_hours(t) is not None]
                return min(vals) if vals else 99.0

            sorted_items = sorted(g['raw_items'], key=_earliest_raw_dec)
            all_toks = []
            for item in sorted_items:
                all_toks.extend(_extract_scan_tokens(item.get('time')))
            g['tokens'] = all_toks

    carried_count = 0
    for next_dt in sorted(grouped.keys()):
        prev_dt = next_dt - timedelta(days=1)
        if prev_dt not in sheet_date_map:
            continue
        prev_wb = wb_index.get(prev_dt)
        prev_import = grouped.get(prev_dt, {})

        for pkey, g in list(grouped[next_dt].items()):
            leading_night, remaining = split_leading_after_midnight_scans(" ".join(g['tokens']))
            if not leading_night:
                continue

            # ตรวจสอบข้อมูลวัน D ทั้งจากไฟล์ที่นำเข้าชุดนี้และจากสมุดงานที่มีอยู่เดิม
            prev_g = prev_import.get(pkey)
            prev_wb_ent = None
            if prev_wb:
                id_k = (g['ac_no'] or '').lstrip('0') or g['ac_no']
                name_k = clean_thai_name(g['name'])
                if id_k:
                    prev_wb_ent = prev_wb['by_eid'].get(id_k) or prev_wb['by_eid'].get(extract_emp_id(id_k))
                if not prev_wb_ent and name_k:
                    prev_wb_ent = prev_wb['by_name'].get(name_k)

            prev_toks = list(prev_g['tokens']) if prev_g else (list(prev_wb_ent['tokens']) if prev_wb_ent else [])
            prev_has_entry = _has_daytime_scan_token(prev_toks) or bool(prev_wb_ent and prev_wb_ent['has_checkin'])
            prev_already_overnight = _has_after_midnight_scan_token(prev_toks)
            if not prev_has_entry or prev_already_overnight:
                continue

            g['tokens'] = list(remaining)
            g['modified'] = True
            if prev_g is not None:
                for tok in leading_night:
                    if tok not in prev_g['tokens']:
                        prev_g['tokens'].append(tok)
                prev_g['modified'] = True
            else:
                grouped.setdefault(prev_dt, {})[pkey] = {
                    'ac_no': g['ac_no'],
                    'name': g['name'],
                    'dept': g['dept'],
                    'date': prev_dt,
                    'raw_items': [],
                    'tokens': list(leading_night),
                    'modified': True,
                }
            carried_count += 1

    adjusted = list(passthrough)
    for d in sorted(grouped.keys()):
        for g in grouped[d].values():
            if not g['modified']:
                adjusted.extend(dict(item) for item in g['raw_items'])
            else:
                adjusted.append({
                    'ac_no': g['ac_no'],
                    'name': g['name'],
                    'dept': g['dept'],
                    'date': g['date'],
                    'time': " ".join(g['tokens']),
                })
    return adjusted, carried_count


def create_audit_report(filepath, audit_rows):
    """
    สร้างไฟล์รายงานผลการตรวจสอบ (Audit & Discrepancy Report) ในรูปแบบ Excel (.xlsx)
    สรุปรายการทั้งหมดที่อัปเดต, ข้ามเพราะสแกนครบ, ไม่พบพนักงาน, หรือข้อมูลขัดแย้ง
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Audit Report"
    
    headers = [
        "ลำดับ", "ชีทวันที่", "รหัสพนักงาน", "ชื่อในไฟล์นำเข้า", 
        "ชื่อในชีท STAFF TIME", "ประเภทข้อมูล", "สถานะผลลัพธ์", "เวลาสแกนจริงในชีท", "รายละเอียดการทำงาน"
    ]
    ws.append(headers)
    
    header_fill = PatternFill(start_color="1A73E8", end_color="1A73E8", fill_type="solid")
    header_font = Font(name="Tahoma", size=11, bold=True, color="FFFFFF")
    thin_border = Border(
        left=Side(style='thin', color='CBD5E1'),
        right=Side(style='thin', color='CBD5E1'),
        top=Side(style='thin', color='CBD5E1'),
        bottom=Side(style='thin', color='CBD5E1')
    )
    
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(1, col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28
    
    row_font = Font(name="Tahoma", size=10)
    
    for idx, item in enumerate(audit_rows, 1):
        r_vals = [
            idx,
            item.get("sheet", ""),
            item.get("emp_id", ""),
            item.get("input_name", ""),
            item.get("sheet_name", ""),
            item.get("type", ""),
            item.get("status", ""),
            item.get("scans", ""),
            item.get("detail", "")
        ]
        ws.append(r_vals)
        cur_row = ws.max_row
        ws.row_dimensions[cur_row].height = 22
        
        status_val = item.get("status", "")
        status_fill = None
        if "ข้าม" in status_val or "ไม่พบ" in status_val:
            status_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
        elif "ขัดแย้ง" in status_val or "ไม่ตรง" in status_val:
            status_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
        elif "สำเร็จ" in status_val:
            status_fill = PatternFill(start_color="F0FDF4", end_color="F0FDF4", fill_type="solid")
            
        for c_idx in range(1, len(headers) + 1):
            c = ws.cell(cur_row, c_idx)
            c.font = row_font
            c.border = thin_border
            if status_fill and c_idx == 7:
                c.fill = status_fill
            if c_idx in [1, 2, 3, 6, 7, 8]:
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")

    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = max(len(str(cell.value or '')) for cell in col)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)
        
    ws.auto_filter.ref = ws.dimensions
    wb.save(filepath)
    wb.close()


def read_fingerprint_file(filepath):
    """
    อ่านไฟล์สแกนนิ้ว (.csv, .txt, .xlsx, .xls)
    คืนค่า list of dict: [{'ac_no': '...', 'name': '...', 'dept': '...', 'date': date_obj, 'time': '...', 'source_file': '...'}]
    """
    if not os.path.exists(filepath):
        return []

    ext = os.path.splitext(filepath)[1].lower()
    records = []
    fname = os.path.basename(filepath)

    if ext in ('.xlsx', '.xls'):
        try:
            df = read_excel_safely(filepath)
            # Find header row
            header_row_idx = None
            cols_lower = {}
            for r_idx in range(min(5, len(df))):
                row_vals = [str(x).strip().lower() for x in df.iloc[r_idx]]
                if any(k in v for v in row_vals for k in ['ac-no', 'ac_no', 'ac no', 'รหัส', 'name', 'ชื่อ', 'date', 'วันที่']):
                    header_row_idx = r_idx
                    df.columns = df.iloc[r_idx]
                    df = df.iloc[r_idx + 1:].reset_index(drop=True)
                    cols_lower = {str(c).strip().lower(): c for c in df.columns}
                    break

            if not cols_lower:
                cols_lower = {str(c).strip().lower(): c for c in df.columns}

            ac_key = next((cols_lower[c] for c in cols_lower if any(k in c for k in ['ac-no', 'ac_no', 'ac no', 'รหัส', 'id', 'no'])), None)
            name_key = next((cols_lower[c] for c in cols_lower if any(k in c for k in ['name', 'ชื่อ'])), None)
            dept_key = next((cols_lower[c] for c in cols_lower if any(k in c for k in ['dept', 'department', 'แผนก'])), None)
            date_key = next((cols_lower[c] for c in cols_lower if any(k in c for k in ['date', 'วันที่'])), None)
            time_key = next((cols_lower[c] for c in cols_lower if any(k in c for k in ['time', 'scan', 'เวลา'])), None)

            for _, row in df.iterrows():
                ac_val = normalize_emp_id(row[ac_key]) if ac_key else ""
                name_val = str(row[name_key]).strip() if name_key and pd.notna(row[name_key]) else ""
                dept_val = str(row[dept_key]).strip() if dept_key and pd.notna(row[dept_key]) else ""
                d_obj = parse_date_to_date_obj(row[date_key]) if date_key else None
                time_val = str(row[time_key]).strip() if time_key and pd.notna(row[time_key]) else ""
                if time_val.lower() in ('nan', 'none', '-'):
                    time_val = ""

                if ac_val or name_val:
                    records.append({
                        'ac_no': ac_val,
                        'name': name_val,
                        'dept': dept_val,
                        'date': d_obj,
                        'time': time_val,
                        'source_file': fname
                    })
            return records
        except Exception:
            return []

    # CSV / TXT File Handling
    raw_bytes = None
    try:
        with open(filepath, 'rb') as f:
            raw_bytes = f.read()
    except Exception:
        return []

    text = None
    for enc in ['utf-8-sig', 'utf-8', 'cp874', 'tis-620', 'latin1']:
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue

    if not text:
        return []

    lines = [ln for ln in text.splitlines() if ln.strip()]
    if not lines:
        return []

    delim = ','
    if '\t' in lines[0]:
        delim = '\t'
    elif ';' in lines[0]:
        delim = ';'

    reader = csv.reader(io.StringIO(text), delimiter=delim)
    header_indices = {}
    header_found = False

    for row in reader:
        if not row or not any(row):
            continue
        row_cleaned = [str(c).strip() for c in row]
        row_lower = [c.lower() for c in row_cleaned]

        if not header_found:
            has_ac = any(k in c for c in row_lower for k in ['ac-no', 'ac_no', 'ac no', 'รหัส', 'id', 'no'])
            has_name = any(k in c for c in row_lower for k in ['name', 'ชื่อ'])
            has_date = any(k in c for c in row_lower for k in ['date', 'วันที่'])
            has_time = any(k in c for c in row_lower for k in ['time', 'scan', 'เวลา'])

            if (has_ac or has_name) and (has_date or has_time):
                for idx, col_name in enumerate(row_lower):
                    if any(k in col_name for k in ['ac-no', 'ac_no', 'ac no', 'รหัส', 'id', 'no']) and 'ac' not in header_indices:
                        header_indices['ac'] = idx
                    elif any(k in col_name for k in ['name', 'ชื่อ']) and 'name' not in header_indices:
                        header_indices['name'] = idx
                    elif any(k in col_name for k in ['dept', 'department', 'แผนก']) and 'dept' not in header_indices:
                        header_indices['dept'] = idx
                    elif any(k in col_name for k in ['date', 'วันที่']) and 'date' not in header_indices:
                        header_indices['date'] = idx
                    elif any(k in col_name for k in ['time', 'scan', 'เวลา']) and 'time' not in header_indices:
                        header_indices['time'] = idx
                header_found = True
                continue

        if header_found:
            ac_idx = header_indices.get('ac')
            name_idx = header_indices.get('name')
            dept_idx = header_indices.get('dept')
            date_idx = header_indices.get('date')
            time_idx = header_indices.get('time')

            ac_val = normalize_emp_id(row_cleaned[ac_idx]) if ac_idx is not None and ac_idx < len(row_cleaned) else ""
            name_val = row_cleaned[name_idx] if name_idx is not None and name_idx < len(row_cleaned) else ""
            dept_val = row_cleaned[dept_idx] if dept_idx is not None and dept_idx < len(row_cleaned) else ""
            date_val = row_cleaned[date_idx] if date_idx is not None and date_idx < len(row_cleaned) else ""
            time_val = row_cleaned[time_idx] if time_idx is not None and time_idx < len(row_cleaned) else ""
            if time_val.lower() in ('nan', 'none', '-'):
                time_val = ""

            d_obj = parse_date_to_date_obj(date_val)
            if ac_val or name_val:
                records.append({
                    'ac_no': ac_val,
                    'name': name_val,
                    'dept': dept_val,
                    'date': d_obj,
                    'time': time_val,
                    'source_file': fname
                })

    return records


def parse_multiple_fingerprint_files(file_list):
    """
    อ่านและรวมข้อมูลจากไฟล์สแกนนิ้วหลาย ๆ ไฟล์พร้อมกัน
    Returns: (all_records, files_summary, dates_summary)
    """
    all_records = []
    files_summary = []
    dates_dict = {}

    for fp in file_list:
        if not fp or not os.path.exists(fp):
            continue
        recs = read_fingerprint_file(fp)
        dates_in_file = set(r['date'] for r in recs if r.get('date'))
        files_summary.append({
            'path': fp,
            'filename': os.path.basename(fp),
            'records_count': len(recs),
            'dates': sorted(list(dates_in_file)),
            'size': os.path.getsize(fp)
        })
        all_records.extend(recs)
        for r in recs:
            d = r.get('date')
            if d:
                dates_dict.setdefault(d, []).append(r)

    return all_records, files_summary, dates_dict


def _copy_fingerprint_formula_row(ws, src_row=2, dst_row=3):
    """คัดลอกสูตรคำนวณเวลา (คอลัมน์ G ถึง P) ไปยังแถวใหม่ พร้อมปรับหมายเลขแถวในสูตรอัตโนมัติ"""
    for col_idx in range(7, 17):
        src_cell = ws.cell(src_row, col_idx)
        if src_cell.value and str(src_cell.value).startswith('='):
            formula_str = str(src_cell.value)
            new_formula = re.sub(rf'([A-Z]+){src_row}\b', rf'\g<1>{dst_row}', formula_str)
            dst_cell = ws.cell(dst_row, col_idx)
            dst_cell.value = new_formula


_XML_ILLEGAL_CHARS_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]')


def _sanitize_excel_text(val):
    """ล้างอักขระควบคุมต้องห้ามใน XML 1.0 (เช่น NUL/BEL/VT) เพื่อป้องกันไฟล์ Excel เสียเมื่อเปิดใช้งาน"""
    if val is None:
        return ""
    return _XML_ILLEGAL_CHARS_RE.sub('', str(val))


def _normalize_ooxml_target(base_dir, target):
    """แปลงพาธ Target ในไฟล์ .rels (ทั้ง '../drawings/drawing1.xml' และ '/xl/drawings/drawing1.xml') ให้เป็นรูปแบบมาตรฐานเดียวกัน"""
    t = str(target or '').strip()
    if not t:
        return ''
    if re.match(r'^[a-z]+://', t, re.I):
        return t
    if t.startswith('/'):
        return t.lstrip('/')
    parts = (base_dir.strip('/') + '/' + t).split('/')
    resolved = []
    for p in parts:
        if not p or p == '.':
            continue
        if p == '..':
            if resolved:
                resolved.pop()
        else:
            resolved.append(p)
    return '/'.join(resolved)


def create_timestamped_backup(filepath, backup_folder_name="Backup_STAFF_TIME"):
    """
    สร้างไฟล์สำรองแบบมีวัน-เวลา (ไม่เขียนทับไฟล์สำรองเดิม) ในโฟลเดอร์ Backup_STAFF_TIME ข้างไฟล์หลัก
    คืนค่า path ของไฟล์สำรอง หรือ '' หากไม่สามารถสร้างได้
    """
    if not filepath or not os.path.exists(filepath):
        return ""
    try:
        src_dir = os.path.dirname(os.path.abspath(filepath))
        base = os.path.basename(filepath)
        stem, ext = os.path.splitext(base)
        backup_dir = os.path.join(src_dir, backup_folder_name)
        os.makedirs(backup_dir, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = os.path.join(backup_dir, f"{stem}_backup_{ts}{ext}")
        counter = 1
        while os.path.exists(backup_path):
            backup_path = os.path.join(backup_dir, f"{stem}_backup_{ts}_{counter}{ext}")
            counter += 1
        shutil.copy2(filepath, backup_path)
        return backup_path
    except Exception:
        return ""


def verify_excel_package_integrity(filepath):
    """
    ตรวจสอบความสมบูรณ์ของแพ็กเกจ OOXML (.xlsx/.xlsm) ก่อนนำไปแทนที่ไฟล์จริง:
    - ตรวจ CRC ของ ZIP ทั้งหมด (testzip)
    - ตรวจ XML syntax ของ [Content_Types].xml, workbook.xml, sheet*.xml, drawing*.xml และไฟล์ .rels ทั้งหมด
    - ตรวจความสอดคล้องของ r:id ระหว่าง sheet*.xml กับ sheet*.xml.rels และตรวจว่าไม่มี drawing target ซ้ำซ้อน
    คืนค่า (is_ok, message)
    """
    if not filepath or not os.path.exists(filepath):
        return False, "ไม่พบไฟล์สำหรับตรวจสอบ"
    import xml.etree.ElementTree as ET
    try:
        with zipfile.ZipFile(filepath, 'r') as zf:
            bad = zf.testzip()
            if bad:
                return False, f"ไฟล์ ZIP เสียหายที่ส่วน {bad}"
            names = set(zf.namelist())
            for req in ('[Content_Types].xml', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels'):
                if req not in names:
                    return False, f"โครงสร้างไฟล์ Excel ไม่ครบ (ขาด {req})"

            for n in names:
                nl = n.lower()
                if nl.endswith('.xml') or nl.endswith('.rels'):
                    try:
                        ET.fromstring(zf.read(n))
                    except Exception as xe:
                        return False, f"XML ไม่ถูกต้องใน {n}: {xe}"

            for n in names:
                if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
                    sxml = zf.read(n).decode('utf-8', 'ignore')
                    rids_in_sheet = set(re.findall(r'r:id="([^"]+)"', sxml))
                    rels_p = f"xl/worksheets/_rels/{os.path.basename(n)}.rels"
                    rids_in_rels = {}
                    seen_drw_targets = set()
                    if rels_p in names:
                        rroot = ET.fromstring(zf.read(rels_p))
                        for rel in rroot:
                            rid = rel.attrib.get('Id', '')
                            rtype = rel.attrib.get('Type', '')
                            tgt = rel.attrib.get('Target', '')
                            norm_t = _normalize_ooxml_target('xl/worksheets', tgt)
                            rids_in_rels[rid] = (rtype, norm_t)
                            if rtype.endswith('/drawing') or rtype.endswith('/vmlDrawing'):
                                if (rtype, norm_t) in seen_drw_targets:
                                    return False, f"พบความสัมพันธ์ drawing ซ้ำซ้อนใน {rels_p}: {norm_t}"
                                seen_drw_targets.add((rtype, norm_t))
                            if rel.attrib.get('TargetMode', '').lower() != 'external' and norm_t and not re.match(r'^[a-z]+://', norm_t, re.I):
                                if norm_t not in names:
                                    return False, f"ความสัมพันธ์ {rels_p} ({rid}) ชี้ไปไฟล์ที่ไม่มีอยู่จริง: {norm_t}"
                    missing_rids = rids_in_sheet - set(rids_in_rels.keys())
                    if missing_rids:
                        return False, f"{n} อ้างอิง r:id ที่ไม่มีใน {rels_p}: {sorted(missing_rids)}"
        return True, "OK"
    except Exception as e:
        return False, f"ตรวจสอบแพ็กเกจ Excel ไม่ผ่าน: {e}"


def extract_workbook_drawings(filepath):
    """ดึงข้อมูลไฟล์ภาพวาด (Drawings, VML, Shapes, Buttons, Media, Controls) และความสัมพันธ์ของแต่ละชีทจากไฟล์ต้นฉบับ"""
    drawings = {
        'files': {},
        'sheet_rels': {},
        'content_types': [],
    }
    if not filepath or not os.path.exists(filepath):
        return drawings
    try:
        import xml.etree.ElementTree as ET
        with zipfile.ZipFile(filepath, 'r') as z:
            for n in z.namelist():
                nl = n.lower()
                if (nl.startswith('xl/drawings/') or 'vml' in nl
                        or nl.startswith('xl/media/') or nl.startswith('xl/ctrlprops/')
                        or nl.startswith('xl/activex/')):
                    drawings['files'][n] = z.read(n)
                elif nl.startswith('xl/worksheets/_rels/') and nl.endswith('.rels'):
                    sheet_rels_bytes = z.read(n)
                    try:
                        root = ET.fromstring(sheet_rels_bytes)
                        rel_entries = []
                        seen = set()
                        for rel in root:
                            rtype = rel.attrib.get('Type', '')
                            target = rel.attrib.get('Target', '')
                            if rtype.endswith('/drawing') or rtype.endswith('/vmlDrawing') or rtype.endswith('/ctrlProp'):
                                norm_t = _normalize_ooxml_target('xl/worksheets', target)
                                if (rtype, norm_t) not in seen:
                                    seen.add((rtype, norm_t))
                                    rel_entries.append({'type': rtype, 'target': target, 'norm_target': norm_t})
                        if rel_entries:
                            drawings['sheet_rels'][n] = rel_entries
                    except Exception:
                        pass
            if '[Content_Types].xml' in z.namelist():
                ct_text = z.read('[Content_Types].xml').decode('utf-8', 'ignore')
                for tag in re.findall(r'<(?:Override|Default)\b[^>]+(?:drawing|vml|ctrlProp|activeX)[^>]*/>', ct_text, re.I):
                    drawings['content_types'].append(tag)
    except Exception:
        pass
    return drawings


def _insert_sheet_drawing_tag(sheet_xml, tag_name, rid):
    """แทรกหรือปรับ r:id ของแท็ก <drawing>/<legacyDrawing> พร้อม xmlns:r ในตำแหน่งที่ถูกต้องตามมาตรฐาน OOXML"""
    REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    pat = re.compile(rf'<{tag_name}\b[^>]*r:id="([^"]+)"[^>]*/?>')
    m = pat.search(sheet_xml)
    if m:
        old_tag = m.group(0)
        new_tag = re.sub(r'r:id="[^"]+"', f'r:id="{rid}"', old_tag, count=1)
        if 'xmlns:r=' not in new_tag and 'xmlns:r=' not in sheet_xml[:600]:
            new_tag = new_tag.replace(f'<{tag_name}', f'<{tag_name} xmlns:r="{REL_NS}"', 1)
        if new_tag != old_tag:
            return sheet_xml.replace(old_tag, new_tag, 1), True
        return sheet_xml, False

    ins_tag = f'<{tag_name} xmlns:r="{REL_NS}" r:id="{rid}"/>'
    anchors = ('<legacyDrawing', '<tableParts', '<extLst', '</worksheet>') if tag_name == 'drawing' else ('<tableParts', '<extLst', '</worksheet>')
    for anchor in anchors:
        idx = sheet_xml.find(anchor)
        if idx != -1:
            return sheet_xml[:idx] + ins_tag + sheet_xml[idx:], True
    return sheet_xml, False


def restore_workbook_drawings(filepath, drawings_dict):
    """
    คืนค่าไฟล์ภาพวาดและปุ่ม Macro (VBA Buttons) ทั้งหมดกลับเข้าไฟล์ zip หลัง openpyxl บันทึกเสร็จ
    โดย normalize พาธ target ('/xl/drawings/...' == '../drawings/...') และซิงค์ r:id ให้ตรงกัน 100%
    ไม่มีความสัมพันธ์ซ้ำซ้อนและมี xmlns:r ครบถ้วน
    """
    if not filepath or not os.path.exists(filepath) or not drawings_dict:
        return False
    files_map = drawings_dict.get('files', {}) if isinstance(drawings_dict, dict) and 'files' in drawings_dict else drawings_dict
    sheet_rels_map = drawings_dict.get('sheet_rels', {}) if isinstance(drawings_dict, dict) and 'files' in drawings_dict else {}
    ct_tags = drawings_dict.get('content_types', []) if isinstance(drawings_dict, dict) and 'files' in drawings_dict else []
    if not files_map and not sheet_rels_map:
        return False

    import xml.etree.ElementTree as ET
    RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

    temp_zip = f"{filepath}.drawings_tmp"
    try:
        with zipfile.ZipFile(filepath, 'r') as z_in:
            in_names = set(z_in.namelist())
            patched_entries = {}

            # ซิงค์ความสัมพันธ์ drawing / vmlDrawing ใน sheet*.xml.rels และแท็ก <drawing>/<legacyDrawing> ใน sheet*.xml
            for rels_path, orig_rels in sheet_rels_map.items():
                sheet_name = os.path.basename(rels_path)[:-5]  # ตัด '.rels' -> 'sheet1.xml'
                sheet_path = f"xl/worksheets/{sheet_name}"
                if sheet_path not in in_names:
                    continue

                if rels_path in in_names:
                    try:
                        rels_root = ET.fromstring(z_in.read(rels_path))
                    except Exception:
                        rels_root = ET.Element(f"{{{RELS_NS}}}Relationships")
                else:
                    rels_root = ET.Element(f"{{{RELS_NS}}}Relationships")

                # จับคู่ด้วย (rtype, normalized_target) และตัดความสัมพันธ์ drawing ซ้ำซ้อนออก (หากมี)
                used_nums = []
                existing_by_norm = {}
                duplicates_to_remove = []
                for rel in list(rels_root):
                    rid = rel.attrib.get('Id', '')
                    rtype = rel.attrib.get('Type', '')
                    norm_t = _normalize_ooxml_target('xl/worksheets', rel.attrib.get('Target', ''))
                    m_id = re.match(r'^rId(\d+)$', rid)
                    if m_id:
                        used_nums.append(int(m_id.group(1)))
                    key = (rtype, norm_t)
                    if key in existing_by_norm and (rtype.endswith('/drawing') or rtype.endswith('/vmlDrawing')):
                        duplicates_to_remove.append(rel)
                    else:
                        existing_by_norm[key] = rid

                rels_changed = False
                for dup in duplicates_to_remove:
                    rels_root.remove(dup)
                    rels_changed = True

                next_num = (max(used_nums) + 1) if used_nums else 1
                drawing_rid = None
                vml_rid = None

                for entry in orig_rels:
                    rtype = entry['type']
                    target = entry['target']
                    norm_t = entry.get('norm_target') or _normalize_ooxml_target('xl/worksheets', target)
                    rid = existing_by_norm.get((rtype, norm_t))
                    if not rid:
                        rid = f"rId{next_num}"
                        next_num += 1
                        ET.SubElement(rels_root, f"{{{RELS_NS}}}Relationship", {
                            'Id': rid, 'Type': rtype, 'Target': target
                        })
                        existing_by_norm[(rtype, norm_t)] = rid
                        rels_changed = True
                    if rtype.endswith('/drawing'):
                        drawing_rid = rid
                    elif rtype.endswith('/vmlDrawing'):
                        vml_rid = rid

                if rels_changed:
                    ET.register_namespace('', RELS_NS)
                    patched_entries[rels_path] = ET.tostring(rels_root, encoding='utf-8', xml_declaration=True)

                sheet_xml = z_in.read(sheet_path).decode('utf-8', 'ignore')
                sheet_changed = False
                if drawing_rid:
                    sheet_xml, ch1 = _insert_sheet_drawing_tag(sheet_xml, 'drawing', drawing_rid)
                    sheet_changed = sheet_changed or ch1
                if vml_rid:
                    sheet_xml, ch2 = _insert_sheet_drawing_tag(sheet_xml, 'legacyDrawing', vml_rid)
                    sheet_changed = sheet_changed or ch2

                if sheet_changed:
                    patched_entries[sheet_path] = sheet_xml.encode('utf-8')

            # เติม Content_Types ที่ขาดหาย (หากมี)
            if ct_tags and '[Content_Types].xml' in in_names:
                ct_xml = z_in.read('[Content_Types].xml').decode('utf-8', 'ignore')
                ct_changed = False
                for tag in ct_tags:
                    m_part = re.search(r'PartName="([^"]+)"', tag, re.I)
                    m_ext = re.search(r'Extension="([^"]+)"', tag, re.I)
                    key_check = m_part.group(1) if m_part else (f'Extension="{m_ext.group(1)}"' if m_ext else tag)
                    if key_check not in ct_xml:
                        ct_xml = ct_xml.replace('</Types>', f'{tag}</Types>', 1)
                        ct_changed = True
                if ct_changed:
                    patched_entries['[Content_Types].xml'] = ct_xml.encode('utf-8')

            with zipfile.ZipFile(temp_zip, 'w', compression=zipfile.ZIP_DEFLATED) as z_out:
                for item in z_in.infolist():
                    fname = item.filename
                    if fname in patched_entries:
                        z_out.writestr(item, patched_entries[fname])
                    elif fname in files_map and (fname.lower().startswith('xl/drawings/') or 'vml' in fname.lower()):
                        z_out.writestr(item, files_map[fname])
                    else:
                        z_out.writestr(item, z_in.read(fname))

                written = set(in_names)
                for fname, fbytes in patched_entries.items():
                    if fname not in written:
                        z_out.writestr(fname, fbytes)
                        written.add(fname)
                for d_name, d_bytes in files_map.items():
                    if d_name not in written:
                        z_out.writestr(d_name, d_bytes)
                        written.add(d_name)
        os.replace(temp_zip, filepath)
        return True
    except Exception:
        if os.path.exists(temp_zip):
            try:
                os.remove(temp_zip)
            except Exception:
                pass
        return False


def sanitize_summary_sheet_headers(wb):
    """แก้ไขช่องแสดงประจำเดือน C5 หากมีฟอร์แมต B1 เพี้ยนให้กลับเป็นข้อความปกติ"""
    for sname in wb.sheetnames:
        clean = sname.strip().lower()
        if 'wk' in clean or 'summary' in clean:
            ws = wb[sname]
            try:
                c5 = ws['C5']
                val = c5.value
                nf = str(c5.number_format or '')
                if 'B1' in nf or (isinstance(val, str) and 'B1' in val) or hasattr(val, 'strftime'):
                    if hasattr(val, 'strftime'):
                        c5.value = val.strftime('%b %Y')
                    elif isinstance(val, str):
                        c5.value = val.replace('B1', '').strip() or 'Nov 2026'
                    c5.number_format = '@'
            except Exception:
                pass


def inject_fingerprint_scans_to_workbook(main_file, scan_records, col_config=None):
    """
    กรอกเวลาสแกนนิ้วลงในไฟล์ STAFF TIME (.xlsx / .xlsm) ทับไฟล์เดิมทันที (Direct Overwrite):
    - ป้องกันไฟล์เสียด้วย keep_vba=True (เมื่อเป็น .xlsm รักษาระบบ Macro และ VBA 100%)
    - พร้อมสำรองไฟล์ .bak ปลอดภัยเสมอ
    - ชีทว่าง: นำเข้า A (AC-No), B (Name), C (Dept), D (Date), E (Time)
    - ชีทเดิม: อัปเดตเวลาลงช่อง E (Time) ให้ตรงคน หรือต่อท้ายแถวใหม่
    """
    if not main_file or not os.path.exists(main_file):
        return {'success': False, 'error': f"ไม่พบไฟล์ STAFF TIME: {main_file}"}

    if not scan_records:
        return {'success': False, 'error': "ไม่พบข้อมูลรายการสแกนนิ้วที่จะบันทึก"}

    is_xlsm = str(main_file).lower().endswith('.xlsm')
    orig_drawings = extract_workbook_drawings(main_file)
    try:
        wb = openpyxl.load_workbook(main_file, keep_vba=is_xlsm)
    except PermissionError:
        return {
            'success': False,
            'error': f"ไฟล์ {os.path.basename(main_file)} กำลังถูกเปิดอยู่ในโปรแกรม Excel กรุณาปิดโปรแกรม Excel ก่อนดำเนินการ"
        }
    except Exception as e:
        return {'success': False, 'error': f"ไม่สามารถเปิดไฟล์ Excel ได้: {e}"}

    sheet_date_map = map_workbook_sheets(wb)
    cfg = dict(col_config or get_default_column_config())

    # ย้ายเวลาสแกนหลังเที่ยงคืนถึง 04:00 น. จากวันถัดไป (D+1) กลับไปต่อท้ายในวันเดิม (D) ก่อนจัดกลุ่ม
    scan_records, overnight_carried = _carry_after_midnight_import_records(wb, sheet_date_map, scan_records, cfg)

    # Group records by date
    by_date = {}
    for r in scan_records:
        d = r.get('date')
        if d:
            by_date.setdefault(d, []).append(r)

    updated_count = 0
    empty_count = 0
    unmatched_emps = []
    unmatched_dates = []
    sheets_touched = set()

    for d, d_recs in by_date.items():
        s_name = sheet_date_map.get(d)
        if not s_name or s_name not in wb.sheetnames:
            unmatched_dates.append(d)
            continue

        ws = wb[s_name]
        d_cfg = detect_daily_sheet_columns(ws, default_cfg=cfg)
        emp_id_col = d_cfg.get('emp_id_col', 'A').upper()
        emp_name_col = d_cfg.get('emp_name_col', 'B').upper()
        scan_col = d_cfg.get('scan_col', 'E').upper()
        start_row = int(d_cfg.get('start_row', 2))

        # Build fast lookup map for this sheet
        id_map = {}
        name_map = {}
        for r in range(start_row, ws.max_row + 1):
            raw_id = ws[f"{emp_id_col}{r}"].value
            val_id = normalize_emp_id(raw_id)
            val_name = clean_thai_name(str(ws[f"{emp_name_col}{r}"].value or ''))
            if val_id:
                id_map[val_id] = r
                id_map[val_id.lstrip('0')] = r
            if val_name:
                name_map[val_name] = r

        if not id_map:
            # ชีทรายวันยังว่างอยู่ (เช่น 01.11.69, 02.11.69):
            # นำข้อมูลสแกนนิ้วลงในคอลัมน์ A (AC-No), B (Name), C (Dept), D (Date), E (Time)
            # รวมรายการสแกนของคนเดียวกันในวันเดียวกันเข้าด้วยกันก่อน เพื่อป้องกันแถวซ้ำซ้อนกรณีมีหลายสแกนต่อคน
            consolidated_recs = []
            seen_recs = {}
            for r_item in d_recs:
                k = (r_item.get('ac_no') or '').strip() or clean_thai_name(r_item.get('name') or '')
                if not k:
                    consolidated_recs.append(dict(r_item))
                    continue
                if k not in seen_recs:
                    c_dict = dict(r_item)
                    seen_recs[k] = c_dict
                    consolidated_recs.append(c_dict)
                else:
                    seen_recs[k]['time'] = merge_scan_times(seen_recs[k].get('time', ''), r_item.get('time', ''))

            for idx, r_item in enumerate(consolidated_recs):
                target_row = start_row + idx
                r_id = _sanitize_excel_text(r_item.get('ac_no', '')).strip()
                r_name = _sanitize_excel_text(r_item.get('name', '')).strip()
                r_dept = _sanitize_excel_text(r_item.get('dept', '')).strip()
                d_obj = r_item.get('date')
                d_str = _sanitize_excel_text(d_obj.strftime('%d/%m/%Y') if hasattr(d_obj, 'strftime') else str(d_obj or ''))
                t_str = _sanitize_excel_text(r_item.get('time', '')).strip()

                if r_id.isdigit():
                    ws[f"{emp_id_col}{target_row}"].value = int(r_id)
                else:
                    ws[f"{emp_id_col}{target_row}"].value = r_id
                ws[f"{emp_name_col}{target_row}"].value = r_name
                ws[f"C{target_row}"].value = r_dept
                ws[f"D{target_row}"].value = d_str
                ws[f"{scan_col}{target_row}"].value = t_str

                if target_row > 228:
                    _copy_fingerprint_formula_row(ws, src_row=2, dst_row=target_row)

                if t_str:
                    updated_count += 1
                else:
                    empty_count += 1
                sheets_touched.add(s_name)
        else:
            # ชีทมีข้อมูลพนักงานเดิมอยู่แล้ว: อัปเดตเวลาลงช่อง E ให้ตรงกับพนักงาน
            for r_item in d_recs:
                r_id = _sanitize_excel_text(r_item.get('ac_no', '')).strip()
                r_name = clean_thai_name(_sanitize_excel_text(r_item.get('name', '')))
                t_str = _sanitize_excel_text(r_item.get('time', '')).strip()

                if not t_str:
                    empty_count += 1
                    continue

                target_row = id_map.get(r_id) or id_map.get(r_id.lstrip('0'))
                if not target_row and r_name in name_map:
                    target_row = name_map[r_name]
                if not target_row and r_name:
                    for nm, rx in name_map.items():
                        if check_name_similarity(r_name, nm):
                            target_row = rx
                            break

                if target_row:
                    cur_val = _sanitize_excel_text(ws[f"{scan_col}{target_row}"].value or '').strip()
                    ws[f"{scan_col}{target_row}"].value = _sanitize_excel_text(
                        merge_scan_times(cur_val, t_str) if cur_val else t_str
                    )
                    updated_count += 1
                    sheets_touched.add(s_name)
                else:
                    unmatched_emps.append({
                        'ac_no': r_id,
                        'name': r_item.get('name', ''),
                        'date': d,
                        'sheet': s_name,
                        'time': t_str
                    })

    # อัปเกรดสูตรช่อง Total รุ่นเก่า (ลบ 1 ชม. คงที่) ทั้งชีตรายวันและชีต DEMO เป็นสูตรหักพักเที่ยงตามช่วงเวลาจริง
    formula_upgrade_res = upgrade_legacy_total_formulas_in_workbook(wb, sheet_date_map=sheet_date_map, col_config=cfg)

    # สร้างไฟล์สำรองแบบระบุวัน-เวลาในโฟลเดอร์ Backup_STAFF_TIME ทุกครั้งก่อนบันทึก (ไม่เขียนทับไฟล์สำรองเดิม)
    backup_file = create_timestamped_backup(main_file)

    # บันทึกผ่าน Safe Staging + คืนค่า Drawings + ตรวจสอบโครงสร้าง OOXML ก่อนแทนที่ไฟล์จริง
    ts_stage = datetime.now().strftime("%Y%m%d_%H%M%S")
    staging_file = f"{main_file}.staging_{ts_stage}.tmp"
    try:
        sanitize_summary_sheet_headers(wb)
        wb.save(staging_file)
        wb.close()
        if orig_drawings and (orig_drawings.get('files') or orig_drawings.get('sheet_rels')):
            restore_workbook_drawings(staging_file, orig_drawings)

        pkg_ok, pkg_msg = verify_excel_package_integrity(staging_file)
        if not pkg_ok:
            try:
                if os.path.exists(staging_file):
                    os.remove(staging_file)
            except Exception:
                pass
            return {
                'success': False,
                'backup_file': backup_file,
                'error': f"ตรวจพบโครงสร้างไฟล์ Excel ผิดปกติก่อนบันทึก ({pkg_msg})\nระบบยกเลิกการเขียนทับเพื่อปกป้องไฟล์ต้นฉบับของท่านแล้ว"
            }

        os.replace(staging_file, main_file)
    except PermissionError:
        try:
            if os.path.exists(staging_file):
                os.remove(staging_file)
        except Exception:
            pass
        return {
            'success': False,
            'backup_file': backup_file,
            'error': f"ไฟล์ {os.path.basename(main_file)} กำลังถูกเปิดอยู่ในโปรแกรม Excel กรุณาปิดโปรแกรม Excel แล้วลองใหม่อีกครั้ง"
        }
    except Exception as e:
        try:
            if os.path.exists(staging_file):
                os.remove(staging_file)
        except Exception:
            pass
        return {'success': False, 'backup_file': backup_file, 'error': f"ไม่สามารถบันทึกไฟล์ Excel ได้: {e}"}

    return {
        'success': True,
        'updated_count': updated_count,
        'empty_count': empty_count,
        'overnight_carried': overnight_carried,
        'backup_file': backup_file,
        'unmatched_count': len(unmatched_emps),
        'sheets_updated': len(sheets_touched),
        'dates_processed': len(by_date),
        'total_records': len(scan_records),
        'total_formulas_upgraded': formula_upgrade_res.get('total_upgraded', 0),
        'demo_formulas_upgraded': formula_upgrade_res.get('demo_upgraded', 0),
        'unmatched_dates': unmatched_dates,
        'unmatched_emps': unmatched_emps
    }


