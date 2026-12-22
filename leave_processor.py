# -*- coding: utf-8 -*-
"""
CNTIWEB Leave & Attendance Parsers, Shared Evaluation Engine, Workbook Processor,
and Attendance Anomaly Detection Engine for CNT STAFF TIME AUTOMATION.
"""

import os
import re
import shutil
from datetime import datetime, timedelta, time, date
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd

from cntiweb_sync import is_excluded_leave_status, is_waiting_leave_status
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
from excel_engine import (
    get_settings_file_path,
    load_app_settings,
    save_app_settings,
    set_cell_time,
    read_excel_safely,
    detect_daily_sheet_columns,
    resolve_workbook_columns,
    _find_existing_col_formula_pattern,
    get_formula_pattern_for_col,
    _is_cell_matching_time,
    _adapt_overnight_row_formulas,
    build_lunch_aware_total_formula,
    is_legacy_flat_lunch_formula,
    upgrade_legacy_total_formulas_in_workbook,
    map_workbook_sheets,
    _build_workbook_day_scan_index,
    _collect_cross_day_overnight_transfers,
    _carry_after_midnight_import_records,
    create_audit_report,
    read_fingerprint_file,
    parse_multiple_fingerprint_files,
    _copy_fingerprint_formula_row,
    _XML_ILLEGAL_CHARS_RE,
    _sanitize_excel_text,
    _normalize_ooxml_target,
    create_timestamped_backup,
    verify_excel_package_integrity,
    extract_workbook_drawings,
    _insert_sheet_drawing_tag,
    restore_workbook_drawings,
    sanitize_summary_sheet_headers,
    inject_fingerprint_scans_to_workbook,
)


def parse_approval_records(df_appr, target_dates, log_callback):
    """
    อ่านไฟล์การลาที่ได้รับการอนุมัติ คัดกรองเฉพาะแถวที่ตรงกับช่วงวันที่ในไฟล์ STAFF TIME
    รองรับทั้งการลาวันเดียว และการลาช่วงยาวข้ามเดือน (เช่น 2026-08-10 To 2026-11-07 รวม 90 วัน)
    """
    header_idx = -1
    for i in range(min(15, len(df_appr))):
        row_str = " ".join([str(x) for x in df_appr.iloc[i].values if pd.notna(x)])
        if "ประเภทการลา" in row_str or "ชื่อพนักงาน" in row_str or "ชื่อ-นามสกุล" in row_str:
            header_idx = i
            break
            
    if header_idx == -1:
        log_callback("⚠️ ไม่พบแถวหัวตารางมาตรฐานในการลาที่ได้รับการอนุมัติ ใช้แถวที่ 2 เป็นค่าเริ่มต้น")
        header_idx = 1

    df_data = df_appr.iloc[header_idx + 1:].copy().reset_index(drop=True)
    header_vals = [str(x or "").strip().lower() for x in df_appr.iloc[header_idx].values]
    col_status = -1
    for h_i, h_v in enumerate(header_vals):
        if "สถานะ" in h_v or "status" in h_v:
            col_status = h_i
            break

    col_emp = 1    # Col B: ชื่อพนักงาน
    col_type = 2   # Col C: ประเภทการลา
    col_date = 3   # Col D: วันที่ลา
    col_dur = 5    # Col F: จำนวนวันที่ลา
    if col_status == -1 and len(header_vals) > 6 and not header_vals[6]:
        col_status = 6  # Fallback เฉพาะกรณีคอลัมน์ G ไม่มีหัวตารางระบุ (ไม่ชนช่องหมายเหตุ)

    records = []
    seen_entries = set()
    skipped_count = 0
    skipped_holiday_leave_count = 0
    excluded_status_count = 0
    waiting_approve_count = 0

    for row_idx, row in df_data.iterrows():
        if len(row) <= max(col_emp, col_type, col_date):
            continue

        status_raw = str(row[col_status]).strip() if (0 <= col_status < len(row) and pd.notna(row[col_status])) else ""
        if is_excluded_leave_status(status_raw):
            excluded_status_count += 1
            continue
        is_wait_status = is_waiting_leave_status(status_raw)
            
        emp_raw = row[col_emp]
        type_raw = row[col_type]
        date_raw = row[col_date]
        dur_raw = row[col_dur] if len(row) > col_dur else ""
        
        if pd.isna(emp_raw) or pd.isna(type_raw) or pd.isna(date_raw):
            continue
            
        emp_id = extract_emp_id(emp_raw)
        if not emp_id:
            continue
            
        date_matches = re.findall(r'\b\d{4}[-/]\d{1,2}[-/]\d{1,2}\b|\b\d{1,2}[-/]\d{1,2}[-/]\d{4}\b', str(date_raw))
        parsed_dates = []
        for m_str in date_matches:
            for fmt in ['%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y']:
                try:
                    parsed_dates.append(datetime.strptime(m_str, fmt).date())
                    break
                except ValueError:
                    pass
                    
        if len(parsed_dates) == 1 and len(row) > 4 and pd.notna(row[4]):
            m_col4 = re.findall(r'\b\d{4}[-/]\d{1,2}[-/]\d{1,2}\b|\b\d{1,2}[-/]\d{1,2}[-/]\d{4}\b', str(row[4]))
            for m_str in m_col4:
                for fmt in ['%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y']:
                    try:
                        parsed_dates.append(datetime.strptime(m_str, fmt).date())
                        break
                    except ValueError:
                        pass
                        
        if not parsed_dates:
            continue
            
        start_date = min(parsed_dates)
        end_date = max(parsed_dates)

        # ตรวจสอบกรณีระบุวันที่เดียวแต่มีระบุจำนวนวันใน Col F (เช่น ลาคลอด 90 วัน หรือ ลาต่อเนื่องหลายวัน)
        if len(parsed_dates) == 1 and dur_raw:
            m_days = re.search(r'(\d+(?:\.\d+)?)\s*วัน', str(dur_raw))
            if m_days:
                num_days = float(m_days.group(1))
                if num_days > 1:
                    end_date = start_date + timedelta(days=int(num_days) - 1)

        is_partial, hrs = parse_leave_duration(dur_raw)
        total_span_days = (end_date - start_date).days + 1
        is_multi_day = (total_span_days > 1)
                
        cur_d = start_date
        while cur_d <= end_date:
            if cur_d in target_dates:
                is_sunday = (cur_d.weekday() == 6)
                is_holiday, h_name = is_company_holiday(cur_d)

                # กฎการลาคร่อมวันหยุดบริษัทและวันอาทิตย์ (Holiday & Sunday Skip Engine):
                # ถ้าลามากกว่า 1 วันต่อกัน (รวมถึงการลาช่วงยาว เช่น ลาคลอด/ลาไม่รับค่าจ้าง 90 วัน) แล้วไปตรงกับวันอาทิตย์ หรือวันหยุดบริษัท
                # "ให้ไม่นับเป็นการลา ให้ถือว่าเป็นวันหยุด หรือหยุดนักขัตฤกษ์"
                if is_sunday or is_holiday:
                    skipped_holiday_leave_count += 1
                    cur_d += timedelta(days=1)
                    continue

                entry_key = (emp_id, cur_d.isoformat(), str(type_raw).strip())
                if entry_key in seen_entries:
                    skipped_count += 1
                else:
                    seen_entries.add(entry_key)
                    if is_wait_status:
                        waiting_approve_count += 1
                    records.append({
                        'emp_id': emp_id,
                        'emp_raw': str(emp_raw).strip(),
                        'date': cur_d,
                        'leave_type_raw': type_raw,
                        'is_partial': is_partial,
                        'hours': hrs,
                        'leave_status': status_raw,
                        'start_time_raw': str(date_raw),
                        'end_time_raw': str(date_raw)
                    })
            cur_d += timedelta(days=1)

    if excluded_status_count > 0:
        log_callback(f"ℹ️ ข้ามรายการลาสถานะยกเลิก/ไม่อนุมัติ: {excluded_status_count} รายการ")
    if waiting_approve_count > 0:
        log_callback(f"ℹ️ รวมข้อมูลวันลาสถานะรออนุมัติ (Waiting Approve): {waiting_approve_count} วัน (ถือว่ายื่นลาแล้ว)")
    if skipped_holiday_leave_count > 0:
        log_callback(f"ℹ️ ข้ามวันอาทิตย์/วันหยุดบริษัทที่ไม่นับเป็นวันลา (ลาคร่อมวันหยุด): {skipped_holiday_leave_count} วัน")
    if skipped_count > 0:
        log_callback(f"ℹ️ พบข้อมูลวันลาที่ซ้ำกันในการลาที่ได้รับการอนุมัติและข้ามไป: {skipped_count} รายการ")
    return records


def parse_attendance_records(df_att, target_dates, log_callback):
    """
    อ่านไฟล์ใบแจ้งการมาทำงาน (CNTIWEB) คัดกรองเฉพาะวันที่ตรงกับไฟล์ STAFF TIME
    """
    header_idx = -1
    for i in range(min(15, len(df_att))):
        row_str = " ".join([str(x) for x in df_att.iloc[i].values if pd.notna(x)])
        if "ชื่อ-นามสกุล" in row_str and "เวลา" in row_str:
            header_idx = i
            break
            
    if header_idx == -1:
        log_callback("⚠️ ไม่พบแถวหัวตารางมาตรฐานในใบแจ้งการมาทำงาน ใช้แถวที่ 4 เป็นค่าเริ่มต้น")
        header_idx = 3

    df_data = df_att.iloc[header_idx + 1:].copy().reset_index(drop=True)
    att_headers = [str(x or "").strip().lower() for x in df_att.iloc[header_idx].values]
    col_att_status = -1
    for h_i, h_v in enumerate(att_headers):
        if "สถานะ" in h_v or "status" in h_v:
            col_att_status = h_i
            break

    col_emp = 2    # Col C: ชื่อ-นามสกุล
    col_type = 4   # Col E: ประเภท
    col_date = 5   # Col F: วันที่
    col_time = 6   # Col G: เวลาเข้า-ออก

    records = []
    seen_keys = set()

    for row_idx, row in df_data.iterrows():
        if col_att_status >= 0 and col_att_status < len(row) and pd.notna(row[col_att_status]):
            if is_excluded_leave_status(row[col_att_status]):
                continue
        emp_raw = row[col_emp]
        type_raw = row[col_type]
        date_val = row[col_date]
        time_raw = row[col_time]
        
        if pd.isna(emp_raw) or pd.isna(date_val) or pd.isna(time_raw):
            continue
            
        emp_id = extract_emp_id(emp_raw)
        if not emp_id:
            continue
            
        dt = None
        if isinstance(date_val, (datetime, date)):
            dt = date_val.date() if isinstance(date_val, datetime) else date_val
        else:
            m_d = re.search(r'\b\d{4}[-/]\d{1,2}[-/]\d{1,2}\b|\b\d{1,2}[-/]\d{1,2}[-/]\d{4}\b', str(date_val))
            if m_d:
                for fmt in ['%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y']:
                    try:
                        dt = datetime.strptime(m_d.group(0), fmt).date()
                        break
                    except ValueError:
                        pass
        if not dt or dt not in target_dates:
            continue
            
        t_dec = to_decimal_hours(time_raw)
        if t_dec is None:
            continue
            
        target_col = None
        target_time_obj = None
        
        # กฎเวลา: เช้าเริ่มหลัง 04:00 - 11:30 น., ส่วน > 11:30 น. และหลังเที่ยงคืน 00:00 - 04:00 น. ถือเป็นเวลาเลิกงาน (M)
        if AFTER_MIDNIGHT_CHECKOUT_CUTOFF < t_dec <= 11.5:
            target_col = 'L'
            target_time_obj = time(7, 30)
        elif t_dec > 11.5 or is_after_midnight_checkout(t_dec):  # เย็น/ดึก (หลังเที่ยงคืนถึง 04:00) ปัดเศษลงช่วงละ 30 นาที
            target_col = 'M'
            target_time_obj = calculate_checkout_time(time_raw)
            
        if not target_col:
            continue
            
        rec_key = (emp_id, dt.isoformat(), target_col, str(target_time_obj))
        if rec_key in seen_keys:
            continue
        seen_keys.add(rec_key)
        
        records.append({
            'emp_id': emp_id,
            'emp_raw': emp_raw,
            'date': dt,
            'target_col': target_col,
            'target_time': target_time_obj,
            'orig_time': time_raw
        })
        
    return records


def evaluate_all_records(wb, sheet_date_map, leave_records, attendance_records, col_config=None):
    """
    ฟังก์ชันแกนกลางตัวเดียวที่ตัดสินใจตรวจสอบ Safeguard, ตรวจชื่อ-รหัส, ตรวจความขัดแย้ง
    และคำนวณเซลล์ที่จะแก้ไข คืนค่า (summary, evaluated_items) ใช้ร่วมกันทั้ง Preview และ Run จริง
    """
    cfg = resolve_workbook_columns(wb, col_config)
    emp_id_col = cfg.get('emp_id_col', 'A').upper().strip() or 'A'
    emp_name_col = cfg.get('emp_name_col', 'B').upper().strip() or 'B'
    scan_col = cfg.get('scan_col', 'E').upper().strip() or 'E'
    leave_type_col = cfg.get('leave_type_col', 'G').upper().strip() or 'G'
    checkin_col = cfg.get('checkin_col', 'L').upper().strip() or 'L'
    checkout_col = cfg.get('checkout_col', 'M').upper().strip() or 'M'
    leave_code_col = cfg.get('leave_code_col', 'Q').upper().strip() or 'Q'
    try:
        start_row = int(cfg.get('start_row', 2))
    except Exception:
        start_row = 2

    # ดัชนีพนักงานประจำแต่ละชีท
    # ดัชนีพนักงานประจำแต่ละชีท (จับคู่ตรงด้วยรหัสพนักงานเป็นหลัก 100%)
    sheet_emp_id_map = {}
    all_employees = set()

    for dt, sheet_name in sheet_date_map.items():
        ws = wb[sheet_name]
        emp_id_rows = {}
        for row in range(start_row, ws.max_row + 1):
            val_id = ws[f"{emp_id_col}{row}"].value
            val_name = ws[f"{emp_name_col}{row}"].value
            eid = extract_emp_id(val_id) if val_id is not None else ""
            raw_name = str(val_name).strip() if val_name is not None and str(val_name) != 'nan' else ""

            if eid:
                emp_id_rows[eid] = (row, raw_name)
                all_employees.add((eid, raw_name))

        sheet_emp_id_map[sheet_name] = emp_id_rows

    def find_emp_row(sheet_name, emp_id, emp_raw_name):
        id_map = sheet_emp_id_map.get(sheet_name, {})
        if emp_id in id_map:
            row, s_name = id_map[emp_id]
            return row, s_name, 'ok', ""
        return None, "", 'not_found', f"ไม่พบรหัส {emp_id} ในตารางชีทนี้"

    full_day_leaves = {}
    partial_unpaid_leaves = set()
    for rec in leave_records:
        if not rec.get('is_partial', False):
            full_day_leaves[(rec['emp_id'], rec['date'])] = rec
        elif is_unpaid_leave(rec.get('leave_type_raw', '')):
            partial_unpaid_leaves.add((rec['emp_id'], rec['date']))

    att_slip_keys = {(r['emp_id'], r['date'], r['target_col']) for r in attendance_records}
    pending_cell_updates = {}

    overnight_ctx = _collect_cross_day_overnight_transfers(wb, sheet_date_map, col_config=cfg)
    effective_scans = overnight_ctx['effective_scans']
    moved_in_info = overnight_ctx['moved_in_info']
    moved_out_info = overnight_ctx['moved_out_info']

    def get_effective_scan(s_name, r_idx, ws_obj):
        k = (s_name, r_idx)
        if k in effective_scans:
            return effective_scans[k]
        return ws_obj[f"{scan_col}{r_idx}"].value

    evaluated_items = []
    counts = {
        'total': len(leave_records) + len(attendance_records),
        'update': 0,
        'skip_scan': 0,
        'skip_dup': 0,
        'conflict': 0,
        'mismatch': 0,
        'not_found': 0,
        'leave_updates': 0,
        'leave_skips': 0,
        'attend_updates': 0,
        'attend_skips': 0,
    }

    # 1. ประเมินการลาที่ได้รับการอนุมัติ
    for rec in leave_records:
        sheet_name = sheet_date_map.get(rec['date'])
        if not sheet_name:
            continue
        ws = wb[sheet_name]
        clean_name = clean_leave_text(rec['leave_type_raw'])
        leave_code = get_leave_code(clean_name)
        is_partial = rec.get('is_partial', False)
        hrs = rec.get('hours', None)

        row, s_name, m_type, m_msg = find_emp_row(sheet_name, rec['emp_id'], rec['emp_raw'])

        if m_type == 'not_found':
            counts['not_found'] += 1
            counts['leave_skips'] += 1
            evaluated_items.append({
                'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                'input_name': rec['emp_raw'], 'sheet_name': '-', 'type': 'วันลา',
                'leave_type': clean_name, 'status': '⚠️ ไม่พบพนักงานในชีท', 'status_type': 'not_found',
                'scans': '-', 'target_cells': '-', 'action': 'ข้าม: ไม่พบรหัสและชื่อพนักงานในชีทนี้',
                'detail': m_msg, 'row': None, 'cell_updates': {},
                'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": "-", "type": "วันลา", "status": "⚠️ ไม่พบพนักงานในชีท", "scans": "-", "detail": m_msg}
            })
            continue


        scan_val = get_effective_scan(sheet_name, row, ws)
        h_in, h_out, scans_list, e_min, e_max = check_fingerprint_scans(scan_val)
        scans_str = ", ".join(scans_list) if scans_list else "-"

        if h_in and h_out:
            if not is_partial:
                counts['skip_scan'] += 1
                counts['leave_skips'] += 1
                evaluated_items.append({
                    'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                    'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'วันลา',
                    'leave_type': clean_name, 'status': '⚠️ ข้าม: สแกนนิ้วครบแล้ว', 'status_type': 'skip_scan',
                    'scans': scans_str, 'target_cells': f"{leave_type_col}{row}", 'action': f"ข้าม: พบสแกนเข้า-ออกครบ ({scans_str}) อาจกรอกลาผิดวัน",
                    'detail': f"มีการสแกนนิ้วทั้งเข้าและออก ข้ามการบันทึก '{clean_name}'", 'row': row, 'cell_updates': {},
                    'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "วันลา", "status": "⚠️ ข้าม: สแกนนิ้วครบแล้ว", "scans": scans_str, "detail": f"สแกนนิ้วครบทั้งเข้า-ออก ({scans_str}) ข้าม '{clean_name}'"}
                })
                continue
            elif e_min is not None and e_max is not None and e_min <= 7.58 and e_max >= 16.5:
                counts['skip_scan'] += 1
                counts['leave_skips'] += 1
                evaluated_items.append({
                    'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                    'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'วันลา',
                    'leave_type': clean_name, 'status': '⚠️ ข้าม: สแกนครบเต็มเวลาปกติ', 'status_type': 'skip_scan',
                    'scans': scans_str, 'target_cells': f"{leave_type_col}{row}", 'action': f"ข้าม: สแกนเต็มเวลาปกติ ({scans_str}) ข้าม '{clean_name}'",
                    'detail': f"สแกนเข้า {e_min:.2f} และออก {e_max:.2f} เต็มเวลาปกติ", 'row': row, 'cell_updates': {},
                    'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "วันลา", "status": "⚠️ ข้าม: สแกนครบเต็มเวลาปกติ", "scans": scans_str, "detail": f"สแกนนิ้วเต็มเวลาปกติ ({scans_str}) ข้าม '{clean_name}'"}
                })
                continue

        cell_g_val = str(ws[f"{leave_type_col}{row}"].value or '').strip()
        cell_q_val = str(ws[f"{leave_code_col}{row}"].value or '').strip()
        is_unpaid = is_unpaid_leave(clean_name) or is_unpaid_leave(rec.get('leave_type_raw', ''))

        # ตรวจสอบเงื่อนไขวันอาทิตย์:
        # กฎ: หากเป็นวันอาทิตย์ ให้ไม่นับเป็นการลา ให้ถือว่าเป็นวันหยุดประจำสัปดาห์ ข้าม ไม่บันทึกเป็นวันลา
        is_sunday = (rec['date'].weekday() == 6)
        if is_sunday:
            counts['leave_skips'] += 1
            evaluated_items.append({
                'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'วันอาทิตย์',
                'leave_type': clean_name, 'status': 'ℹ️ ข้าม: วันอาทิตย์ (ไม่นับเป็นวันลา)', 'status_type': 'skip_sunday',
                'scans': scans_str, 'target_cells': '-', 'action': f"ข้าม: วันอาทิตย์เป็นวันหยุดประจำสัปดาห์ ไม่นำวันลา '{clean_name}' มาบันทึก",
                'detail': f"วันอาทิตย์ (วันหยุดประจำสัปดาห์) ไม่บันทึกเป็นวันลา", 'row': row, 'cell_updates': {},
                'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "วันอาทิตย์", "status": "ℹ️ ข้าม (วันอาทิตย์)", "scans": scans_str, "detail": f"วันอาทิตย์ไม่บันทึกวันลา '{clean_name}'"}
            })
            continue

        # ตรวจสอบเงื่อนไขวันหยุดบริษัท:
        # กฎ: ในกรณีที่เป็นวันหยุดบริษัท จะไม่เอาเงื่อนไขการลาไปกรอกลงช่อง G
        # - คนที่ไม่มีสแกน: บังคับกรอก 'น' ในช่อง Q และช่อง G ต้องว่างเปล่า (ล้างค่าวันลาออก ถือเป็นวันหยุดนักขัตฤกษ์)
        # - คนที่มีสแกน: ปล่อยตามสูตรคำนวณของ Excel (ไม่กรอก 'น' และไม่ลงวันลาในช่อง G)
        is_holiday, holiday_name = is_company_holiday(rec['date'], ws, leave_code_col=leave_code_col)
        if is_holiday:
            if h_in or h_out:
                # มีสแกนทำงาน: ปล่อยตามสูตรคำนวณ ไม่ลงวันลาใดๆ
                cell_updates = {}
                target_cells_list = []
                mod_actions = []

                if cell_g_val and cell_g_val != "None":
                    cell_updates[f"{leave_type_col}{row}"] = None
                    mod_actions.append(f"ล้างข้อความวันลาช่อง {leave_type_col}{row} (วันหยุดบริษัทมีสแกนทำงาน)")
                    target_cells_list.append(f"{leave_type_col}{row}")

                if cell_q_val and not cell_q_val.startswith("=") and cell_q_val in ['พ', 'ป', 'อ', 'น']:
                    formula_pat = get_formula_pattern_for_col(ws, leave_code_col, start_row)
                    restored_f = formula_pat.format(row=row)
                    cell_updates[f"{leave_code_col}{row}"] = restored_f
                    mod_actions.append(f"คืนค่าสูตรคำนวณช่อง {leave_code_col}{row} ➔ '{restored_f}'")
                    target_cells_list.append(f"{leave_code_col}{row}")

                if not cell_updates:
                    counts['leave_skips'] += 1
                    evaluated_items.append({
                        'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                        'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'วันหยุดบริษัท',
                        'leave_type': '-', 'status': '⚠️ ข้าม: วันหยุดบริษัท (มีสแกน)', 'status_type': 'skip_scan',
                        'scans': scans_str, 'target_cells': '-', 'action': f"ข้าม: พบสแกน ({scans_str}) ในวันหยุดบริษัท ({holiday_name}) ปล่อยคำนวณตามสูตร",
                        'detail': f"วันหยุดบริษัท ({holiday_name}) และมีสแกนเข้า/ออก ({scans_str}) ไม่บันทึกการลา ปล่อยคำนวณตามสูตร",
                        'row': row, 'cell_updates': {},
                        'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "วันหยุดบริษัท", "status": "⚠️ ข้าม (มีสแกน)", "scans": scans_str, "detail": f"มีสแกนทำงานในวันหยุด ({holiday_name}) ปล่อยตามสูตร"}
                    })
                else:
                    counts['update'] += 1
                    counts['leave_updates'] += 1
                    action_str = " | ".join(mod_actions)
                    evaluated_items.append({
                        'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                        'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'วันหยุดบริษัท',
                        'leave_type': '-', 'status': '✅ จะอัปเดต', 'status_type': 'update',
                        'scans': scans_str, 'target_cells': ", ".join(target_cells_list),
                        'action': f"วันหยุดบริษัท ({holiday_name}): {action_str}",
                        'detail': f"พบสแกน ({scans_str}) ในวันหยุด ➔ ล้างวันลาและคืนค่าสูตรคำนวณ",
                        'row': row, 'cell_updates': cell_updates,
                        'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "วันหยุดบริษัท", "status": "✅ ปรับคืนสูตร", "scans": scans_str, "detail": action_str}
                    })
                continue
            else:
                # ไม่มีสแกน: บังคับกรอก 'น' ในช่อง Q และช่อง G ต้องว่างเปล่า (ไม่ใส่อะไร)
                cell_updates = {}
                mod_actions = []
                target_cells_list = []

                if cell_q_val != 'น':
                    cell_updates[f"{leave_code_col}{row}"] = 'น'
                    mod_actions.append(f"บันทึกตัวย่อช่อง {leave_code_col}{row} ➔ 'น'")
                    target_cells_list.append(f"{leave_code_col}{row}")

                if cell_g_val and cell_g_val != "None":
                    cell_updates[f"{leave_type_col}{row}"] = None
                    mod_actions.append(f"ล้างข้อความช่อง {leave_type_col}{row} (ไม่ต้องใส่อะไร)")
                    target_cells_list.append(f"{leave_type_col}{row}")

                if not cell_updates:
                    counts['skip_dup'] += 1
                    counts['leave_skips'] += 1
                    evaluated_items.append({
                        'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                        'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'วันหยุดบริษัท',
                        'leave_type': 'วันหยุด (น)', 'status': 'ℹ️ ข้าม: วันหยุดบริษัท (ลง "น" แล้ว)', 'status_type': 'skip_dup',
                        'scans': scans_str, 'target_cells': f"{leave_code_col}{row}",
                        'action': f"ข้าม: วันหยุดบริษัท ({holiday_name}) ช่อง {leave_code_col}{row} มี 'น' และช่อง {leave_type_col}{row} ว่างอยู่แล้ว",
                        'detail': f"วันหยุดบริษัท ({holiday_name}) ลง 'น' ครบถ้วนแล้ว", 'row': row, 'cell_updates': {},
                        'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "วันหยุดบริษัท", "status": "ℹ️ ข้าม (มี น อยู่แล้ว)", "scans": scans_str, "detail": f"วันหยุด {holiday_name} มี 'น' เรียบร้อย"}
                    })
                else:
                    counts['update'] += 1
                    counts['leave_updates'] += 1
                    action_str = " | ".join(mod_actions)
                    evaluated_items.append({
                        'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                        'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'วันหยุดบริษัท',
                        'leave_type': 'วันหยุด (น)', 'status': '✅ จะอัปเดต', 'status_type': 'update',
                        'scans': scans_str, 'target_cells': ", ".join(target_cells_list),
                        'action': f"วันหยุดบริษัท ({holiday_name}): {action_str}",
                        'detail': f"วันหยุดบริษัท ({holiday_name}) ไม่มีสแกน ➔ บังคับกรอก 'น' และช่อง G ว่างเปล่า",
                        'row': row, 'cell_updates': cell_updates,
                        'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "วันหยุดบริษัท", "status": "✅ บันทึก 'น'", "scans": scans_str, "detail": action_str}
                    })
                continue

        display_leave = f"{clean_name} {hrs:g} ชม." if (is_partial and hrs is not None) else clean_name

        # วางแผนบันทึกค่าลงในแต่ละช่อง
        mod_actions = []
        cell_updates = {}
        target_cells_list = []

        # 1. จัดการข้อความประเภทการลาในช่อง G (leave_type_col)
        if display_leave not in cell_g_val:
            if cell_g_val and cell_g_val != "None":
                new_g = f"{cell_g_val} / {display_leave}"
                mod_actions.append(f"รวมช่อง {leave_type_col}{row} ➔ '{new_g}'")
                cell_updates[f"{leave_type_col}{row}"] = new_g
            else:
                mod_actions.append(f"บันทึกช่อง {leave_type_col}{row} ➔ '{display_leave}'")
                cell_updates[f"{leave_type_col}{row}"] = display_leave
            target_cells_list.append(f"{leave_type_col}{row}")

        # 2. จัดการตัวอักษรย่อในช่อง Q (leave_code_col เช่น ป, พ, อ)
        # กฎ: สถานะใช้กับ "ลาเต็มวัน" อย่างเดียว (รวมลาโดยไม่ได้รับค่าจ้าง ให้ลงตัวย่อ 'อ' ในช่อง Q ด้วย)
        if not is_partial:
            if leave_code and (leave_code not in cell_q_val or cell_q_val == "None"):
                new_q = f"{cell_q_val}/{leave_code}" if (cell_q_val and cell_q_val != "None" and not cell_q_val.startswith("=")) else leave_code
                mod_actions.append(f"บันทึกตัวย่อช่อง {leave_code_col}{row} ➔ '{new_q}'")
                cell_updates[f"{leave_code_col}{row}"] = new_q
                target_cells_list.append(f"{leave_code_col}{row}")

        # 3. จัดการเวลาเข้า-ออก กรณีลาไม่เต็มวัน (Partial Leave เช่น ครึ่งวัน/รายชั่วโมง)
        if is_partial and hrs is not None:
            if is_unpaid:
                # กฎลาไม่รับค่าจ้าง (Unpaid Partial Leave):
                # ห้ามฝังเวลาเข้า 07:30 หรือเวลาออก 16:30 อัตโนมัติ (ต้องไม่ได้ชั่วโมงทำงานในช่วงที่ลาไม่รับค่าจ้างทุกเคส และรอใบแจ้งเวลาทำงานหากสแกนไม่ครบ)
                # หากเวอร์ชันก่อนหน้าเคยฝังเวลาผิด (เช่น 16:30 หรือ 07:30) โดยไม่มีสแกนจริงรองรับและไม่มีใบแจ้งฯ ให้คืนค่าสูตรเดิมของคอลัมน์
                cell_m_cur = ws[f"{checkout_col}{row}"].value
                if ('มีใบแจ้งฯ' not in cell_g_val
                        and (rec['emp_id'], rec['date'], 'M') not in att_slip_keys
                        and not str(cell_m_cur or '').strip().startswith('=')
                        and is_valid_time(cell_m_cur)
                        and (not h_out or (_is_cell_matching_time(cell_m_cur, time(16, 30)) and (e_max is None or e_max < 16.0)))):
                    pat_out = _find_existing_col_formula_pattern(ws, checkout_col, start_row)
                    if pat_out:
                        cell_updates[f"{checkout_col}{row}"] = pat_out.format(row=row)
                        mod_actions.append(
                            f"คืนค่าสูตรเวลาออก {checkout_col}{row} (ลาไม่รับค่าจ้างไม่ฝังเวลา {format_time_val(cell_m_cur)} รอใบแจ้งฯ)"
                        )
                        target_cells_list.append(f"{checkout_col}{row}")

                cell_l_cur = ws[f"{checkin_col}{row}"].value
                if ('มีใบแจ้งฯ' not in cell_g_val
                        and (rec['emp_id'], rec['date'], 'L') not in att_slip_keys
                        and not str(cell_l_cur or '').strip().startswith('=')
                        and is_valid_time(cell_l_cur)
                        and (not h_in or (_is_cell_matching_time(cell_l_cur, time(7, 30)) and (e_min is None or e_min > 7.5)))):
                    pat_in = _find_existing_col_formula_pattern(ws, checkin_col, start_row)
                    if pat_in:
                        cell_updates[f"{checkin_col}{row}"] = pat_in.format(row=row)
                        mod_actions.append(
                            f"คืนค่าสูตรเวลาเข้า {checkin_col}{row} (ลาไม่รับค่าจ้างไม่ฝังเวลา {format_time_val(cell_l_cur)} รอใบแจ้งฯ)"
                        )
                        target_cells_list.append(f"{checkin_col}{row}")
            else:
                # แยกแยะว่าเป็นการลาช่วงบ่าย (ปรับเวลาออก 16:30) หรือ ลาช่วงเช้า (ปรับเวลาเข้า 07:30)
                is_afternoon_leave = is_partial_leave_afternoon(
                    hrs, e_min, e_max, start_time_raw=rec.get('start_time_raw', '')
                )

                if is_afternoon_leave:
                    # ถ้าลาครึ่งวันบ่าย: ไม่ใส่สถานะช่อง Q และไม่แตะต้องช่อง L (ปล่อยตามเวลาสแกนเช้าจริง/สูตรเดิม) แต่จะปรับช่อง M ให้เลิก 16:30
                    cell_m_cur = ws[f"{checkout_col}{row}"].value
                    if not _is_cell_matching_time(cell_m_cur, time(16, 30)):
                        cell_updates[f"{checkout_col}{row}"] = time(16, 30)
                        mod_actions.append(f"ปรับเวลาออก (ลาบ่าย) {checkout_col}{row} ➔ 16:30")
                        target_cells_list.append(f"{checkout_col}{row}")
                    # หากช่องเข้างานเคยถูกฝังเวลาผิดโดยไม่มีสแกนเข้าและไม่มีใบแจ้งฯ ให้คืนค่าสูตร
                    cell_l_cur = ws[f"{checkin_col}{row}"].value
                    if (not h_in and 'มีใบแจ้งฯ' not in cell_g_val
                            and (rec['emp_id'], rec['date'], 'L') not in att_slip_keys
                            and not str(cell_l_cur or '').strip().startswith('=')
                            and is_valid_time(cell_l_cur)):
                        pat_in = _find_existing_col_formula_pattern(ws, checkin_col, start_row)
                        if pat_in:
                            cell_updates[f"{checkin_col}{row}"] = pat_in.format(row=row)
                            mod_actions.append(f"คืนค่าสูตรเวลาเข้า {checkin_col}{row} (เดิม {format_time_val(cell_l_cur)})")
                            target_cells_list.append(f"{checkin_col}{row}")
                else:
                    # ถ้าลาเช้า บ่ายมาทำ: แก้เวลาเข้า เป็น 7:30 ไม่แตะต้องขาออก (ให้ใช้เวลาตามจริงในชีท) และไม่ลงสถานะช่อง Q
                    cell_l_cur = ws[f"{checkin_col}{row}"].value
                    if not _is_cell_matching_time(cell_l_cur, time(7, 30)):
                        cell_updates[f"{checkin_col}{row}"] = time(7, 30)
                        mod_actions.append(f"ปรับเวลาเข้า (ลาเช้า) {checkin_col}{row} ➔ 7:30")
                        target_cells_list.append(f"{checkin_col}{row}")
                    # หากช่องเลิกงานเคยถูกฝังเป็น 16:30 ผิดพลาด (เช่น เคส 5403 ที่มีสแกนเช้าเวลาเดียว) โดยไม่มีสแกนออกและไม่มีใบแจ้งฯ ให้คืนค่าสูตร
                    cell_m_cur = ws[f"{checkout_col}{row}"].value
                    if (not h_out and 'มีใบแจ้งฯ' not in cell_g_val
                            and (rec['emp_id'], rec['date'], 'M') not in att_slip_keys
                            and not str(cell_m_cur or '').strip().startswith('=')
                            and is_valid_time(cell_m_cur)):
                        pat_out = _find_existing_col_formula_pattern(ws, checkout_col, start_row)
                        if pat_out:
                            cell_updates[f"{checkout_col}{row}"] = pat_out.format(row=row)
                            mod_actions.append(f"คืนค่าสูตรเวลาออก {checkout_col}{row} (เดิมตั้งผิดเป็น {format_time_val(cell_m_cur)})")
                            target_cells_list.append(f"{checkout_col}{row}")

        # หากมีข้อมูลเป้าหมายครบถ้วนอยู่แล้วทุกช่อง ให้ถือว่าข้าม
        if not cell_updates:
            counts['skip_dup'] += 1
            counts['leave_skips'] += 1
            evaluated_items.append({
                'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'วันลา',
                'leave_type': clean_name, 'status': 'ℹ️ ข้าม: มีข้อมูลเดิมอยู่แล้ว', 'status_type': 'skip_dup',
                'scans': scans_str, 'target_cells': f"{leave_type_col}{row}", 'action': f"ข้าม: ช่อง {leave_type_col}{row} มี '{display_leave}' และเวลาตรงอยู่แล้ว",
                'detail': f"ข้อมูลเดิมในช่อง: {cell_g_val}", 'row': row, 'cell_updates': {},
                'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "วันลา", "status": "ℹ️ ข้าม: ข้อมูลเดิมซ้ำ", "scans": scans_str, "detail": f"มีข้อมูล '{display_leave}' ครบถ้วนแล้ว"}
            })
            continue

        for _c, _v in cell_updates.items():
            pending_cell_updates[(sheet_name, _c)] = _v

        counts['update'] += 1
        counts['leave_updates'] += 1
        action_str = " | ".join(mod_actions)
        leave_kind_label = 'ลาไม่เต็มวัน (ไม่รับค่าจ้าง-ไม่ฝังเวลา)' if (is_partial and is_unpaid) else ('ลาไม่เต็มวัน' if is_partial else 'ลาเต็มวัน')
        evaluated_items.append({
            'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
            'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'วันลา',
            'leave_type': clean_name, 'status': '✅ จะอัปเดต', 'status_type': 'update',
            'scans': scans_str, 'target_cells': ", ".join(target_cells_list), 'action': action_str,
            'detail': f"{leave_kind_label} ({clean_name})" + (f" [{m_msg}]" if m_msg else ""),
            'row': row, 'cell_updates': cell_updates,
            'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "วันลา", "status": "✅ อัปเดตสำเร็จ", "scans": scans_str, "detail": action_str}
        })

    # 2. ประเมินใบแจ้งการมาทำงาน
    for rec in attendance_records:
        sheet_name = sheet_date_map.get(rec['date'])
        if not sheet_name:
            continue
        ws = wb[sheet_name]
        attend_type = 'เช้า (07:30)' if rec['target_col'] == 'L' else 'เย็น (ปัดเศษ 30 นาที)'

        row, s_name, m_type, m_msg = find_emp_row(sheet_name, rec['emp_id'], rec['emp_raw'])

        if m_type == 'not_found':
            counts['not_found'] += 1
            counts['attend_skips'] += 1
            evaluated_items.append({
                'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                'input_name': rec['emp_raw'], 'sheet_name': '-', 'type': 'แจ้งเวลา',
                'attend_type': attend_type, 'status': '⚠️ ไม่พบพนักงานในชีท', 'status_type': 'not_found',
                'scans': '-', 'target_cells': '-', 'action': 'ข้าม: ไม่พบรหัสและชื่อพนักงานในชีทนี้',
                'detail': m_msg, 'row': None, 'cell_updates': {},
                'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": "-", "type": "แจ้งเวลา", "status": "⚠️ ไม่พบพนักงานในชีท", "scans": "-", "detail": m_msg}
            })
            continue


        if (rec['emp_id'], rec['date']) in full_day_leaves:
            l_rec = full_day_leaves[(rec['emp_id'], rec['date'])]
            l_cln = clean_leave_text(l_rec['leave_type_raw'])
            counts['conflict'] += 1
            counts['attend_skips'] += 1
            evaluated_items.append({
                'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'แจ้งเวลา',
                'attend_type': attend_type, 'status': '⚡ ข้อมูลขัดแย้ง: ลาชนแจ้งเวลา', 'status_type': 'conflict',
                'scans': '-', 'target_cells': '-', 'action': f"ข้าม: พบวันลาเต็มวัน '{l_cln}' ในวันเดียวกัน ยึดวันลาเป็นหลัก",
                'detail': f"ชนกับวันลาเต็มวัน '{l_cln}'", 'row': row, 'cell_updates': {},
                'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "แจ้งเวลา", "status": "⚡ ข้อมูลขัดแย้ง: ลาชนแจ้งเวลา", "scans": "-", "detail": f"พบวันลาเต็มวัน '{l_cln}' ชนกับใบแจ้งเวลาในวันเดียวกัน ยึดวันลาเป็นหลัก"}
            })
            continue

        target_col = rec['target_col']
        target_time_obj = rec['target_time']
        actual_target_col = checkin_col if target_col == 'L' else checkout_col

        scan_val = get_effective_scan(sheet_name, row, ws)
        h_in, h_out, scans_list, e_min, e_max = check_fingerprint_scans(scan_val)
        scans_str = ", ".join(scans_list) if scans_list else "-"

        has_morning_scan = any(
            (td is not None and AFTER_MIDNIGHT_CHECKOUT_CUTOFF < td < 12.0)
            for td in (to_decimal_hours(s) for s in scans_list)
        ) if scans_list else (e_min is not None and AFTER_MIDNIGHT_CHECKOUT_CUTOFF < e_min < 12.0)
        has_evening_scan = any(
            (td is not None and (td >= 16.5 or is_after_midnight_checkout(td)))
            for td in (to_decimal_hours(s) for s in scans_list)
        ) if scans_list else (e_max is not None and e_max >= 16.5)

        effective_g_val = str(
            pending_cell_updates.get((sheet_name, f"{leave_type_col}{row}"), ws[f"{leave_type_col}{row}"].value) or ''
        ).strip()
        has_partial_unpaid = (
            (rec['emp_id'], rec['date']) in partial_unpaid_leaves
            or is_partial_unpaid_leave_text(effective_g_val)
        )
        if has_partial_unpaid:
            orig_dec = to_decimal_hours(rec.get('orig_time'))
            if target_col == 'M' and orig_dec is not None:
                if has_evening_scan and not has_morning_scan and 12.0 <= orig_dec < 16.0:
                    # ลาเช้าไม่รับค่าจ้างแล้วมาทำงานช่วงบ่าย (เช่น แจ้งเข้า 13:00 และมีสแกนออกเย็นแล้ว) -> ลงช่อง Check-in ตามเวลาจริงปัดขึ้น 30 นาที
                    target_col = 'L'
                    actual_target_col = checkin_col
                    target_time_obj = calculate_checkin_time_ceiling(orig_dec)
                    attend_type = 'เข้างาน (ลาไม่รับค่าจ้าง)'
                elif 11.5 < orig_dec < 16.5:
                    # ลาบ่ายไม่รับค่าจ้างและยื่นใบแจ้งเวลาออกช่วงเที่ยง/บ่าย (เช่น 12:00) -> ห้ามปัดขึ้นเป็น 16:30 ให้ปัดลง 30 นาทีตามจริง
                    target_time_obj = calculate_holiday_checkout_time(orig_dec)
                    attend_type = 'ออกงาน (ลาไม่รับค่าจ้าง)'
            elif target_col == 'L' and orig_dec is not None and orig_dec > 7.5:
                # ลาเช้าไม่รับค่าจ้างและยื่นใบแจ้งเวลาเข้าสาย/หลังลา (เช่น 09:30 หรือ 07:33) -> ห้ามลดเป็น 07:30 ให้ปัดขึ้น 30 นาทีตามสูตร Time-In
                target_time_obj = calculate_checkin_time_ceiling(orig_dec)
                attend_type = 'เข้างาน (ลาไม่รับค่าจ้าง)'

        # 1. ข้ามกรณีมีสแกนครบทั้งเช้า (< 12:00) และเย็น (>= 16:30) จริงแล้ว
        if has_morning_scan and has_evening_scan:
            counts['skip_scan'] += 1
            counts['attend_skips'] += 1
            evaluated_items.append({
                'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'แจ้งเวลา',
                'attend_type': attend_type, 'status': '⚠️ ข้าม: สแกนนิ้วครบแล้ว', 'status_type': 'skip_scan',
                'scans': scans_str, 'target_cells': f"{actual_target_col}{row}", 'action': f"ข้าม: มีสแกนนิ้วครบทั้งเข้า-ออก ({scans_str}) อาจกรอกแจ้งผิดวัน",
                'detail': "มีสแกนครบทั้งเข้าและออก", 'row': row, 'cell_updates': {},
                'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "แจ้งเวลา", "status": "⚠️ ข้าม: สแกนนิ้วครบแล้ว", "scans": scans_str, "detail": f"สแกนนิ้วครบทั้งเข้า-ออกแล้ว ({scans_str}) อาจกรอกแจ้งผิดวัน"}
            })
            continue

        # 2. ข้ามกรณีใบแจ้งเข้าเช้า (ช่อง L เช่น 07:30) แต่มีสแกนเข้างานช่วงเช้า (< 12:00) แล้วจริง
        if target_col == 'L' and has_morning_scan:
            counts['skip_scan'] += 1
            counts['attend_skips'] += 1
            evaluated_items.append({
                'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'แจ้งเวลา',
                'attend_type': attend_type, 'status': 'ℹ️ ข้าม: มีสแกนเข้าอยู่แล้ว', 'status_type': 'skip_scan',
                'scans': scans_str, 'target_cells': f"{actual_target_col}{row}", 'action': f"ข้าม: มีสแกนเข้างานช่วงเช้าแล้ว ({scans_str}) ไม่ต้องใช้ใบแจ้งฯ",
                'detail': "พบสแกนเข้างานเช้า", 'row': row, 'cell_updates': {},
                'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "แจ้งเวลา", "status": "ℹ️ ข้าม: มีสแกนเข้าอยู่แล้ว", "scans": scans_str, "detail": f"พบสแกนเข้างาน {scans_str} อยู่แล้ว ไม่จำเป็นต้องใช้ใบแจ้งเวลา"}
            })
            continue

        # 3. ข้ามกรณีใบแจ้งออกเย็น (ช่อง M เช่น 16:30/17:00) แต่มีสแกนออกงานเย็น (>= 16:30) แล้วจริง
        if target_col == 'M' and has_evening_scan:
            counts['skip_scan'] += 1
            counts['attend_skips'] += 1
            evaluated_items.append({
                'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'แจ้งเวลา',
                'attend_type': attend_type, 'status': 'ℹ️ ข้าม: มีสแกนออกอยู่แล้ว', 'status_type': 'skip_scan',
                'scans': scans_str, 'target_cells': f"{actual_target_col}{row}", 'action': f"ข้าม: มีสแกนออกงานแล้ว ({scans_str}) ไม่ต้องใช้ใบแจ้งฯ",
                'detail': "พบสแกนออกงานเย็น >= 16:30", 'row': row, 'cell_updates': {},
                'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "แจ้งเวลา", "status": "ℹ️ ข้าม: มีสแกนออกอยู่แล้ว", "scans": scans_str, "detail": f"พบสแกนออกงาน {scans_str} อยู่แล้ว ไม่จำเป็นต้องใช้ใบแจ้งเวลา"}
            })
            continue

        time_cell_val = pending_cell_updates.get((sheet_name, f"{actual_target_col}{row}"), ws[f"{actual_target_col}{row}"].value)
        targ_dec = target_time_obj.hour + target_time_obj.minute / 60.0
        is_exact_time = _is_cell_matching_time(time_cell_val, target_time_obj)
        formula_fixes = _adapt_overnight_row_formulas(ws, row, checkin_col, checkout_col) if (
            target_col == 'M' and is_after_midnight_checkout(targ_dec)
        ) else {}

        if is_exact_time and not formula_fixes:
            counts['skip_dup'] += 1
            counts['attend_skips'] += 1
            evaluated_items.append({
                'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
                'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'แจ้งเวลา',
                'attend_type': attend_type, 'status': 'ℹ️ ข้าม: เวลาตรงกันอยู่แล้ว', 'status_type': 'skip_dup',
                'scans': scans_str, 'target_cells': f"{actual_target_col}{row}", 'action': f"ข้าม: ช่อง {actual_target_col}{row} เป็นเวลา {target_time_obj.hour}:{target_time_obj.minute:02d} อยู่แล้ว",
                'detail': "เวลาเดิมตรงกับเป้าหมาย", 'row': row, 'cell_updates': {},
                'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "แจ้งเวลา", "status": "ℹ️ ข้าม: เวลาตรงกันอยู่แล้ว", "scans": scans_str, "detail": f"เวลาในช่อง {actual_target_col} ตรงกับ {target_time_obj.hour}:{target_time_obj.minute:02d} อยู่แล้ว"}
            })
            continue

        time_label = f"{target_time_obj.hour}:{target_time_obj.minute:02d}"
        mod_actions = []
        cell_updates = {}
        if not is_exact_time:
            mod_actions.append(f"บันทึกเวลาช่อง {actual_target_col}{row} ➔ {time_label} (แจ้งเดิม: {rec['orig_time']})")
            cell_updates[f"{actual_target_col}{row}"] = target_time_obj
        if formula_fixes:
            cell_updates.update(formula_fixes)
            mod_actions.append("ปรับสูตรคำนวณชั่วโมงข้ามเที่ยงคืน")

        cell_g_val = effective_g_val
        if "มีใบแจ้งฯ" not in cell_g_val:
            new_g = f"{cell_g_val} / มีใบแจ้งฯ" if (cell_g_val and cell_g_val != "None") else "มีใบแจ้งฯ"
            mod_actions.append(f"เติมช่อง {leave_type_col}{row} ➔ '{new_g}'")
            cell_updates[f"{leave_type_col}{row}"] = new_g

        for _c, _v in cell_updates.items():
            pending_cell_updates[(sheet_name, _c)] = _v

        counts['update'] += 1
        counts['attend_updates'] += 1
        action_str = " | ".join(mod_actions)
        evaluated_items.append({
            'sheet': sheet_name, 'date': rec['date'], 'emp_id': rec['emp_id'],
            'input_name': rec['emp_raw'], 'sheet_name': s_name, 'type': 'แจ้งเวลา',
            'attend_type': attend_type, 'status': '✅ จะอัปเดต', 'status_type': 'update',
            'scans': scans_str, 'target_cells': f"{actual_target_col}{row}, {leave_type_col}{row}",
            'action': action_str, 'detail': f"แจ้งเวลา {rec['orig_time']} ➔ {time_label}" + (f" [{m_msg}]" if m_msg else ""),
            'row': row, 'cell_updates': cell_updates,
            'audit_entry': {"sheet": sheet_name, "emp_id": rec['emp_id'], "input_name": rec['emp_raw'], "sheet_name": s_name, "type": "แจ้งเวลา", "status": "✅ อัปเดตสำเร็จ", "scans": scans_str, "detail": action_str}
        })

    # 3. ตรวจสอบและแก้ไขเวลาออกในวันหยุด/วันอาทิตย์ (Holiday / Sunday Work Checkout Fix)
    # สำหรับคนที่มาทำงานวันหยุด แล้วสแกนออกช่วง 12:00 - 16:00 น. ซึ่งสูตร Excel เดิมจะเด้งเป็น "ไม่ได้แสกน"
    assigned_checkouts = {(it['sheet'], coord) for it in evaluated_items for coord in it.get('cell_updates', {}).keys()}
    counts['holiday_updates'] = 0

    for dt, sheet_name in sheet_date_map.items():
        ws = wb[sheet_name]
        is_holiday, holiday_name = is_company_holiday(dt, ws, leave_code_col=leave_code_col)
        is_sunday = (dt.weekday() == 6)
        if not (is_holiday or is_sunday):
            continue

        day_label = holiday_name if is_holiday else "วันอาทิตย์"
        emp_map = sheet_emp_id_map.get(sheet_name, {})

        for eid, (row, raw_name) in emp_map.items():
            checkout_coord = f"{checkout_col}{row}"
            if (sheet_name, checkout_coord) in assigned_checkouts:
                continue
            if (eid, dt) in full_day_leaves:
                continue

            scan_val = get_effective_scan(sheet_name, row, ws)
            has_in, has_out, scans_list, earliest_dec, latest_dec = check_fingerprint_scans(scan_val)

            # ต้องมีสแกนออกช่วงบ่ายระหว่าง 12:00 ถึงก่อน 16:00 น.
            if has_out and latest_dec is not None and 12.0 <= latest_dec < 16.0:
                target_checkout = calculate_holiday_checkout_time(latest_dec)
                if not target_checkout:
                    continue

                curr_val = ws[checkout_coord].value
                curr_dec = to_decimal_hours(curr_val)
                target_dec = target_checkout.hour + target_checkout.minute / 60.0

                # หากในเซลล์เป็นเวลานี้อยู่แล้ว ไม่ต้องอัปเดตซ้ำ
                if curr_dec is not None and abs(curr_dec - target_dec) < 0.01:
                    continue

                time_label = f"{target_checkout.hour}:{target_checkout.minute:02d}"
                scans_str = ", ".join(scans_list) if scans_list else "-"
                action_str = f"บันทึกเวลาออกวันหยุดช่อง {checkout_coord} ➔ {time_label} (สแกน {scans_str}) แก้ปัญหา 'ไม่ได้แสกน'"

                cell_updates = {checkout_coord: target_checkout}
                assigned_checkouts.add((sheet_name, checkout_coord))

                counts['update'] += 1
                counts['holiday_updates'] += 1

                evaluated_items.append({
                    'sheet': sheet_name, 'date': dt, 'emp_id': eid,
                    'input_name': raw_name, 'sheet_name': raw_name, 'type': 'วันหยุด/พิเศษ',
                    'status': '✅ จะอัปเดต', 'status_type': 'update',
                    'scans': scans_str, 'target_cells': checkout_coord,
                    'action': action_str, 'detail': f"ทำงาน{day_label} สแกนออก {scans_str} ➔ ปรับเวลาออก {time_label}",
                    'row': row, 'cell_updates': cell_updates,
                    'audit_entry': {
                        "sheet": sheet_name, "emp_id": eid, "input_name": raw_name,
                        "sheet_name": raw_name, "type": "วันหยุด/พิเศษ",
                        "status": "✅ อัปเดตเวลาออกวันหยุด", "scans": scans_str,
                        "detail": action_str
                    }
                })

    # 4. ตรวจสอบและฝังเวลาเลิกงานดึกหลังเที่ยงคืนถึง 04:00 น. (Overnight / Cross-Day Checkout Fix)
    # - หากเวลา 00:00 - 04:00 น. ไปอยู่ในตารางของวันถัดไป (D+1) ให้ดึงกลับมาต่อท้ายวันเดิม (D) และล้างออกจาก D+1
    # - พร้อมฝังเวลาออกปัดเศษ 30 นาที (เช่น 01:00) ลงช่อง Check-Out และปรับสูตรคำนวณชั่วโมงข้ามคืน
    counts['overnight_updates'] = 0

    for dt, sheet_name in sorted(sheet_date_map.items()):
        ws = wb[sheet_name]
        emp_map = sheet_emp_id_map.get(sheet_name, {})

        for eid, (row, raw_name) in emp_map.items():
            key = (sheet_name, row)
            scan_coord = f"{scan_col}{row}"
            checkout_coord = f"{checkout_col}{row}"

            orig_scan_val = ws[scan_coord].value
            orig_toks_str = " ".join(_extract_scan_tokens(orig_scan_val))
            effective_scan_val = get_effective_scan(sheet_name, row, ws)
            scan_changed = (key in effective_scans) and ((effective_scans[key] or "") != orig_toks_str)

            has_in, has_out, scans_list, earliest_dec, latest_dec = check_fingerprint_scans(effective_scan_val)
            is_overnight_checkout = (
                has_out and latest_dec is not None
                and 24.0 <= latest_dec <= (24.0 + AFTER_MIDNIGHT_CHECKOUT_CUTOFF)
            )
            scans_str = ", ".join(scans_list) if scans_list else "-"

            if is_overnight_checkout:
                cell_updates = {}
                mod_parts = []
                detail_parts = []

                if scan_changed:
                    new_scan_str = effective_scans[key]
                    cell_updates[scan_coord] = new_scan_str
                    if key in moved_in_info:
                        m_in = moved_in_info[key]
                        moved_str = ", ".join(m_in['moved_tokens'])
                        mod_parts.append(
                            f"ดึงสแกนหลังเที่ยงคืน ({moved_str}) จากชีท {m_in['from_sheet']} มาลง {scan_coord} ➔ '{new_scan_str}'"
                        )
                        detail_parts.append(f"ย้าย {moved_str} จาก {m_in['from_sheet']}")
                    if key in moved_out_info:
                        m_out = moved_out_info[key]
                        moved_out_str = ", ".join(m_out['moved_tokens'])
                        mod_parts.append(f"ย้ายสแกนต้นวัน ({moved_out_str}) ไปชีท {m_out['to_sheet']}")

                if ((sheet_name, checkout_coord) not in assigned_checkouts) and ((eid, dt) not in full_day_leaves):
                    target_checkout = calculate_holiday_checkout_time(latest_dec)
                    if target_checkout:
                        curr_val = ws[checkout_coord].value
                        formula_fixes = _adapt_overnight_row_formulas(ws, row, checkin_col, checkout_col)
                        time_label = f"{target_checkout.hour:02d}:{target_checkout.minute:02d}"

                        if not _is_cell_matching_time(curr_val, target_checkout):
                            cell_updates[checkout_coord] = target_checkout
                            mod_parts.append(
                                f"บันทึกเวลาเลิกงานหลังเที่ยงคืนช่อง {checkout_coord} ➔ {time_label} (สแกน {scans_str})"
                            )
                        if formula_fixes:
                            cell_updates.update(formula_fixes)
                            mod_parts.append("ปรับสูตรคำนวณชั่วโมงข้ามเที่ยงคืน")
                        detail_parts.append(f"ฝังเวลาออก {time_label}")
                        if cell_updates:
                            assigned_checkouts.add((sheet_name, checkout_coord))

                if not cell_updates:
                    continue

                action_str = " | ".join(mod_parts)
                detail_str = f"สแกนเลิกงานหลังเที่ยงคืน {scans_str} ➔ " + (
                    " & ".join(detail_parts) if detail_parts else f"อัปเดต {scan_coord}"
                )
                counts['update'] += 1
                counts['overnight_updates'] += 1

                evaluated_items.append({
                    'sheet': sheet_name, 'date': dt, 'emp_id': eid,
                    'input_name': raw_name, 'sheet_name': raw_name, 'type': 'เลิกดึก/ข้ามวัน',
                    'status': '✅ จะอัปเดต', 'status_type': 'update',
                    'scans': scans_str, 'target_cells': ", ".join(cell_updates.keys()),
                    'action': action_str, 'detail': detail_str,
                    'row': row, 'cell_updates': cell_updates,
                    'audit_entry': {
                        "sheet": sheet_name, "emp_id": eid, "input_name": raw_name,
                        "sheet_name": raw_name, "type": "เลิกดึก/ข้ามวัน",
                        "status": "✅ อัปเดตเวลาออกหลังเที่ยงคืน", "scans": scans_str,
                        "detail": action_str
                    }
                })
            elif scan_changed and key in moved_out_info:
                new_scan_str = effective_scans[key]
                m_out = moved_out_info[key]
                moved_str = ", ".join(m_out['moved_tokens'])
                if new_scan_str:
                    action_str = (
                        f"ย้ายสแกนหลังเที่ยงคืน ({moved_str}) ไปชีท {m_out['to_sheet']} ➔ คงเหลือ {scan_coord} เป็น '{new_scan_str}'"
                    )
                    detail_str = f"ย้าย {moved_str} กลับ {m_out['to_sheet']} ➔ คงเหลือ {new_scan_str}"
                else:
                    action_str = (
                        f"ย้ายสแกนหลังเที่ยงคืน ({moved_str}) ไปชีท {m_out['to_sheet']} ➔ ล้างช่อง {scan_coord}"
                    )
                    detail_str = f"ย้าย {moved_str} กลับ {m_out['to_sheet']} (ไม่มีสแกนอื่นในวัน {sheet_name})"

                counts['update'] += 1
                counts['overnight_updates'] += 1
                evaluated_items.append({
                    'sheet': sheet_name, 'date': dt, 'emp_id': eid,
                    'input_name': raw_name, 'sheet_name': raw_name, 'type': 'เลิกดึก/ข้ามวัน',
                    'status': '✅ จะอัปเดต', 'status_type': 'update',
                    'scans': scans_str, 'target_cells': scan_coord,
                    'action': action_str, 'detail': detail_str,
                    'row': row, 'cell_updates': {scan_coord: new_scan_str},
                    'audit_entry': {
                        "sheet": sheet_name, "emp_id": eid, "input_name": raw_name,
                        "sheet_name": raw_name, "type": "เลิกดึก/ข้ามวัน",
                        "status": "✅ ย้ายเวลาหลังเที่ยงคืนข้ามวัน", "scans": scans_str,
                        "detail": action_str
                    }
                })

    target_dates = set(sheet_date_map.keys())
    d_min = min(target_dates) if target_dates else date.today()
    d_max = max(target_dates) if target_dates else date.today()

    summary = {
        'total_items': len(evaluated_items),
        'updates_count': counts['update'],
        'skips_count': len(evaluated_items) - counts['update'],
        'leave_updates': counts['leave_updates'],
        'leave_skips': counts['leave_skips'],
        'attend_updates': counts['attend_updates'],
        'attend_skips': counts['attend_skips'],
        'holiday_updates': counts.get('holiday_updates', 0),
        'overnight_updates': counts.get('overnight_updates', 0),
        'skip_scan_count': counts['skip_scan'],
        'skip_dup_count': counts['skip_dup'],
        'conflict_count': counts['conflict'],
        'mismatch_count': counts['mismatch'],
        'not_found_count': counts['not_found'],
        'sheets_count': len(sheet_date_map),
        'total_employees': len(all_employees),
        'date_range': f"{d_min.strftime('%d/%m/%Y')} ถึง {d_max.strftime('%d/%m/%Y')}"
    }

    return summary, evaluated_items


def simulate_all_changes(main_filepath, approval_filepath=None, attendance_filepath=None, col_config=None, log_callback=None, progress_callback=None):
    """
    จำลองการประมวลผลจริงทั้งหมดโดยไม่แก้ไขไฟล์หลัก (Dry-run Simulation)
    คืนค่า (summary, preview_items) ผ่าน evaluate_all_records ร่วมกับระบบประมวลผลจริง
    """
    log_callback = log_callback or (lambda msg: None)
    progress_callback = progress_callback or (lambda p: None)

    cfg = resolve_workbook_columns(main_filepath, col_config)
    progress_callback(10)
    log_callback("เริ่มต้นจำลองการประมวลผล (Pre-Check Preview)...")

    wb = openpyxl.load_workbook(main_filepath, data_only=True)
    sheet_date_map = map_workbook_sheets(wb)
    if not sheet_date_map:
        wb.close()
        raise ValueError("ไม่พบชีทวันที่ในไฟล์ STAFF TIME")

    progress_callback(35)
    log_callback(f"พบชีทรายวัน {len(sheet_date_map)} ชีทในไฟล์ STAFF TIME")

    target_dates = set(sheet_date_map.keys())
    leave_records = []
    if approval_filepath and os.path.exists(approval_filepath):
        df_appr = read_excel_safely(approval_filepath)
        leave_records = parse_approval_records(df_appr, target_dates, log_callback)

    attendance_records = []
    if attendance_filepath and os.path.exists(attendance_filepath):
        df_att = read_excel_safely(attendance_filepath)
        attendance_records = parse_attendance_records(df_att, target_dates, log_callback)

    progress_callback(65)
    log_callback("⚙️ กำลังประเมินเงื่อนไข Safeguard และจับคู่ชื่อ-รหัสพนักงาน...")
    summary, items = evaluate_all_records(wb, sheet_date_map, leave_records, attendance_records, cfg)
    wb.close()

    progress_callback(95)
    log_callback(f"✅ จำลองเสร็จสิ้น: พบทั้งหมด {len(items)} รายการ (จะอัปเดต {summary['updates_count']} / ข้าม {summary['skips_count']})")
    return summary, items


def get_project_analytics(main_filepath, approval_filepath=None, attendance_filepath=None, col_config=None):
    """
    สรุปสถิติภาพรวมประจำงวดของโครงการ ทั้งวันลา การแจ้งเวลา และความถูกต้อง
    อ่าน leave_type และ attend_type ตรงจากผลการจำลอง ปราศจากบั๊กตัดข้อความ
    """
    summary, items = simulate_all_changes(main_filepath, approval_filepath, attendance_filepath, col_config)
    
    leave_types_count = {}
    attend_types_count = {'เช้า (07:30)': 0, 'เย็น (ปัดเศษ 30 นาที)': 0}
    
    for item in items:
        if item['type'] == 'วันลา':
            l_type = item.get('leave_type') or 'ไม่ระบุประเภท'
            leave_types_count[l_type] = leave_types_count.get(l_type, 0) + 1
        elif item['type'] == 'แจ้งเวลา':
            a_type = item.get('attend_type') or 'เช้า (07:30)'
            attend_types_count[a_type] = attend_types_count.get(a_type, 0) + 1
            
    return {
        'summary': summary,
        'leave_breakdown': leave_types_count,
        'attend_breakdown': attend_types_count,
        'total_items': len(items)
    }


def get_employee_details(emp_query, main_filepath, approval_filepath=None, attendance_filepath=None, col_config=None):
    """
    ค้นหาข้อมูลรายบุคคลสำหรับหน้าจอ Employee Quick Inspector:
    ดึงข้อมูลประวัติในชีท STAFF TIME ทุกวัน, รายการลาที่ได้รับอนุมัติ, และใบแจ้งเวลา
    """
    cfg = resolve_workbook_columns(main_filepath, col_config)
    emp_id_col = cfg.get('emp_id_col', 'A').upper().strip() or 'A'
    emp_name_col = cfg.get('emp_name_col', 'B').upper().strip() or 'B'
    scan_col = cfg.get('scan_col', 'E').upper().strip() or 'E'
    leave_type_col = cfg.get('leave_type_col', 'G').upper().strip() or 'G'
    checkin_col = cfg.get('checkin_col', 'L').upper().strip() or 'L'
    checkout_col = cfg.get('checkout_col', 'M').upper().strip() or 'M'
    leave_code_col = cfg.get('leave_code_col', 'Q').upper().strip() or 'Q'
    try:
        start_row = int(cfg.get('start_row', 2))
    except Exception:
        start_row = 2

    query_str = str(emp_query).strip()
    query_id = extract_emp_id(query_str)
    query_name_clean = clean_thai_name(query_str)

    wb = openpyxl.load_workbook(main_filepath, data_only=True)
    sheet_date_map = map_workbook_sheets(wb)
    target_dates = set(sheet_date_map.keys())

    matched_id = None
    matched_name = None

    sorted_dates = sorted(sheet_date_map.keys())
    for dt in sorted_dates:
        sheet_name = sheet_date_map[dt]
        ws = wb[sheet_name]
        for r in range(start_row, ws.max_row + 1):
            val_id = ws[f"{emp_id_col}{r}"].value
            val_name = ws[f"{emp_name_col}{r}"].value
            eid = extract_emp_id(val_id) if val_id is not None else ""
            raw_n = str(val_name).strip() if val_name is not None and str(val_name) != 'nan' else ""
            
            is_match = False
            if query_id and eid and query_id == eid:
                is_match = True
            elif query_str and raw_n and (query_str.lower() in raw_n.lower() or (query_name_clean and query_name_clean.lower() in raw_n.lower())):
                is_match = True

            if is_match:
                matched_id = eid
                matched_name = raw_n
                break
        if matched_id:
            break

    if not matched_id and not matched_name:
        wb.close()
        return None

    daily_records = []
    scans_total_days = 0
    leave_total_days = 0

    for dt in sorted_dates:
        sheet_name = sheet_date_map[dt]
        ws = wb[sheet_name]
        row_found = None
        
        for r in range(start_row, ws.max_row + 1):
            val_id = ws[f"{emp_id_col}{r}"].value
            val_name = ws[f"{emp_name_col}{r}"].value
            eid = extract_emp_id(val_id) if val_id is not None else ""
            raw_n = str(val_name).strip() if val_name is not None and str(val_name) != 'nan' else ""
            if eid == matched_id:
                row_found = r
                break

        if row_found:
            scan_val = ws[f"{scan_col}{row_found}"].value
            h_in, h_out, scans_list, _, _ = check_fingerprint_scans(scan_val)
            scans_str = ", ".join(scans_list) if scans_list else "-"
            if h_in or h_out:
                scans_total_days += 1

            leave_val = str(ws[f"{leave_type_col}{row_found}"].value or '').strip()
            if leave_val and leave_val != "None":
                leave_total_days += 1
            code_val = str(ws[f"{leave_code_col}{row_found}"].value or '').strip()
            in_val = ws[f"{checkin_col}{row_found}"].value
            out_val = ws[f"{checkout_col}{row_found}"].value

            daily_records.append({
                'date': dt,
                'sheet': sheet_name,
                'row': row_found,
                'scans': scans_str,
                'has_in': h_in,
                'has_out': h_out,
                'leave': leave_val if leave_val != "None" else "-",
                'code': code_val if code_val != "None" else "-",
                'in_time': str(in_val) if in_val is not None else "-",
                'out_time': str(out_val) if out_val is not None else "-"
            })
        else:
            daily_records.append({
                'date': dt,
                'sheet': sheet_name,
                'row': None,
                'scans': "-",
                'has_in': False,
                'has_out': False,
                'leave': "-",
                'code': "-",
                'in_time': "-",
                'out_time': "-"
            })

    wb.close()

    appr_leaves = []
    if approval_filepath and os.path.exists(approval_filepath):
        df_appr = read_excel_safely(approval_filepath)
        all_l = parse_approval_records(df_appr, target_dates, lambda msg: None)
        for l in all_l:
            if l['emp_id'] == matched_id:
                appr_leaves.append(l)

    att_records = []
    if attendance_filepath and os.path.exists(attendance_filepath):
        df_att = read_excel_safely(attendance_filepath)
        all_att = parse_attendance_records(df_att, target_dates, lambda msg: None)
        for a in all_att:
            if a['emp_id'] == matched_id:
                att_records.append(a)

    return {
        'emp_id': matched_id,
        'emp_name': matched_name,
        'total_days_in_period': len(sorted_dates),
        'days_with_scans': scans_total_days,
        'days_with_leaves': leave_total_days,
        'approved_leaves_count': len(appr_leaves),
        'attendance_notifications_count': len(att_records),
        'daily_records': daily_records,
        'approved_leaves': appr_leaves,
        'attendance_records': att_records
    }


def process_all_files(main_filepath, approval_filepath=None, attendance_filepath=None, 
                      save_mode='overwrite', col_config=None, log_callback=None, progress_callback=None):
    """
    ประมวลผลไฟล์ STAFF TIME ด้วยการลาที่ได้รับการอนุมัติ และ/หรือ ใบแจ้งการมาทำงาน
    ใช้ evaluate_all_records รับประกันว่ารายการที่บันทึกลง Excel ตรงกับรายการที่ Preview 100%
    """
    log_callback = log_callback or print
    progress_callback = progress_callback or (lambda p: None)
    cfg = resolve_workbook_columns(main_filepath, col_config)

    progress_callback(5)
    log_callback("=" * 72)
    log_callback("ระบบบันทึกเวลาทำงานและประมวลผลการลาอัตโนมัติ (CNT STAFF TIME AUTOMATION)")
    log_callback("=" * 72)
    log_callback(f"ไฟล์รายงาน STAFF TIME: {os.path.basename(main_filepath)}")
    if approval_filepath:
        log_callback(f"ไฟล์การลาที่ได้รับอนุมัติ: {os.path.basename(approval_filepath)}")
    if attendance_filepath:
        log_callback(f"ไฟล์ใบแจ้งการมาทำงาน: {os.path.basename(attendance_filepath)}")

    is_xlsm = str(main_filepath).lower().endswith('.xlsm')
    orig_drawings = extract_workbook_drawings(main_filepath)
    wb = openpyxl.load_workbook(main_filepath, keep_vba=is_xlsm)
    sheet_date_map = map_workbook_sheets(wb)
    if not sheet_date_map:
        wb.close()
        raise ValueError("ไม่พบชีทวันที่ในไฟล์ STAFF TIME กรุณาตรวจสอบว่าเป็นไฟล์รายงานเวลาที่ถูกต้อง")

    target_dates = set(sheet_date_map.keys())
    d_min = min(target_dates); d_max = max(target_dates)
    log_callback(f"พบชีทรายวันทั้งหมด {len(sheet_date_map)} ชีท (ช่วง {d_min.strftime('%d/%m/%Y')} ถึง {d_max.strftime('%d/%m/%Y')})")

    leave_records = []
    if approval_filepath and os.path.exists(approval_filepath):
        df_appr = read_excel_safely(approval_filepath)
        leave_records = parse_approval_records(df_appr, target_dates, log_callback)
        log_callback(f"✅ คัดกรองข้อมูลวันลาที่ตรงกับรอบไฟล์ STAFF TIME ได้ {len(leave_records)} รายการ")

    attendance_records = []
    if attendance_filepath and os.path.exists(attendance_filepath):
        df_att = read_excel_safely(attendance_filepath)
        attendance_records = parse_attendance_records(df_att, target_dates, log_callback)
        log_callback(f"✅ คัดกรองข้อมูลแจ้งเวลาที่ตรงกับรอบไฟล์ STAFF TIME ได้ {len(attendance_records)} รายการ")

    progress_callback(30)
    summary, evaluated_items = evaluate_all_records(wb, sheet_date_map, leave_records, attendance_records, cfg)

    if not leave_records and not attendance_records and summary.get('updates_count', 0) == 0:
        wb.close()
        log_callback("\n⚠️ ไม่พบข้อมูลที่ตรงกับรอบวันที่ของไฟล์ STAFF TIME เลย กรุณาตรวจสอบวันที่ในไฟล์นำเข้า")
        return None, None, 0, 0

    audit_rows = []
    log_callback("\n⚙️ กำลังบันทึกข้อมูลลงในแต่ละชีท (พร้อม Double-Check ชื่อ-รหัส)...")

    for item in evaluated_items:
        ws = wb[item['sheet']] if item['sheet'] in wb.sheetnames else None
        if item['status_type'] == 'update' and ws:
            for coord, val in item.get('cell_updates', {}).items():
                cell = ws[coord]
                if isinstance(val, time):
                    set_cell_time(cell, val)
                else:
                    cell.value = val

        if item.get('action'):
            if item['status_type'] == 'update':
                log_callback(f"  ชีท {item['sheet']} | รหัส {item['emp_id']} ({item['sheet_name'] or item['input_name']}) -> {item['action']}")
            elif item['status_type'] in ['mismatch', 'conflict', 'skip_scan', 'not_found']:
                log_callback(f"  ⚠️ [{item['status']}] ชีท {item['sheet']} | รหัส {item['emp_id']} ({item['input_name']}): {item['action']}")

        if item.get('audit_entry'):
            audit_rows.append(item['audit_entry'])

    progress_callback(80)

    # จัดการฟอร์แมตเวลาให้ตรงกับต้นฉบับ 100% และตรวจสอบวันหยุดบริษัท (Clean-up Sweep)
    checkin_col = cfg.get('checkin_col', 'L').upper().strip() or 'L'
    checkout_col = cfg.get('checkout_col', 'M').upper().strip() or 'M'
    leave_type_col = cfg.get('leave_type_col', 'G').upper().strip() or 'G'
    leave_code_col = cfg.get('leave_code_col', 'Q').upper().strip() or 'Q'
    scan_col = cfg.get('scan_col', 'E').upper().strip() or 'E'
    start_row = int(cfg.get('start_row', 2))
    emp_name_col = cfg.get('emp_name_col', 'B').upper().strip() or 'B'
    for dt, sheet_name in sheet_date_map.items():
        ws = wb[sheet_name]
        is_holiday, holiday_name = is_company_holiday(dt, ws, leave_code_col=leave_code_col)
        is_sunday = (dt.weekday() == 6)
        is_holiday_or_sunday = is_holiday or is_sunday
        for r in range(start_row, ws.max_row + 1):
            for col_letter in [checkin_col, checkout_col]:
                c = ws[f"{col_letter}{r}"]
                if isinstance(c.value, str):
                    m = re.match(r'^(\d{1,2}):(\d{2})(?::\d{2})?$', c.value.strip())
                    if m:
                        set_cell_time(c, time(int(m.group(1)), int(m.group(2))))
                elif isinstance(c.value, (datetime, time)):
                    c.number_format = 'h:mm'
            # คืนค่าสูตรคำนวณในช่องสถานะวันลา หากเคยมีตัวย่อติดไปกับสูตร
            q_cell = ws[f"{leave_code_col}{r}"]
            q_val = str(q_cell.value or '').strip()
            if q_val.startswith('=') and '/' in q_val:
                q_cell.value = re.sub(r'/[ก-๙A-Za-z]+$', '', q_val)

            # ตรวจสอบวันหยุดบริษัทสำหรับทุกแถว:
            # - คนไม่มีสแกน บังคับ leave_code_col เป็น 'น' (ถ้าเป็นวันหยุดนักขัตฤกษ์) และช่อง leave_type_col ต้องว่าง
            # - คนมีสแกน ปล่อยตามสูตร (ห้ามเป็น 'น') และช่อง leave_type_col ว่าง
            if is_holiday_or_sunday and ws[f"{emp_name_col}{r}"].value:
                scan_val = ws[f"{scan_col}{r}"].value
                h_in, h_out, _, _, _ = check_fingerprint_scans(scan_val)
                g_cell = ws[f"{leave_type_col}{r}"]
                g_val = str(g_cell.value or '').strip()

                # วันหยุดบริษัท/วันอาทิตย์: ไม่นับเป็นการลา ให้ถือว่าเป็นวันหยุดหรือวันหยุดนักขัตฤกษ์

                if not h_in and not h_out:
                    if is_holiday and q_val != 'น':
                        q_cell.value = 'น'
                    if g_val and g_val != 'None':
                        g_cell.value = None
                else:
                    if q_val == 'น':
                        formula_pat = get_formula_pattern_for_col(ws, leave_code_col, start_row)
                        q_cell.value = formula_pat.format(row=r)
                    if g_val and g_val != 'None':
                        g_cell.value = None

    # อัปเกรดสูตรช่อง Total รุ่นเก่า (ลบ 1 ชม. คงที่) ทั้งชีตรายวันและชีต DEMO เป็นสูตรหักพักเที่ยงตามช่วงเวลาจริง 12:00-13:00 น.
    try:
        upg_res = upgrade_legacy_total_formulas_in_workbook(wb, sheet_date_map=sheet_date_map, col_config=cfg)
        if upg_res.get('total_upgraded', 0) > 0:
            demo_cnt = upg_res.get('demo_upgraded', 0)
            daily_cnt = upg_res.get('daily_upgraded', 0)
            demo_part = f" + ชีต DEMO {demo_cnt} แถว" if demo_cnt > 0 else ""
            log_callback(f"🔧 อัปเกรดสูตรช่อง Total (หักพักเที่ยงตามช่วงเวลา 12:00–13:00 น.): ชีตรายวัน {daily_cnt} แถว{demo_part}")
    except Exception as e:
        log_callback(f"⚠️ ไม่สามารถตรวจสอบ/อัปเกรดสูตรช่อง Total ได้: {e}")

    # อัปเดตข้อมูลพนักงานที่ไม่มีการแจ้งออนไลน์ลงในชีท 'ไม่มีแจ้งในระบบ' อัตโนมัติ (หากมีชีทนี้อยู่ในไฟล์)
    if 'ไม่มีแจ้งในระบบ' in wb.sheetnames:
        try:
            populate_unrecorded_sheet_in_workbook(wb, filename=os.path.basename(main_filepath), col_config=cfg, create_sheet=False)
            log_callback("📝 อัปเดตข้อมูลชีท 'ไม่มีแจ้งในระบบ' (จัดกลุ่มตามชื่อพนักงาน) เรียบร้อย")
        except Exception as e:
            log_callback(f"⚠️ ไม่สามารถอัปเดตชีท 'ไม่มีแจ้งในระบบ' ได้: {e}")

    # บันทึกไฟล์ผลลัพธ์ผ่าน Safe Staging + คืนค่า Drawings + ตรวจความสมบูรณ์ OOXML ก่อนแทนที่ไฟล์จริงเสมอ
    dir_name = os.path.dirname(main_filepath)
    base_name = os.path.basename(main_filepath)
    name_only, ext_only = os.path.splitext(base_name)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    staging_filepath = os.path.join(dir_name, f"{name_only}_staging_{timestamp}{ext_only}")

    def _save_and_verify_staging():
        sanitize_summary_sheet_headers(wb)
        wb.save(staging_filepath)
        wb.close()
        if orig_drawings and (orig_drawings.get('files') or orig_drawings.get('sheet_rels')):
            restore_workbook_drawings(staging_filepath, orig_drawings)
        if not os.path.exists(staging_filepath) or os.path.getsize(staging_filepath) == 0:
            raise IOError("Safe Staging ล้มเหลว: ไฟล์ชั่วคราวไม่สมบูรณ์ ยกเลิกการบันทึกเพื่อปกป้องไฟล์ต้นฉบับ")
        pkg_ok, pkg_msg = verify_excel_package_integrity(staging_filepath)
        if not pkg_ok:
            try:
                os.remove(staging_filepath)
            except Exception:
                pass
            raise IOError(f"ตรวจพบโครงสร้างไฟล์ Excel ผิดปกติก่อนบันทึก ({pkg_msg}) — ยกเลิกการเขียนทับเพื่อปกป้องไฟล์ต้นฉบับ")

    if save_mode == 'overwrite':
        backup_path = create_timestamped_backup(main_filepath)
        if backup_path:
            log_callback(f"\n💾 สำรองไฟล์ต้นฉบับเรียบร้อย: Backup_STAFF_TIME\\{os.path.basename(backup_path)}")
        log_callback(f"กำลังบันทึกไฟล์ชื่อเดิม (Safe Staging): {main_filepath} ...")
        _save_and_verify_staging()
        try:
            os.replace(staging_filepath, main_filepath)
            output_filepath = main_filepath
            log_callback(f"✅ บันทึกไฟล์จริงชื่อเดิมสำเร็จสมบูรณ์: {main_filepath}")
        except PermissionError:
            try:
                if os.path.exists(staging_filepath):
                    os.remove(staging_filepath)
            except Exception:
                pass
            raise PermissionError(f"ไม่สามารถบันทึกไฟล์ได้เนื่องจากไฟล์กำลังถูกเปิดใช้งานอยู่ใน Microsoft Excel\nกรุณาปิดโปรแกรม Excel ก่อน แล้วลองใหม่อีกครั้ง:\n{main_filepath}")
        except Exception as e:
            try:
                if os.path.exists(staging_filepath):
                    os.remove(staging_filepath)
            except Exception:
                pass
            raise IOError(f"เกิดข้อผิดพลาดในการบันทึกไฟล์: {e}")
    elif save_mode == 'overwrite_no_backup':
        log_callback(f"\n⚠️ โหมดบันทึกทับไฟล์เดิมโดยตรง (ไม่สร้าง Backup) — เริ่มกระบวนการ Safe Staging เพื่อความปลอดภัยสูงสุด...")
        log_callback(f"กำลังเขียนข้อมูลลงไฟล์พักข้อมูลชั่วคราว (Safe Staging): {os.path.basename(staging_filepath)} ...")
        _save_and_verify_staging()
        try:
            os.replace(staging_filepath, main_filepath)
            output_filepath = main_filepath
            log_callback(f"✅ บันทึกทับไฟล์ต้นฉบับสำเร็จสมบูรณ์: {main_filepath}")
        except PermissionError:
            if os.path.exists(staging_filepath):
                try:
                    os.remove(staging_filepath)
                except Exception:
                    pass
            raise PermissionError(f"ไม่สามารถเขียนทับไฟล์ได้เนื่องจากไฟล์กำลังถูกเปิดใช้งานอยู่ใน Microsoft Excel\nกรุณาปิดโปรแกรม Excel ก่อน แล้วลองใหม่อีกครั้ง:\n{main_filepath}")
        except Exception as e:
            if os.path.exists(staging_filepath):
                try:
                    os.remove(staging_filepath)
                except Exception:
                    pass
            raise IOError(f"เกิดข้อผิดพลาดในการเขียนทับไฟล์: {e}")
    else:
        output_filepath = os.path.join(dir_name, f"{name_only}_updated_{timestamp}{ext_only}")
        log_callback(f"กำลังบันทึกไฟล์ใหม่ (Safe Staging): {output_filepath} ...")
        _save_and_verify_staging()
        os.replace(staging_filepath, output_filepath)

    # สร้างรายงาน Audit Report
    report_filename = f"Audit_Report_{timestamp}.xlsx"
    report_filepath = os.path.join(dir_name, report_filename)
    try:
        create_audit_report(report_filepath, audit_rows)
        log_callback(f"📊 สร้างไฟล์รายงานตรวจสอบ (Audit Report) เรียบร้อย: {report_filename}")
    except Exception as e:
        log_callback(f"⚠️ ไม่สามารถสร้างไฟล์รายงานตรวจสอบได้: {e}")
        report_filepath = None

    progress_callback(100)
    total_up = summary['updates_count']
    total_sk = summary['skips_count']
    log_callback("=" * 68)
    log_callback("ประมวลผลเสร็จสิ้นสมบูรณ์แบบ 100%")
    log_callback(f"  • การลาที่ได้รับการอนุมัติ: อัปเดต {summary['leave_updates']} จุด, ข้าม {summary['leave_skips']} จุด")
    log_callback(f"  • ใบแจ้งการมาทำงาน: อัปเดต {summary['attend_updates']} จุด, ข้าม {summary['attend_skips']} จุด")
    if summary.get('holiday_updates', 0) > 0:
        log_callback(f"  • เวลาออกวันหยุด/วันอาทิตย์ (แก้ปัญหา 'ไม่ได้แสกน'): อัปเดต {summary['holiday_updates']} จุด")
    if summary.get('overnight_updates', 0) > 0:
        log_callback(f"  • เวลาเลิกงานหลังเที่ยงคืนถึง 04:00 น.: อัปเดต {summary['overnight_updates']} จุด")
    log_callback(f"บันทึกไฟล์ที่: {output_filepath}")
    if report_filepath:
        log_callback(f"ไฟล์รายงานตรวจสอบ: {report_filepath}")
    log_callback("=" * 68)

    return output_filepath, report_filepath, total_up, total_sk


def _resolve_anomaly_skip_flags(col_config=None, skip_sunday=None, skip_holiday=None):
    """คืนค่า (skip_sunday, skip_holiday) จาก args -> col_config -> settings.json (ค่าเริ่มต้น True ทั้งคู่)"""
    saved = None
    cfg = col_config if isinstance(col_config, dict) else {}
    if skip_sunday is None:
        if 'skip_anomaly_sunday' in cfg:
            skip_sunday = bool(cfg['skip_anomaly_sunday'])
        else:
            saved = load_app_settings() or {}
            skip_sunday = bool(saved.get('skip_anomaly_sunday', True))
    if skip_holiday is None:
        if 'skip_anomaly_holiday' in cfg:
            skip_holiday = bool(cfg['skip_anomaly_holiday'])
        else:
            if saved is None:
                saved = load_app_settings() or {}
            skip_holiday = bool(saved.get('skip_anomaly_holiday', True))
    return bool(skip_sunday), bool(skip_holiday)


def analyze_attendance_anomalies(main_source, col_config=None, skip_sunday=None, skip_holiday=None):
    """
    วิเคราะห์ข้อมูลสแกนดิบและเวลาทำงานในทุกชีท เพื่อหาความผิดปกติ:
    1. missing_punch: สแกนขาเดียว (มีเฉพาะเข้า หรือมีเฉพาะออก)
    2. incomplete_hours: ทำงานไม่ครบ 8 ชม. (ไม่รวมพัก 1 ชม.) และเข้าข่ายต้องลาครึ่งวันเช้า/บ่ายโดยไม่มีใบลา (ไม่รวมเข้าสาย)
    3. unrecorded_absence: ขาดงานโดยไม่แจ้ง (วันทำงานปกติ ไม่มีสแกน และไม่มีข้อมูลการลา)

    พารามิเตอร์ skip_sunday / skip_holiday: หากเป็น True จะข้ามวันอาทิตย์หรือวันหยุดบริษัท (ปกติ HR ไม่รับใบแจ้งฯ)
    รองรับทั้ง main_source เป็น filepath (str) หรือ openpyxl.Workbook
    จัดกลุ่มตามชื่อพนักงาน และเรียงตามลำดับวันที่โดยอัตโนมัติ (หาก 1 คนมีหลายวัน จะเรียงติดกัน)
    """
    skip_sun, skip_hol = _resolve_anomaly_skip_flags(col_config, skip_sunday, skip_holiday)

    if isinstance(main_source, str):
        if not main_source or not os.path.exists(main_source):
            return {'success': False, 'error': 'ไม่พบไฟล์รายงาน STAFF TIME'}
        try:
            wb = openpyxl.load_workbook(main_source, data_only=True)
        except Exception as e:
            return {'success': False, 'error': f'ไม่สามารถเปิดไฟล์ Excel ได้: {str(e)}'}
    elif isinstance(main_source, openpyxl.Workbook):
        wb = main_source
    else:
        return {'success': False, 'error': 'ข้อมูลไฟล์ไม่ถูกต้อง'}

    cfg = resolve_workbook_columns(wb, col_config)

    sheets = map_workbook_sheets(wb)
    if not sheets:
        return {'success': False, 'error': 'ไม่พบชีทวันที่ประจำงวดในไฟล์ STAFF TIME'}

    anomalies = []
    counts = {
        'total': 0,
        'missing_punch': 0,
        'incomplete_hours': 0,
        'unrecorded_absence': 0,
        'sheets_checked': len(sheets)
    }

    start_row = int(cfg.get('start_row', 2))
    emp_id_col = cfg.get('emp_id_col', 'A').upper().strip() or 'A'
    emp_name_col = cfg.get('emp_name_col', 'B').upper().strip() or 'B'
    scan_col = cfg.get('scan_col', 'E').upper().strip() or 'E'
    leave_type_col = cfg.get('leave_type_col', 'G').upper().strip() or 'G'
    time_in_col = cfg.get('time_in_col', 'J').upper().strip() or 'J'
    time_out_col = cfg.get('time_out_col', 'K').upper().strip() or 'K'
    checkin_col = cfg.get('checkin_col', 'L').upper().strip() or 'L'
    checkout_col = cfg.get('checkout_col', 'M').upper().strip() or 'M'
    leave_code_col = cfg.get('leave_code_col', 'Q').upper().strip() or 'Q'

    # ดึง Policy พนักงาน (เช่น WFH, HO, Student) จากชีต Hours (ถ้ามี)
    policy_map = {}
    if 'Hours' in wb.sheetnames:
        try:
            ws_hrs = wb['Hours']
            pol_col = 30
            for c in range(1, ws_hrs.max_column + 1):
                if str(ws_hrs.cell(3, c).value or '').strip().lower() == 'policy':
                    pol_col = c
                    break
            for r in range(4, ws_hrs.max_row + 1):
                e_val = ws_hrs.cell(r, 2).value
                p_val = ws_hrs.cell(r, pol_col).value
                if e_val and p_val:
                    eid = extract_emp_id(e_val)
                    p_clean = str(p_val).strip().upper()
                    if eid and p_clean:
                        policy_map[eid] = p_clean
                        policy_map[str(e_val).strip()] = p_clean
        except Exception:
            pass

    overnight_ctx = _collect_cross_day_overnight_transfers(wb, sheets, col_config=cfg)
    effective_scans = overnight_ctx['effective_scans']
    moved_out_info = overnight_ctx['moved_out_info']

    for dt, sheet_name in sorted(sheets.items()):
        ws = wb[sheet_name]
        is_holiday, h_name = is_company_holiday(dt, ws)
        is_sunday = (dt.weekday() == 6)

        if (skip_sun and is_sunday) or (skip_hol and is_holiday):
            continue

        for r in range(start_row, ws.max_row + 1):
            emp_id = str(ws[f"{emp_id_col}{r}"].value or '').strip()
            emp_name = str(ws[f"{emp_name_col}{r}"].value or '').strip()
            if not emp_id or not emp_name:
                continue

            # ข้ามการแจ้งเตือนสำหรับพนักงานเคสพิเศษ WFH หรือ HO จากชีต Hours
            eid_norm = extract_emp_id(emp_id)
            emp_policy = policy_map.get(eid_norm) or policy_map.get(emp_id) or ""
            if emp_policy in ['WFH', 'HO']:
                continue

            # 1. ตรวจสอบข้อมูลการลาและรหัสวันลา (Col G และ Col Q)
            leave_val = str(ws[f"{leave_type_col}{r}"].value or '').strip()
            has_leave = bool(leave_val and leave_val.lower() != 'none')
            
            code_val = str(ws[f"{leave_code_col}{r}"].value or '').strip()
            has_q_code = any(c in code_val for c in ['พ', 'ลป', 'ลก', 'น', 'บ', 'ค', 'ส', 'อ', 'ป']) and not code_val.startswith('=')

            # หากมีรายการแจ้งในระบบแล้ว (มีใบแจ้งฯ หรือมีบันทึกการลาในช่อง G หรือรหัสวันลาในช่อง Q)
            has_system_notification = has_leave or has_q_code
            # ยกเว้นกรณีลาไม่เต็มวันแบบไม่ได้รับค่าจ้างที่ยังไม่มีใบแจ้งฯ: ห้ามฝังเวลาอัตโนมัติและต้องยังติดตามสแกนขาที่ขาด
            is_partial_unpaid_leave = (
                has_leave
                and is_partial_unpaid_leave_text(leave_val)
                and ('มีใบแจ้งฯ' not in leave_val)
                and not has_q_code
            )

            # 2. เวลาค่าจริงจากสแกนนิ้ว: ช่อง J (Time-In) และ K (Time-Out)
            j_val = ws[f"{time_in_col}{r}"].value
            k_val = ws[f"{time_out_col}{r}"].value
            has_j = is_valid_time(j_val)
            has_k = is_valid_time(k_val)

            # 3. เวลาค่าที่ปรับตามการลาแล้ว: ช่อง L (Check-in) และ M (Check-Out)
            l_val = ws[f"{checkin_col}{r}"].value
            m_val = ws[f"{checkout_col}{r}"].value
            raw_m_val_orig = m_val
            has_l = is_valid_time(l_val)
            has_m = is_valid_time(m_val)

            # 4. สแกนดิบในช่อง E (รวมเวลาเลิกงานหลังเที่ยงคืนถึง 04:00 น. ที่ดึงกลับมาจากวันถัดไป D+1)
            row_key = (sheet_name, r)
            raw_scan_val = ws[f"{scan_col}{r}"].value
            scan_val = effective_scans[row_key] if row_key in effective_scans else raw_scan_val
            has_in_raw, has_out_raw, scans_list, e_dec, l_dec = check_fingerprint_scans(scan_val)

            # ป้องกันค่า Time-Out หลอกจากการที่สูตร Excel เอาสแกนเข้าเช้าตัวเดียว (เช่น 07:33) มาปัดลงเป็น 07:30 ในช่อง Time-Out
            if has_k and not has_out_raw:
                k_dec_chk = to_decimal_hours(k_val)
                j_dec_chk = to_decimal_hours(j_val) if has_j else None
                m_explicit_missing = str(raw_m_val_orig or '').strip() in ['ไม่ได้แสกน', 'ไม่ได้สแกน']
                if (k_dec_chk is not None
                        and AFTER_MIDNIGHT_CHECKOUT_CUTOFF < k_dec_chk < 12.0
                        and (m_explicit_missing or (j_dec_chk is not None and k_dec_chk <= j_dec_chk))):
                    has_k = False

            # ป้องกันค่า Time-In หลอกจากการที่สูตร Excel เอาสแกนออกเย็นตัวเดียว (เช่น 17:33) มาปัดขึ้นเป็น 18:00 ในช่อง Time-In
            if has_j and not has_in_raw:
                j_dec_chk = to_decimal_hours(j_val)
                k_dec_chk = to_decimal_hours(k_val) if has_k else None
                l_explicit_missing = str(l_val or '').strip() in ['ไม่ได้แสกน', 'ไม่ได้สแกน']
                if (j_dec_chk is not None
                        and j_dec_chk >= 16.0
                        and (l_explicit_missing or (k_dec_chk is not None and j_dec_chk >= k_dec_chk))):
                    has_j = False

            # หากเวลาช่วง 00:00 - 04:00 น. ของแถวนี้ถูกย้ายไปปิดกะวันก่อนหน้าแล้ว (D+1 -> D)
            # ไม่ใช้ค่า Time-In/Out หรือ Check-in/Out ที่ Excel เคยคำนวณค้างจากสแกนหลังเที่ยงคืนนั้น
            if row_key in moved_out_info and not has_system_notification:
                has_j = False
                has_k = False
                has_l = False
                has_m = False
                j_val = None
                k_val = None
                l_val = None
                m_val = None

            # === ดับเบิลเช็คทั้งค่าจริงและค่าที่ปรับตามการลาแล้ว ===
            # ยืนยันเวลาเข้า (IN) หาก:
            # - ช่อง L (ปรับตามการลาแล้ว) มีเวลาที่ถูกต้อง หรือ
            # - ช่อง J (ค่าจริงจากสแกน) มีเวลาที่ถูกต้อง หรือ
            # - สแกนดิบมีเวลาเข้า
            in_confirmed = has_l or has_j or has_in_raw

            # ยืนยันเวลาออก (OUT) หาก:
            # - ช่อง M (ปรับตามการลาแล้ว) มีเวลาที่ถูกต้อง หรือ
            # - ช่อง K (ค่าจริงจากสแกน) มีเวลาที่ถูกต้อง หรือ
            # - สแกนดิบมีเวลาออก
            out_confirmed = has_m or has_k or has_out_raw

            # กรณีพิเศษ: มีสแกนตั้งแต่ 2 เวลาขึ้นไปและห่างกัน >= 1 ชม.
            if len(scans_list) >= 2 and e_dec is not None and l_dec is not None and (l_dec - e_dec) >= 1.0:
                in_confirmed = True
                out_confirmed = True

            # หากมีรายการแจ้งในระบบแล้ว (มีใบลา หรือใบแจ้งฯ ในช่อง G หรือรหัสวันลาในช่อง Q) -> ข้อมูลได้รับอนุมัติ/บันทึกแล้ว ไม่ถือว่าไม่มีแจ้ง
            # ยกเว้นลาไม่รับค่าจ้างไม่เต็มวันที่ยังไม่มีใบแจ้งฯ ซึ่งยังต้องตรวจสอบว่าสแกนครบเข้า-ออกหรือไม่
            if has_system_notification and not is_partial_unpaid_leave:
                continue

            # ถ้าทั้งเวลาเข้าและเวลาออกได้รับการยืนยันครบถ้วน -> ตรวจเพิ่มเฉพาะวันทำงานปกติว่าทำงานไม่ครบ 8 ชม. (เข้าข่ายต้องลาครึ่งวัน) หรือไม่
            if in_confirmed and out_confirmed:
                if is_partial_unpaid_leave:
                    continue
                if not is_sunday and not is_holiday:
                    t_in_dec, t_in_str = _resolve_time_component(l_val, has_l, j_val, has_j, e_dec, scans_list, pick_earliest=True)
                    t_out_dec, t_out_str = _resolve_time_component(m_val, has_m, k_val, has_k, l_dec, scans_list, pick_earliest=False)
                    checkout_explicit_missing = str(raw_m_val_orig or '').strip() in ['ไม่ได้แสกน', 'ไม่ได้สแกน']
                    half_issue = evaluate_half_day_leave_requirement(
                        t_in_dec, t_out_dec, checkout_explicit_missing=checkout_explicit_missing
                    )
                    if half_issue is not None:
                        half_label = "เช้า" if half_issue['half_type'] == 'morning' else "บ่าย"
                        hrs_str = f"{half_issue['net_hours']:g}"
                        item_label = f"ต้องลาครึ่งวัน{half_label}"
                        note = f"{t_in_str} - {t_out_str} ({hrs_str} ชม.) ไม่มีใบลา"
                        detail = f"ทำงาน {t_in_str} - {t_out_str} (สุทธิ {hrs_str} ชม. ไม่รวมพัก 1 ชม.) และไม่พบใบลาครึ่งวัน{half_label}"
                        action = f"ติดตามขอใบลาครึ่งวัน{half_label} (หรือใบแจ้งเวลาทำงานหากข้อมูลคลาดเคลื่อน)"
                        anomalies.append({
                            'category': 'incomplete_hours',
                            'category_desc': 'ไม่ครบ 8 ชม. (ขาดใบลา)',
                            'sheet': sheet_name,
                            'date': dt.strftime('%d/%m/%Y'),
                            'date_obj': dt,
                            'emp_id': emp_id,
                            'emp_name': emp_name,
                            'scan_raw': str(scan_val or '-'),
                            'scans_list': scans_list,
                            'scans_str': f"{t_in_str} - {t_out_str}",
                            'net_hours': half_issue['net_hours'],
                            'half_type': half_issue['half_type'],
                            'item': item_label,
                            'note': note,
                            'detail': detail,
                            'action_needed': action,
                            'is_sunday': False,
                            'is_holiday': False,
                            'holiday_name': h_name or ''
                        })
                        counts['incomplete_hours'] += 1
                        counts['total'] += 1
                continue

            # --- ตรวจจับความผิดปกติที่แท้จริง ---
            # 1. สแกนขาเดียว (Missing Punch) - มีเข้าแต่ขาดออก หรือ มีออกแต่ขาดเข้า
            if in_confirmed and not out_confirmed:
                time_in_str = format_time_val(l_val if has_l else (j_val if has_j else (scans_list[0] if scans_list else '')))
                base_note = f"มีเวลาเข้า ({time_in_str})" if time_in_str else "มีเวลาเข้า"
                if is_partial_unpaid_leave:
                    note = f"{base_note} | {leave_val} (รอใบแจ้งฯ)"
                    detail = f"ลืมสแกนออก ({note}) — ลาไม่รับค่าจ้างไม่ฝังเวลาอัตโนมัติ"
                    action = 'ติดตามขอใบแจ้งเวลาทำงานเพื่อยืนยันเวลาออก (ลาไม่รับค่าจ้างต้องใช้ใบแจ้งฯ)'
                else:
                    note = base_note
                    detail = f"ลืมสแกนออก ({note})"
                    action = 'ติดตามขอใบแจ้งเวลาทำงานเพื่อยืนยันเวลาออก'
                anomalies.append({
                    'category': 'missing_punch',
                    'category_desc': 'ลืมสแกน (ขาเดียว)',
                    'sheet': sheet_name,
                    'date': dt.strftime('%d/%m/%Y'),
                    'date_obj': dt,
                    'emp_id': emp_id,
                    'emp_name': emp_name,
                    'scan_raw': str(scan_val or '-'),
                    'scans_list': scans_list,
                    'scans_str': time_in_str or str(scan_val or '-'),
                    'item': 'ลืมสแกนออก',
                    'note': note,
                    'detail': detail,
                    'action_needed': action,
                    'is_sunday': is_sunday,
                    'is_holiday': is_holiday,
                    'holiday_name': h_name or ''
                })
                counts['missing_punch'] += 1
                counts['total'] += 1

            elif not in_confirmed and out_confirmed:
                time_out_str = format_time_val(m_val if has_m else (k_val if has_k else (scans_list[-1] if scans_list else '')))
                base_note = f"มีเวลาออก ({time_out_str})" if time_out_str else "มีเวลาออก"
                if is_partial_unpaid_leave:
                    note = f"{base_note} | {leave_val} (รอใบแจ้งฯ)"
                    detail = f"ลืมสแกนเข้า ({note}) — ลาไม่รับค่าจ้างไม่ฝังเวลาอัตโนมัติ"
                    action = 'ติดตามขอใบแจ้งเวลาทำงานเพื่อยืนยันเวลาเข้า (ลาไม่รับค่าจ้างต้องใช้ใบแจ้งฯ)'
                else:
                    note = base_note
                    detail = f"ลืมสแกนเข้า ({note})"
                    action = 'ติดตามขอใบแจ้งเวลาทำงานเพื่อยืนยันเวลาเข้า'
                anomalies.append({
                    'category': 'missing_punch',
                    'category_desc': 'ลืมสแกน (ขาเดียว)',
                    'sheet': sheet_name,
                    'date': dt.strftime('%d/%m/%Y'),
                    'date_obj': dt,
                    'emp_id': emp_id,
                    'emp_name': emp_name,
                    'scan_raw': str(scan_val or '-'),
                    'scans_list': scans_list,
                    'scans_str': time_out_str or str(scan_val or '-'),
                    'item': 'ลืมสแกนเข้า',
                    'note': note,
                    'detail': detail,
                    'action_needed': action,
                    'is_sunday': is_sunday,
                    'is_holiday': is_holiday,
                    'holiday_name': h_name or ''
                })
                counts['missing_punch'] += 1
                counts['total'] += 1

            # 2. ไม่พบสแกนและไม่ลา (Unrecorded Absence) - ไม่มีสแกน และไม่มีการแจ้งในระบบ (หรือลาไม่รับค่าจ้างไม่เต็มวันแต่ไม่พบสแกนเลย)
            elif not in_confirmed and not out_confirmed and not is_holiday and not is_sunday:
                if is_partial_unpaid_leave:
                    anomalies.append({
                        'category': 'missing_punch',
                        'category_desc': 'ลืมสแกน (ขาเดียว)',
                        'sheet': sheet_name,
                        'date': dt.strftime('%d/%m/%Y'),
                        'date_obj': dt,
                        'emp_id': emp_id,
                        'emp_name': emp_name,
                        'scan_raw': '-',
                        'scans_list': [],
                        'scans_str': '-',
                        'item': 'ลืมสแกนเข้า-ออก',
                        'note': f"{leave_val} (ไม่พบสแกนทั้งเข้า-ออก รอใบแจ้งฯ)",
                        'detail': f"มีรายการ {leave_val} แต่ไม่พบเวลาสแกนเข้า-ออกของช่วงที่มาทำงาน",
                        'action_needed': 'ติดตามขอใบแจ้งเวลาทำงานเพื่อยืนยันเวลาทำงานช่วงที่ไม่ได้ลา',
                        'is_sunday': False,
                        'is_holiday': False,
                        'holiday_name': h_name or ''
                    })
                    counts['missing_punch'] += 1
                    counts['total'] += 1
                else:
                    anomalies.append({
                        'category': 'unrecorded_absence',
                        'category_desc': 'ไม่พบสแกนและไม่ลา',
                        'sheet': sheet_name,
                        'date': dt.strftime('%d/%m/%Y'),
                        'date_obj': dt,
                        'emp_id': emp_id,
                        'emp_name': emp_name,
                        'scan_raw': '-',
                        'scans_list': [],
                        'scans_str': '-',
                        'item': 'ไม่พบสแกนและไม่ลา',
                        'note': 'ไม่พบสแกนนิ้วและไม่มีบันทึกการลา',
                        'detail': 'ไม่พบสแกนนิ้วในระบบ และไม่มีบันทึกข้อมูลการลาในตาราง',
                        'action_needed': 'ตรวจสอบว่าพนักงานขาดงาน หรือยังไม่ได้บันทึกใบลาที่ได้รับอนุมัติ',
                        'is_sunday': False,
                        'is_holiday': False,
                        'holiday_name': ''
                    })
                    counts['unrecorded_absence'] += 1
                    counts['total'] += 1

    # จัดกลุ่มตามชื่อพนักงาน และเรียงตามลำดับวันที่โดยอัตโนมัติ
    def anomaly_sort_key(a):
        dt_o = a.get('date_obj')
        d_tup = (dt_o.year, dt_o.month, dt_o.day) if dt_o else (9999, 12, 31)
        return (clean_thai_name(a.get('emp_name', '')), str(a.get('emp_id', '')), d_tup)

    anomalies.sort(key=anomaly_sort_key)

    return {
        'success': True,
        'counts': counts,
        'anomalies': anomalies,
        'skip_sunday': skip_sun,
        'skip_holiday': skip_hol
    }


def populate_unrecorded_sheet_in_workbook(wb, anomalies=None, filename="", col_config=None, create_sheet=True, skip_sunday=None, skip_holiday=None):
    """
    กรอกข้อมูลพนักงานที่ไม่มีการแจ้งออนไลน์ลงในชีท 'ไม่มีแจ้งในระบบ' ของ openpyxl.Workbook
    จัดกลุ่มตามชื่อพนักงาน (หาก 1 คนมีหลายวัน จะเรียงติดกันตามลำดับวันที่)
    พร้อมฟอร์แมตตามแบบฟอร์มมาตรฐานของบริษัท (Yellow Banner A1, Blue Header A2:G2, Hidden Col C)
    """
    sheet_name = 'ไม่มีแจ้งในระบบ'
    if sheet_name not in wb.sheetnames:
        if not create_sheet:
            return False
        ws = wb.create_sheet(title=sheet_name)
    else:
        ws = wb[sheet_name]

    if anomalies is None:
        res = analyze_attendance_anomalies(wb, col_config=col_config, skip_sunday=skip_sunday, skip_holiday=skip_holiday)
        anomalies = res.get('anomalies', [])

    # 1. ปลดการ merge เซลล์เก่าในแถว 3 ขึ้นไป คอลัมน์ 1-7 เพื่อไม่ให้ติด MergedCell read-only
    ranges_to_unmerge = []
    for mrange in list(ws.merged_cells.ranges):
        if mrange.min_row >= 3 and mrange.min_col <= 7:
            ranges_to_unmerge.append(mrange)
    for r in ranges_to_unmerge:
        ws.unmerge_cells(str(r))

    # 2. หัวตารางแถว 1 (Yellow Banner)
    yellow_fill = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")
    if not ws['A1'].value:
        m_proj = re.search(r'(?:CN\.?|cn\.?)?(\d{4,5})', str(filename))
        proj_code = f"CN.{m_proj.group(1)}" if m_proj else ""
        ws['A1'].value = f"รายชื่อที่ไม่มีการแจ้งออนไลน์ {proj_code}".strip()
    ws['A1'].font = Font(name="Arial", size=12, bold=True)

    for c_idx in range(1, 8):
        ws.cell(1, c_idx).fill = yellow_fill

    # F1:G1 merge & formula NOW()
    ws.cell(1, 6).value = "=NOW()"
    ws.cell(1, 6).font = Font(name="Arial", size=10, bold=False)
    ws.cell(1, 6).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(1, 6).number_format = 'm/d/yy h:mm'
    if 'F1:G1' not in [str(m) for m in ws.merged_cells.ranges]:
        ws.merge_cells('F1:G1')

    # 3. หัวตารางแถว 2 (Blue Header)
    blue_fill = PatternFill(start_color="FF0070C0", end_color="FF0070C0", fill_type="solid")
    header_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    headers = {
        1: ("รหัส", "center"),
        2: ("ชื่อ-สกุล", "left"),
        4: ("วันที่", "center"),
        5: ("รายการ", "center"),
        6: ("หมายเหตุ", "left"),
        7: ("ติดตามครั้งที่", "center")
    }
    for c_idx, (h_text, h_align) in headers.items():
        cell = ws.cell(2, c_idx)
        cell.value = h_text
        cell.fill = blue_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal=h_align, vertical="center")

    # ขนาดคอลัมน์
    ws.column_dimensions['A'].width = 8.5
    ws.column_dimensions['B'].width = 24.0
    ws.column_dimensions['C'].hidden = True
    ws.column_dimensions['C'].width = 0
    ws.column_dimensions['D'].width = 13.0
    ws.column_dimensions['E'].width = 22.0
    ws.column_dimensions['F'].width = 38.0
    ws.column_dimensions['G'].width = 15.0

    # 4. ล้างข้อมูลเก่าแถว 3 ขึ้นไป เฉพาะคอลัมน์ A ถึง G (ไม่แตะคอลัมน์โน้ต I เป็นต้นไป)
    max_clear = max(ws.max_row, len(anomalies) + 5)
    empty_border = Border()
    empty_fill = PatternFill(fill_type=None)
    for r in range(3, max_clear + 1):
        for c in range(1, 8):
            cell = ws.cell(r, c)
            cell.value = None
            cell.border = empty_border
            cell.fill = empty_fill

    # 5. เขียนรายการความผิดปกติ
    data_font = Font(name="Arial", size=10)
    data_border = Border(
        left=Side(style='thin', color='A6A6A6'),
        right=Side(style='thin', color='A6A6A6'),
        top=Side(style='hair', color='D9D9D9'),
        bottom=Side(style='hair', color='D9D9D9')
    )

    for idx, a in enumerate(anomalies, start=3):
        cat = a.get('category', '')
        detail = a.get('detail', '')
        scans_str = a.get('scans_str', '')

        item_name = a.get('item')
        note = a.get('note')

        if not item_name or not note:
            if cat == 'missing_punch':
                if 'ลืมสแกนเข้า' in detail:
                    item_name = item_name or 'ลืมสแกนเข้า'
                    note = note or (f"มีเวลาออก ({scans_str})" if scans_str and scans_str != '-' else "มีเวลาออก")
                else:
                    item_name = item_name or 'ลืมสแกนออก'
                    note = note or (f"มีเวลาเข้า ({scans_str})" if scans_str and scans_str != '-' else "มีเวลาเข้า")
            elif cat == 'incomplete_hours':
                item_name = item_name or 'ต้องลาครึ่งวัน'
                note = note or (f"{scans_str} ไม่มีใบลา" if scans_str and scans_str != '-' else "ทำงานไม่ครบ 8 ชม. ไม่มีใบลา")
            else:
                item_name = item_name or 'ไม่พบสแกนและไม่ลา'
                note = note or 'ไม่พบสแกนนิ้วและไม่มีบันทึกการลา'

        emp_id_val = a.get('emp_id', '')
        val_id = int(emp_id_val) if str(emp_id_val).isdigit() else str(emp_id_val)

        row_vals = {
            1: (val_id, "center"),
            2: (str(a.get('emp_name', '')), "left"),
            3: ("", "center"),
            4: (str(a.get('date', '')), "center"),
            5: (item_name, "center"),
            6: (note, "left"),
            7: ("", "center")
        }

        for c_idx, (val, align) in row_vals.items():
            cell = ws.cell(idx, c_idx)
            cell.value = val
            cell.font = data_font
            cell.alignment = Alignment(horizontal=align, vertical="center")
            cell.border = data_border

    # Auto Filter
    if anomalies:
        ws.auto_filter.ref = f"A2:G{2 + len(anomalies)}"

    return True


def fill_unrecorded_sheet(target, anomalies=None, col_config=None, save_path=None, create_sheet=True, skip_sunday=None, skip_holiday=None):
    """
    กรอกข้อมูลพนักงานที่ไม่มีการแจ้งออนไลน์ลงในชีท 'ไม่มีแจ้งในระบบ'
    target: สามารถเป็น filepath (str) หรือ openpyxl.Workbook
    """
    if isinstance(target, str):
        if not os.path.exists(target):
            return {'success': False, 'error': 'ไม่พบไฟล์รายงาน STAFF TIME'}
        is_xlsm = str(target).lower().endswith('.xlsm')
        wb = openpyxl.load_workbook(target, keep_vba=is_xlsm)
        populate_unrecorded_sheet_in_workbook(
            wb,
            anomalies=anomalies,
            filename=os.path.basename(target),
            col_config=col_config,
            create_sheet=create_sheet,
            skip_sunday=skip_sunday,
            skip_holiday=skip_holiday
        )
        out_file = save_path or target
        wb.save(out_file)
        wb.close()
        return {'success': True, 'path': out_file, 'count': len(anomalies) if anomalies is not None else 0}
    elif isinstance(target, openpyxl.Workbook):
        populate_unrecorded_sheet_in_workbook(
            target,
            anomalies=anomalies,
            col_config=col_config,
            create_sheet=create_sheet,
            skip_sunday=skip_sunday,
            skip_holiday=skip_holiday
        )
        return {'success': True, 'workbook': target, 'count': len(anomalies) if anomalies is not None else 0}
    return {'success': False, 'error': 'target ไม่ถูกต้อง'}


