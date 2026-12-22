# -*- coding: utf-8 -*-
"""
Pure-Python Period Setup & Audit Highlight Engine for CNT STAFF TIME AUTOMATION.
Replaces interactive Excel VBA macros (SetupNewPeriod & ToggleMissingDataHighlight)
with zero MsgBox hangs, zero Windows BE/CE locale bugs, and full Safe Staging + Backup.
"""

import os
import re
from datetime import datetime, date, timedelta
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from time_rules import (
    extract_emp_id,
    convert_year_to_ce,
    check_fingerprint_scans,
    is_valid_time,
    is_company_holiday,
)
from excel_engine import (
    detect_daily_sheet_columns,
    resolve_workbook_columns,
    map_workbook_sheets,
    build_lunch_aware_total_formula,
    upgrade_legacy_total_formulas_in_workbook,
    extract_workbook_drawings,
    restore_workbook_drawings,
    sanitize_summary_sheet_headers,
    create_timestamped_backup,
    verify_excel_package_integrity,
)

SHIFT_OPTIONS = [
    "Normal (07:30 - 16:30)",
    "TANK (07:00 - 16:00)",
    "Normal (08:30 - 17:00)",
    "Normal (08:00 - 17:00)",
]

GRACE_OPTIONS = [
    "ตรงเวลา (0 นาที)",
    "สายได้ 5 นาที",
]

EN_MONTHS_SHORT = [
    "", "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"
]
EN_WEEKDAYS_SHORT = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]

# Fill colors matching VBA standard
FILL_AUDIT_YELLOW = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
FILL_AUDIT_BLUE = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
FILL_SUNDAY_MAIN = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid")
FILL_WEEKDAY_HDR_MAIN = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
FILL_SUNDAY_HDR_HRS = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
FILL_WEEKDAY_HDR_HRS = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
FILL_NONE = PatternFill(fill_type=None)


def parse_shift_start_hm(shift_text):
    """แยกเวลาเริ่มงาน (hour, minute) จากชื่อกะทำงาน เช่น 'TANK (07:00 - 16:00)' -> (7, 0)"""
    s = str(shift_text or "").strip()
    if "07:00" in s or "TANK" in s.upper():
        return 7, 0
    if "08:30" in s:
        return 8, 30
    if "08:00" in s:
        return 8, 0
    return 7, 30


def parse_grace_minutes(grace_text):
    """แยกระยะผ่อนผันสาย (0 หรือ 5 นาที)"""
    s = str(grace_text or "").strip()
    return 5 if "5" in s else 0


def parse_flexible_date(val):
    """
    แปลงวันที่จาก string/date/datetime รองรับทั้ง ค.ศ. และ พ.ศ. โดยไม่พึ่ง Windows Regional Settings
    รองรับ: '25/10/2026', '25/10/2569', '2026-10-25', '25.10.26', '25-10-2026'
    """
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val or "").strip()
    if not s:
        return None
    m_iso = re.match(r'^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$', s)
    if m_iso:
        y = convert_year_to_ce(int(m_iso.group(1)))
        mo, d = int(m_iso.group(2)), int(m_iso.group(3))
        try:
            return date(y, mo, d)
        except ValueError:
            return None
    m_dmy = re.match(r'^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})$', s)
    if m_dmy:
        d, mo = int(m_dmy.group(1)), int(m_dmy.group(2))
        y = convert_year_to_ce(int(m_dmy.group(3)))
        try:
            return date(y, mo, d)
        except ValueError:
            return None
    return None


def find_main_sheet(wb):
    """ค้นหาชีตหน้าแรกสรุปงวด (อิงคำว่า WK เป็นหลัก รองรับทุกรหัสโครงการและ 2/3 สัปดาห์)"""
    for name in wb.sheetnames:
        if "wk" in name.strip().lower():
            return wb[name]
    ignored = ("คู่มือ", "manual", "demo", "hours", "ชั่วโมง", "ไม่มีแจ้งในระบบ")
    for name in wb.sheetnames:
        low = name.strip().lower()
        if any(k in low for k in ignored):
            continue
        if re.match(r'^\d{1,2}[./-]\d{1,2}[./-]\d{2,4}$', low):
            continue
        return wb[name]
    return wb.worksheets[0] if wb.worksheets else None


def find_hours_sheet(wb):
    """ค้นหาชีต Hours / ชั่วโมง"""
    if "Hours" in wb.sheetnames:
        return wb["Hours"]
    for name in wb.sheetnames:
        low = name.strip().lower()
        if "hours" in low or "ชั่วโมง" in low:
            return wb[name]
    return None


def find_demo_sheet(wb):
    """ค้นหาชีตต้นแบบรายวัน DEMO"""
    for name in wb.sheetnames:
        if name.strip().upper() == "DEMO":
            return wb[name]
    return None


def _get_cell_rgb_hex(cell):
    """คืนรหัสสีพื้นหลัง 6 หลักตัวพิมพ์ใหญ่ เช่น 'FFF2CC' หรือ ''"""
    try:
        fill = cell.fill
        if not fill or not fill.fill_type or fill.fill_type == "none":
            return ""
        fg = fill.fgColor or fill.start_color
        rgb = str(getattr(fg, "rgb", "") or "").upper()
        if len(rgb) == 8:
            return rgb[2:]
        if len(rgb) == 6:
            return rgb
    except Exception:
        pass
    return ""


def _find_last_emp_row_main(ws_main):
    """หาแถวพนักงานสุดท้ายในชีตหลัก (ล็อกเขตแดนไม่เกินแถว 186-190 เพื่อปกป้อง Footer)"""
    for r in range(min(ws_main.max_row, 190), 9, -1):
        v = ws_main.cell(r, 1).value
        if v is not None:
            try:
                if float(str(v).strip()) > 0:
                    return r
            except Exception:
                pass
        b_val = str(ws_main.cell(r, 2).value or "").strip()
        if b_val and re.search(r'\d{3,}', b_val):
            return r
    return min(ws_main.max_row, 186)


def _find_last_emp_row_hours(ws_hrs):
    """หาแถวพนักงานสุดท้ายในชีต Hours"""
    for r in range(min(ws_hrs.max_row, 400), 3, -1):
        a_val = ws_hrs.cell(r, 1).value
        b_val = ws_hrs.cell(r, 2).value
        if (a_val is not None and str(a_val).strip()) or (b_val is not None and str(b_val).strip()):
            return max(r, 4)
    return min(max(ws_hrs.max_row, 20), 250)


def _extract_policy_map_from_hours(ws_hrs):
    """ดึง mapping รหัสพนักงาน -> Policy (WFH / HO / Student / Normal) จากชีต Hours"""
    policy_map = {}
    if ws_hrs is None:
        return policy_map
    pol_col = 30  # Col AD
    for c in range(1, min(ws_hrs.max_column + 1, 40)):
        if str(ws_hrs.cell(3, c).value or "").strip().lower() == "policy":
            pol_col = c
            break
    for r in range(4, min(ws_hrs.max_row + 1, 400)):
        e_val = ws_hrs.cell(r, 2).value
        p_val = ws_hrs.cell(r, pol_col).value
        if e_val and p_val:
            eid = extract_emp_id(e_val)
            p_clean = str(p_val).strip().upper()
            if eid:
                policy_map[eid] = p_clean
            policy_map[str(e_val).strip()] = p_clean
    return policy_map


def inspect_workbook_workflow_status(filepath):
    """
    สแกนไฟล์ STAFF TIME เพื่อตรวจสถานะแต่ละด่านของโหมดผู้ช่วยทีละขั้น (Smart Auto-Detect & Skip):
    คืนค่า dict สรุปสถานะงวดงาน, กะ, สแกนนิ้ว, วันลา/ใบแจ้งฯ, ชีตไม่มีแจ้งในระบบ, และสถานะ Audit Highlight
    """
    info = {
        "exists": False,
        "filepath": filepath or "",
        "filename": os.path.basename(filepath) if filepath else "",
        "main_sheet": "",
        "hours_sheet": "",
        "has_demo": False,
        "daily_sheet_count": 0,
        "period_start": None,
        "period_end": None,
        "period_text": "-",
        "shift_text": SHIFT_OPTIONS[0],
        "grace_text": GRACE_OPTIONS[0],
        "has_fingerprint_data": False,
        "scan_rows_count": 0,
        "has_leave_or_slip_data": False,
        "leave_rows_count": 0,
        "has_unrecorded_sheet": False,
        "audit_highlight_on": False,
        "error": "",
    }
    if not filepath or not os.path.exists(filepath):
        info["error"] = "ไม่พบไฟล์ที่ระบุ"
        return info

    info["exists"] = True
    try:
        wb = openpyxl.load_workbook(filepath, data_only=False)
    except Exception as e:
        info["error"] = f"ไม่สามารถเปิดไฟล์ Excel ได้: {e}"
        return info

    try:
        ws_main = find_main_sheet(wb)
        ws_hrs = find_hours_sheet(wb)
        ws_demo = find_demo_sheet(wb)

        info["main_sheet"] = ws_main.title if ws_main else ""
        info["hours_sheet"] = ws_hrs.title if ws_hrs else ""
        info["has_demo"] = ws_demo is not None
        info["has_unrecorded_sheet"] = ("ไม่มีแจ้งในระบบ" in wb.sheetnames)

        sheet_map = map_workbook_sheets(wb)
        info["daily_sheet_count"] = len(sheet_map)
        if sheet_map:
            dates_sorted = sorted(sheet_map.keys())
            info["period_start"] = dates_sorted[0]
            info["period_end"] = dates_sorted[-1]
            info["period_text"] = f"{dates_sorted[0].strftime('%d/%m/%Y')} - {dates_sorted[-1].strftime('%d/%m/%Y')}"

        if ws_main is not None:
            ac3 = str(ws_main["AC3"].value or "").strip()
            af3 = str(ws_main["AF3"].value or "").strip()
            if ac3:
                info["shift_text"] = ac3
            if af3:
                info["grace_text"] = af3
            if not info["period_start"]:
                t5 = str(ws_main["T5"].value or "").strip()
                m_rng = re.findall(r'\d{1,2}[./-]\d{1,2}[./-]\d{2,4}', t5)
                if len(m_rng) >= 2:
                    d1 = parse_flexible_date(m_rng[0])
                    d2 = parse_flexible_date(m_rng[1])
                    if d1 and d2:
                        info["period_start"] = d1
                        info["period_end"] = d2
                        info["period_text"] = f"{d1.strftime('%d/%m/%Y')} - {d2.strftime('%d/%m/%Y')}"

            last_m = _find_last_emp_row_main(ws_main)
            for r in range(10, min(last_m + 1, 191)):
                found_hl = False
                for c in range(6, 27):
                    rgb = _get_cell_rgb_hex(ws_main.cell(r, c))
                    if rgb in ("FFF2CC", "D9E1F2"):
                        info["audit_highlight_on"] = True
                        found_hl = True
                        break
                if found_hl:
                    break

        cfg = resolve_workbook_columns(wb)
        scan_col = cfg.get("scan_col", "E")
        leave_type_col = cfg.get("leave_type_col", "F")
        leave_code_col = cfg.get("leave_code_col", "P")
        start_row = int(cfg.get("start_row", 2))

        scan_cnt = 0
        leave_cnt = 0
        for sname in sheet_map.values():
            ws = wb[sname]
            for r in range(start_row, min(ws.max_row + 1, 300)):
                s_val = str(ws[f"{scan_col}{r}"].value or "").strip()
                if s_val and re.search(r'\d{1,2}:\d{2}', s_val):
                    scan_cnt += 1
                g_val = str(ws[f"{leave_type_col}{r}"].value or "").strip()
                q_val = str(ws[f"{leave_code_col}{r}"].value or "").strip()
                if (g_val and g_val.lower() != "none") or (q_val in ("พ", "ป", "อ", "น")):
                    leave_cnt += 1

        info["scan_rows_count"] = scan_cnt
        info["has_fingerprint_data"] = scan_cnt > 0
        info["leave_rows_count"] = leave_cnt
        info["has_leave_or_slip_data"] = leave_cnt > 0
    finally:
        try:
            wb.close()
        except Exception:
            pass

    return info


def _safe_save_workbook(wb, main_file, orig_drawings):
    """บันทึกไฟล์ผ่าน Safe Staging + คืนค่า Drawings + ตรวจสอบความสมบูรณ์ OOXML + สำรองใน Backup_STAFF_TIME"""
    backup_file = create_timestamped_backup(main_file)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    staging_file = f"{main_file}.staging_{ts}.tmp"

    try:
        try:
            wb.calculation.fullCalcOnLoad = True
        except Exception:
            pass
        sanitize_summary_sheet_headers(wb)
        wb.save(staging_file)
        wb.close()

        if orig_drawings and (orig_drawings.get("files") or orig_drawings.get("sheet_rels")):
            restore_workbook_drawings(staging_file, orig_drawings)

        pkg_ok, pkg_msg = verify_excel_package_integrity(staging_file)
        if not pkg_ok:
            try:
                if os.path.exists(staging_file):
                    os.remove(staging_file)
            except Exception:
                pass
            return False, backup_file, f"ตรวจพบโครงสร้างไฟล์ Excel ผิดปกติก่อนบันทึก ({pkg_msg}) — ยกเลิกเพื่อปกป้องไฟล์ต้นฉบับ"

        os.replace(staging_file, main_file)
        return True, backup_file, ""
    except PermissionError:
        try:
            if os.path.exists(staging_file):
                os.remove(staging_file)
        except Exception:
            pass
        return False, backup_file, f"ไฟล์ {os.path.basename(main_file)} กำลังถูกเปิดอยู่ใน Microsoft Excel กรุณาปิดโปรแกรม Excel ก่อนแล้วลองใหม่"
    except Exception as e:
        try:
            if os.path.exists(staging_file):
                os.remove(staging_file)
        except Exception:
            pass
        return False, backup_file, f"ไม่สามารถบันทึกไฟล์ Excel ได้: {e}"


def setup_new_period_in_workbook(
    main_file,
    start_date,
    end_date,
    shift_text="Normal (07:30 - 16:30)",
    grace_text="ตรงเวลา (0 นาที)",
    log_callback=None,
):
    """
    ตั้งงวดงานใหม่ (Pure Python port ของ SetupNewPeriod VBA):
    - ไม่มี MsgBox ค้าง, ไม่ติด Macro Security, ไม่เพี้ยน พ.ศ./ค.ศ.
    - อัปเดตสูตรกะ + ผ่อนผัน + สูตร Total หักพักเที่ยง 12:00-13:00 น. ในชีต DEMO
    - ลบชีตรายวันเก่า (DD.MM.YY) และคัดลอกชีต DEMO สร้างชีตรายวันใหม่ครบตามช่วงวันที่ (1-21 วัน) พร้อมสีแท็บประจำสัปดาห์
    - อัปเดตชีต Hours และชีตหลัก WK... โดยคงสีตารางและไม่ทับข้อมูลคีย์มือของพนักงาน HO
    - บันทึกผ่าน Safe Staging + สำรองใน Backup_STAFF_TIME + คืนค่าปุ่ม Macro/รูปภาพครบ 100%
    """
    def _log(msg):
        if log_callback:
            try:
                log_callback(msg)
            except Exception:
                pass

    if not main_file or not os.path.exists(main_file):
        return {"success": False, "error": "ไม่พบไฟล์ STAFF TIME ที่เลือก"}

    s_dt = parse_flexible_date(start_date)
    e_dt = parse_flexible_date(end_date)
    if not s_dt or not e_dt:
        return {"success": False, "error": "รูปแบบวันที่ไม่ถูกต้อง (ตัวอย่าง: 25/10/2026 หรือ 2026-10-25)"}
    if s_dt > e_dt:
        return {"success": False, "error": "วันเริ่มงวดต้องไม่มากกว่าวันสิ้นสุดงวด"}

    total_days = (e_dt - s_dt).days + 1
    if total_days > 21:
        return {"success": False, "error": f"ช่วงวันที่ยาว {total_days} วัน เกินโครงสร้างตารางสูงสุด 21 วัน (3 สัปดาห์)"}

    start_h, start_m = parse_shift_start_hm(shift_text)
    grace_mins = parse_grace_minutes(grace_text)
    is_xlsm = main_file.lower().endswith(".xlsm")

    orig_drawings = extract_workbook_drawings(main_file)
    try:
        wb = openpyxl.load_workbook(main_file, keep_vba=is_xlsm)
    except Exception as e:
        return {"success": False, "error": f"ไม่สามารถเปิดไฟล์ Excel ได้: {e}"}

    ws_main = find_main_sheet(wb)
    ws_hrs = find_hours_sheet(wb)
    ws_demo = find_demo_sheet(wb)

    if ws_demo is None:
        wb.close()
        return {"success": False, "error": "ไม่พบชีตต้นแบบ 'DEMO' ในไฟล์นี้ กรุณาตรวจสอบไฟล์ต้นฉบับ"}

    _log(f"🗓️ กำลังสร้างงวดใหม่ {s_dt.strftime('%d/%m/%Y')} ถึง {e_dt.strftime('%d/%m/%Y')} ({total_days} วัน) | กะ: {shift_text} | ผ่อนผัน: {grace_mins} นาที")

    # 1. อัปเดตสูตรในชีต DEMO (Time-In ตามกะ+ผ่อนผัน และ Total หักพักเที่ยงตามช่วงเวลาจริง 12:00-13:00 น.)
    demo_cfg = detect_daily_sheet_columns(ws_demo)
    ti_col = demo_cfg.get("time_in_col", "I")
    ci_col = demo_cfg.get("checkin_col", "K")
    co_col = demo_cfg.get("checkout_col", "L")
    tot_col = demo_cfg.get("leave_code_col", "P")
    start_row = int(demo_cfg.get("start_row", 2))
    try:
        co_idx = openpyxl.utils.column_index_from_string(co_col)
        hr_col = get_column_letter(co_idx + 3)
        left_col = get_column_letter(openpyxl.utils.column_index_from_string(ti_col) - 2)
    except Exception:
        hr_col = "O"
        left_col = "G"

    demo_last_row = max(ws_demo.max_row, 2)
    for r in range(start_row, demo_last_row + 1):
        # อัปเดตเฉพาะแถวที่มีสูตรหรือแถวในช่วงข้อมูล DEMO
        cur_left = ws_demo[f"{left_col}{r}"].value
        cur_ti = ws_demo[f"{ti_col}{r}"].value
        if cur_left is None and cur_ti is None and r > 228:
            continue
        if grace_mins == 5:
            ws_demo[f"{ti_col}{r}"].value = (
                f'=IFERROR(IF({left_col}{r}="","",MAX(TIME({start_h},{start_m},0),'
                f'TIME({start_h},{start_m},0)+CEILING(ROUND(({left_col}{r}-TIME(0,5,0)-TIME({start_h},{start_m},0))*24,6),0.5)/24)),"")'
            )
        else:
            ws_demo[f"{ti_col}{r}"].value = (
                f'=IFERROR(IF({left_col}{r}="","",MAX(TIME({start_h},{start_m},0),'
                f'TIME({start_h},{start_m},0)+CEILING(ROUND(({left_col}{r}-TIME({start_h},{start_m},0))*24,6),0.5)/24)),"")'
            )
        ws_demo[f"{tot_col}{r}"].value = build_lunch_aware_total_formula(r, ci_col, co_col, hr_col)

    # 2. ลบชีตรายวันเดิม (รูปแบบ DD.MM.YY / DD.MM.YYYY)
    removed_sheets = []
    for sname in list(wb.sheetnames):
        if re.match(r'^\d{1,2}\.\d{1,2}\.\d{2,4}$', sname.strip()):
            wb.remove(wb[sname])
            removed_sheets.append(sname)

    # 3. คัดลอก DEMO สร้างชีตรายวันใหม่ครบทุกวันพร้อมสีแท็บประจำสัปดาห์
    created_sheets = []
    week_index = 1
    last_wk_day = -1
    demo_idx = wb.sheetnames.index(ws_demo.title)
    insert_pos = demo_idx + 1

    week_tab_colors = {
        1: "FFE6CC",
        2: "CCECFF",
        3: "E6CCFF",
        4: "CCFFCC",
    }

    cur_d = s_dt
    while cur_d <= e_dt:
        is_sun = (cur_d.weekday() == 6)
        if is_sun and last_wk_day != -1:
            week_index += 1
        last_wk_day = cur_d.weekday()

        new_ws = wb.copy_worksheet(ws_demo)
        sname = cur_d.strftime("%d.%m.%y")
        new_ws.title = sname
        new_ws.sheet_properties.tabColor = "FF0000" if is_sun else week_tab_colors.get(week_index, "FFFFCC")

        # ย้ายลำดับแท็บให้อยู่ถัดจาก DEMO เรียงตามวันที่
        wb._sheets.remove(new_ws)
        wb._sheets.insert(insert_pos, new_ws)
        insert_pos += 1
        created_sheets.append(sname)
        cur_d += timedelta(days=1)

    # 4. อัปเดตชีต Hours (คงสีตารางและไม่ทับช่องคีย์มือ HO)
    last_emp_hrs = 250
    if ws_hrs is not None:
        last_emp_hrs = _find_last_emp_row_hours(ws_hrs)
        try:
            tot_col_idx = openpyxl.utils.column_index_from_string(tot_col)
        except Exception:
            tot_col_idx = 16

        for day_offset in range(21):
            day_col = 7 + day_offset  # G..AA
            col_date = s_dt + timedelta(days=day_offset)
            hdr_day_cell = ws_hrs.cell(2, day_col)
            hdr_wk_cell = ws_hrs.cell(3, day_col)

            if col_date <= e_dt:
                sname = col_date.strftime("%d.%m.%y")
                hdr_day_cell.value = str(col_date.day)
                hdr_day_cell.number_format = "@"
                hdr_day_cell.hyperlink = f"#'{sname}'!A1"
                hdr_wk_cell.value = EN_WEEKDAYS_SHORT[col_date.weekday()]

                is_sun = (col_date.weekday() == 6)
                hdr_fill = FILL_SUNDAY_HDR_HRS if is_sun else FILL_WEEKDAY_HDR_HRS
                hdr_day_cell.fill = hdr_fill
                hdr_wk_cell.fill = hdr_fill

                for r in range(4, last_emp_hrs + 1):
                    c_obj = ws_hrs.cell(r, day_col)
                    if is_sun:
                        c_obj.fill = FILL_AUDIT_YELLOW
                    else:
                        if _get_cell_rgb_hex(c_obj) == "FFF2CC":
                            c_obj.fill = FILL_NONE
                    cur_v = c_obj.value
                    # รักษาค่าที่คีย์มือไว้ (เช่น พนักงาน HO) เขียนสูตรเฉพาะช่องว่างหรือช่องที่เป็นสูตรอยู่แล้ว
                    if cur_v is None or (isinstance(cur_v, str) and (cur_v.strip() == "" or cur_v.strip().startswith("="))):
                        c_obj.value = (
                            f'=IF($B{r}="","",IFERROR(VLOOKUP(VALUE(RIGHT($B{r},4)),\'{sname}\'!$A:${tot_col},{tot_col_idx},0),'
                            f'IFERROR(VLOOKUP(RIGHT($B{r},4),\'{sname}\'!$A:${tot_col},{tot_col_idx},0),"")))'
                        )
            else:
                # เกินวันสิ้นสุดงวด (เช่น งวด 2 สัปดาห์): ล้างเลขวันที่และสูตรเก่าที่ชี้ไปชีตที่ถูกลบ แต่คงชื่อวันและสีตารางไว้
                hdr_day_cell.value = None
                hdr_day_cell.hyperlink = None
                hdr_wk_cell.value = EN_WEEKDAYS_SHORT[col_date.weekday()]
                for r in range(4, last_emp_hrs + 1):
                    c_obj = ws_hrs.cell(r, day_col)
                    if isinstance(c_obj.value, str) and c_obj.value.strip().startswith("="):
                        c_obj.value = None

    # 5. อัปเดตชีตหลัก (WK...) โดยไม่ล้างสีและไม่ทับ footer แถว 187+
    if ws_main is not None:
        last_emp_main = _find_last_emp_row_main(ws_main)
        ws_main["T5"].value = f"{s_dt.strftime('%d/%m/%Y')} - {e_dt.strftime('%d/%m/%Y')}"
        ws_main["AC3"].value = shift_text
        ws_main["AF3"].value = grace_text

        if s_dt.month == e_dt.month and s_dt.year == e_dt.year:
            ws_main["C5"].value = f"{EN_MONTHS_SHORT[s_dt.month]} {s_dt.year}"
        else:
            ws_main["C5"].value = f"{EN_MONTHS_SHORT[s_dt.month]} - {EN_MONTHS_SHORT[e_dt.month]} {e_dt.year}"
        ws_main["C5"].number_format = "@"

        # หัวสัปดาห์ Week 1 / 2 / 3
        w1_end = min(s_dt + timedelta(days=6), e_dt)
        ws_main["F7"].value = f"Week 1 : {s_dt.day}-{w1_end.day}/{w1_end.strftime('%m/%Y')}"
        if total_days > 7:
            w2_start = s_dt + timedelta(days=7)
            w2_end = min(s_dt + timedelta(days=13), e_dt)
            ws_main["M7"].value = f"Week 2 : {w2_start.day}-{w2_end.day}/{w2_end.strftime('%m/%Y')}"
        else:
            ws_main["M7"].value = "Week 2 :"
        if total_days > 14:
            w3_start = s_dt + timedelta(days=14)
            w3_end = min(s_dt + timedelta(days=20), e_dt)
            ws_main["T7"].value = f"Week 3 : {w3_start.day}-{w3_end.day}/{w3_end.strftime('%m/%Y')}"
        else:
            ws_main["T7"].value = "Week 3 :"

        hrs_name = ws_hrs.title if ws_hrs else "Hours"
        for day_offset in range(21):
            day_col = 6 + day_offset  # F..Z
            col_date = s_dt + timedelta(days=day_offset)
            is_sun = (col_date.weekday() == 6)

            ws_main.cell(8, day_col).value = EN_WEEKDAYS_SHORT[col_date.weekday()]
            ws_main.cell(9, day_col).value = col_date.day if col_date <= e_dt else None

            hdr_fill = FILL_SUNDAY_MAIN if is_sun else FILL_WEEKDAY_HDR_MAIN
            ws_main.cell(8, day_col).fill = hdr_fill
            ws_main.cell(9, day_col).fill = hdr_fill

            for r in range(10, last_emp_main + 1):
                cell_m = ws_main.cell(r, day_col)
                cell_m.fill = FILL_SUNDAY_MAIN if is_sun else FILL_NONE
                if col_date <= e_dt:
                    cell_m.value = (
                        f'=IF($B{r}="","",IFERROR(IF(VLOOKUP($B{r},{hrs_name}!$B$4:$AA${last_emp_hrs},{day_col},0)=0,"",'
                        f'VLOOKUP($B{r},{hrs_name}!$B$4:$AA${last_emp_hrs},{day_col},0)),""))'
                    )
                else:
                    if isinstance(cell_m.value, str) and cell_m.value.strip().startswith("="):
                        cell_m.value = None

    ok, backup_file, err_msg = _safe_save_workbook(wb, main_file, orig_drawings)
    if not ok:
        return {"success": False, "backup_file": backup_file, "error": err_msg}

    _log(f"✅ สร้างงวดใหม่สำเร็จ {len(created_sheets)} วัน ({created_sheets[0]} – {created_sheets[-1]}) พร้อมสำรองไฟล์แล้ว")
    return {
        "success": True,
        "created_sheets": created_sheets,
        "removed_sheets": removed_sheets,
        "days_count": len(created_sheets),
        "shift_text": shift_text,
        "grace_text": grace_text,
        "period_text": f"{s_dt.strftime('%d/%m/%Y')} - {e_dt.strftime('%d/%m/%Y')}",
        "backup_file": backup_file,
    }


def toggle_audit_highlight_in_workbook(main_file, mode="toggle", log_callback=None):
    """
    ไฮไลต์สีตรวจสอบข้อมูลขาดบนชีตหลัก WK... (Pure Python port ของ ToggleMissingDataHighlight):
    - สีเหลืองอ่อน (#FFF2CC): วันทำงานปกติที่ยังไม่มีชั่วโมง/ขาดสแกน
    - สีฟ้าอ่อน (#D9E1F2): พนักงาน HO รอเอกสาร PDF
    - ตรวจเทียบข้อมูลจริงจากชีตรายวันโดยตรงด้วย (ใช้ได้แม่นยำแม้ยังไม่เคยเปิด Excel กด Recalculate!)
    - mode: 'on' | 'off' | 'toggle'
    """
    def _log(msg):
        if log_callback:
            try:
                log_callback(msg)
            except Exception:
                pass

    if not main_file or not os.path.exists(main_file):
        return {"success": False, "error": "ไม่พบไฟล์ STAFF TIME ที่เลือก"}

    is_xlsm = main_file.lower().endswith(".xlsm")
    orig_drawings = extract_workbook_drawings(main_file)

    try:
        wb = openpyxl.load_workbook(main_file, keep_vba=is_xlsm)
    except Exception as e:
        return {"success": False, "error": f"ไม่สามารถเปิดไฟล์ Excel ได้: {e}"}

    ws_main = find_main_sheet(wb)
    ws_hrs = find_hours_sheet(wb)
    if ws_main is None:
        wb.close()
        return {"success": False, "error": "ไม่พบชีตหน้าแรก (WK...) ในไฟล์นี้"}

    last_emp_main = _find_last_emp_row_main(ws_main)

    # ตรวจว่าปัจจุบันเปิดโหมด Highlight อยู่หรือไม่
    is_currently_on = False
    for r in range(10, last_emp_main + 1):
        for c in range(6, 27):
            if _get_cell_rgb_hex(ws_main.cell(r, c)) in ("FFF2CC", "D9E1F2"):
                is_currently_on = True
                break
        if is_currently_on:
            break

    target_on = (not is_currently_on) if mode == "toggle" else (mode == "on")

    if not target_on:
        for c in range(6, 27):
            wk_txt = str(ws_main.cell(8, c).value or "").strip().lower()
            is_sun = (wk_txt == "sun") or (_get_cell_rgb_hex(ws_main.cell(8, c)) == "F8CBAD")
            for r in range(10, last_emp_main + 1):
                ws_main.cell(r, c).fill = FILL_SUNDAY_MAIN if is_sun else FILL_NONE
        ok, backup_file, err_msg = _safe_save_workbook(wb, main_file, orig_drawings)
        if not ok:
            return {"success": False, "backup_file": backup_file, "error": err_msg}
        _log("🧹 ปิดไฮไลต์ตรวจสอบ (Audit Highlight: OFF) และคืนสีตารางปกติเรียบร้อย")
        return {"success": True, "state": "off", "missing_count": 0, "ho_count": 0, "backup_file": backup_file}

    # โหมด ON: อ่านค่า cached จาก wb_val + สแกนชีตรายวันจริงเพื่อความแม่นยำ 100%
    try:
        wb_val = openpyxl.load_workbook(main_file, data_only=True)
    except Exception:
        wb_val = None

    policy_map = _extract_policy_map_from_hours(ws_hrs)
    sheet_map = map_workbook_sheets(wb)
    cfg = resolve_workbook_columns(wb)
    emp_id_col = cfg.get("emp_id_col", "A")
    scan_col = cfg.get("scan_col", "E")
    leave_type_col = cfg.get("leave_type_col", "F")
    checkin_col = cfg.get("checkin_col", "K")
    checkout_col = cfg.get("checkout_col", "L")
    leave_code_col = cfg.get("leave_code_col", "P")
    start_row = int(cfg.get("start_row", 2))

    # ดัชนีสถานะสมบูรณ์ของแต่ละ (day_num, emp_id) จากชีตรายวัน
    day_emp_ok = {}
    day_is_holiday = {}
    for dt, sname in sheet_map.items():
        ws_d = wb[sname]
        is_hol, _ = is_company_holiday(dt, ws_d, leave_code_col=leave_code_col)
        day_is_holiday[dt.day] = is_hol
        ok_ids = set()
        for r in range(start_row, ws_d.max_row + 1):
            eid = extract_emp_id(ws_d[f"{emp_id_col}{r}"].value)
            if not eid:
                continue
            q_val = str(ws_d[f"{leave_code_col}{r}"].value or "").strip()
            g_val = str(ws_d[f"{leave_type_col}{r}"].value or "").strip()
            has_code = q_val in ("พ", "ป", "อ", "น")
            has_in, has_out, scans, e_dec, l_dec = check_fingerprint_scans(ws_d[f"{scan_col}{r}"].value)
            l_ok = is_valid_time(ws_d[f"{checkin_col}{r}"].value)
            m_ok = is_valid_time(ws_d[f"{checkout_col}{r}"].value)
            in_ok = has_in or l_ok
            out_ok = has_out or m_ok
            if len(scans) >= 2 and e_dec is not None and l_dec is not None and (l_dec - e_dec) >= 1.0:
                in_ok = out_ok = True
            if has_code or (in_ok and out_ok) or ("มีใบแจ้งฯ" in g_val):
                ok_ids.add(eid)
        day_emp_ok[dt.day] = ok_ids

    ws_main_val = wb_val[ws_main.title] if (wb_val and ws_main.title in wb_val.sheetnames) else None

    missing_count = 0
    ho_count = 0
    for r in range(10, last_emp_main + 1):
        emp_raw = ws_main.cell(r, 2).value
        emp_id = extract_emp_id(emp_raw)
        if not emp_id:
            continue
        emp_policy = policy_map.get(emp_id) or policy_map.get(str(emp_raw or "").strip()) or ""

        for c in range(6, 27):
            day_num_raw = ws_main.cell(9, c).value
            if day_num_raw is None or str(day_num_raw).strip() == "":
                continue
            try:
                day_num = int(float(str(day_num_raw).strip()))
            except Exception:
                continue

            wk_txt = str(ws_main.cell(8, c).value or "").strip().lower()
            is_sun = (wk_txt == "sun") or (_get_cell_rgb_hex(ws_main.cell(8, c)) == "F8CBAD")
            if is_sun:
                ws_main.cell(r, c).fill = FILL_SUNDAY_MAIN
                continue

            # WFH ถือว่าครบ 8 ชม. ไม่ต้องไฮไลต์ขาด
            if emp_policy == "WFH":
                ws_main.cell(r, c).fill = FILL_NONE
                continue

            # เช็กทั้งค่า cached บนหน้าแรก และสถานะจริงในชีตรายวัน
            has_cached_val = False
            if ws_main_val is not None:
                cv = ws_main_val.cell(r, c).value
                if cv is not None:
                    s_cv = str(cv).strip()
                    if s_cv and not s_cv.startswith("#"):
                        try:
                            if float(s_cv) > 0:
                                has_cached_val = True
                        except Exception:
                            if s_cv in ("พ", "ป", "อ", "น"):
                                has_cached_val = True

            has_daily_ok = (emp_id in day_emp_ok.get(day_num, set()))
            is_missing = not (has_cached_val or has_daily_ok)

            if is_missing:
                if emp_policy == "HO":
                    ws_main.cell(r, c).fill = FILL_AUDIT_BLUE
                    ho_count += 1
                else:
                    ws_main.cell(r, c).fill = FILL_AUDIT_YELLOW
                    missing_count += 1
            else:
                ws_main.cell(r, c).fill = FILL_NONE

    if wb_val is not None:
        try:
            wb_val.close()
        except Exception:
            pass

    ok, backup_file, err_msg = _safe_save_workbook(wb, main_file, orig_drawings)
    if not ok:
        return {"success": False, "backup_file": backup_file, "error": err_msg}

    _log(f"🟡 เปิดไฮไลต์ตรวจสอบ (Audit Highlight: ON) — ช่องขาดสแกนสีเหลือง {missing_count} ช่อง | HO สีฟ้า {ho_count} ช่อง")
    return {
        "success": True,
        "state": "on",
        "missing_count": missing_count,
        "ho_count": ho_count,
        "backup_file": backup_file,
    }
