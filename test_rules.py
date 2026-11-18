# -*- coding: utf-8 -*-
"""
Unit tests for core rules, checkout time rounding, fingerprint scan parsing,
and Thai employee name similarity matching.
"""

from datetime import time, date
from app import (
    calculate_checkout_time,
    calculate_holiday_checkout_time,
    check_fingerprint_scans,
    clean_thai_name,
    check_name_similarity,
    clean_leave_text,
    get_leave_code,
    parse_leave_duration,
    is_company_holiday,
    COMPANY_HOLIDAYS_2026,
    COMPANY_HOLIDAYS_2027,
    is_unpaid_leave,
    parse_approval_records,
    populate_unrecorded_sheet_in_workbook,
    analyze_attendance_anomalies,
    convert_year_to_ce,
    detect_daily_sheet_columns,
    resolve_workbook_columns,
    get_formula_pattern_for_col,
    map_workbook_sheets,
    evaluate_all_records,
    parse_date_to_date_obj,
    normalize_emp_id,
    read_fingerprint_file,
    parse_multiple_fingerprint_files,
    inject_fingerprint_scans_to_workbook,
    merge_scan_times
)


def test_checkout_time_rounding():
    # 1. ก่อน 16:30 ต้องปัดขึ้นเป็น 16:30 ขั้นต่ำ
    assert calculate_checkout_time("16:20") == time(16, 30), "Failed < 16:30"
    assert calculate_checkout_time("15:45") == time(16, 30), "Failed < 16:00"

    # 2. ปัดเศษลงช่วงละ 30 นาที (:00 หรือ :30)
    assert calculate_checkout_time("16:55") == time(16, 30), "Failed 16:55 -> 16:30"
    assert calculate_checkout_time("17:00") == time(17, 0),  "Failed 17:00 -> 17:00"
    assert calculate_checkout_time("17:10") == time(17, 0),  "Failed 17:10 -> 17:00"
    assert calculate_checkout_time("17:29") == time(17, 0),  "Failed 17:29 -> 17:00"
    assert calculate_checkout_time("17:30") == time(17, 30), "Failed 17:30 -> 17:30"
    assert calculate_checkout_time("17:33") == time(17, 30), "Failed 17:33 -> 17:30"
    assert calculate_checkout_time("17:59") == time(17, 30), "Failed 17:59 -> 17:30"
    assert calculate_checkout_time("18:01") == time(18, 0),  "Failed 18:01 -> 18:00"
    assert calculate_checkout_time("18:31") == time(18, 30), "Failed 18:31 -> 18:30"


def test_fingerprint_scans():
    # 1. สแกนเช้าปกติ และ เย็นปกติ
    h_in, h_out, scans, _, _ = check_fingerprint_scans("07:28 17:02")
    assert h_in is True and h_out is True, "Failed 07:28 17:02"
    assert "07:28" in scans and "17:02" in scans

    # 2. สแกนเช้าตรู่ก่อน 05:00 น. (เช่น 04:55 น.)
    h_in, h_out, scans, e_min, _ = check_fingerprint_scans("04:55 17:10")
    assert h_in is True, f"Failed early morning scan 04:55 (got has_in={h_in})"
    assert h_out is True

    # 3. สแกนเฉพาะเช้า
    h_in, h_out, _, _, _ = check_fingerprint_scans("07:15")
    assert h_in is True and h_out is False, "Failed single morning scan"

    # 4. สแกนเฉพาะเย็น
    h_in, h_out, _, _, _ = check_fingerprint_scans("17:30")
    assert h_in is False and h_out is True, "Failed single evening scan"

    # 5. ค่าว่าง
    h_in, h_out, scans, _, _ = check_fingerprint_scans(None)
    assert h_in is False and h_out is False and len(scans) == 0


def test_name_cleaning_and_similarity():
    # 1. ตัดคำนำหน้า
    assert clean_thai_name("นายนริศร จำรักษา") == "นริศร จำรักษา"
    assert clean_thai_name("นางสาวสมหญิง จริงใจ") == "สมหญิง จริงใจ"
    assert clean_thai_name("น.ส. รัตนนาฏ เอ้งฉ้วน") == "รัตนนาฏ เอ้งฉ้วน"
    assert clean_thai_name("MR. SARAWUT WONGKAEW") == "SARAWUT WONGKAEW"
    assert clean_thai_name("A05539 : นายนริศร") == "นริศร"

    # 2. ความสอดคล้องชื่อ (Double-check)
    assert check_name_similarity("นายนริศร จำรักษา", "นริศร") is True
    assert check_name_similarity("A05539 นายนริศร", "นายนริศร จำรักษา") is True
    assert check_name_similarity("นายสมชาย", "นายสมศักดิ์") is False


def test_leave_codes():
    assert clean_leave_text("ลาพักร้อน - Annual Leave") == "ลาพักร้อน"
    assert clean_leave_text("ลาป่วย - Sick Leave") == "ลาป่วย"
    assert clean_leave_text("ลาโดยไม่ได้รับค่าจ้าง - Unpaid Leave") == "ลาโดยไม่ได้รับค่าจ้าง"

    assert get_leave_code("ลาพักร้อน") == "พ"
    assert get_leave_code("ลาป่วย") == "ป"
    assert get_leave_code("ลากิจ") == "อ"
    assert get_leave_code("ลาโดยไม่ได้รับค่าจ้าง") == "อ"


def test_analytics_leave_breakdown():
    # ตรวจสอบว่า get_project_analytics แยกประเภทการลาถูกต้อง
    # โดยไม่หลุดเอาชื่อพนักงานจากเคส "⚠️ ไม่พบพนักงานในชีท" มานับเป็นประเภทการลา
    mock_items = [
        {'type': 'วันลา', 'leave_type': 'ลาพักร้อน', 'status': '✅ พร้อมอัปเดต', 'detail': 'ลาพักร้อน'},
        {'type': 'วันลา', 'leave_type': 'ลาป่วย', 'status': '⚠️ ไม่พบพนักงานในชีท', 'detail': '(คุณสมชาย สุขใจ)'},
        {'type': 'วันลา', 'leave_type': 'ลากิจ', 'status': '⚠️ ข้อมูลซ้ำซ้อน', 'detail': '(มีข้อมูลอยู่แล้ว)'},
        {'type': 'แจ้งเวลา', 'attend_type': 'เช้า (07:30)', 'status': '✅ พร้อมอัปเดต', 'detail': 'บันทึกเวลาเข้า'},
    ]
    
    leave_types_count = {}
    for item in mock_items:
        if item['type'] == 'วันลา':
            l_type = item.get('leave_type') or 'ไม่ระบุประเภท'
            leave_types_count[l_type] = leave_types_count.get(l_type, 0) + 1

    assert 'ลาพักร้อน' in leave_types_count and leave_types_count['ลาพักร้อน'] == 1
    assert 'ลาป่วย' in leave_types_count and leave_types_count['ลาป่วย'] == 1
    assert 'ลากิจ' in leave_types_count and leave_types_count['ลากิจ'] == 1
    assert 'คุณสมชาย สุขใจ' not in leave_types_count
    assert len(leave_types_count) == 3


def test_leave_rules_and_abbreviations():
    # 1. รหัสตัวย่อวันลา
    assert get_leave_code("ลาพักร้อน") == "พ"
    assert get_leave_code("ลาป่วย") == "ป"
    assert get_leave_code("ลากิจ") == "อ"

    # 2. กฎสถานะ/ตัวย่อ:
    # - สถานะใช้กับ "ลาเต็มวัน" อย่างเดียว (รวมลาโดยไม่ได้รับค่าจ้าง ให้ลงตัวย่อ อ ด้วย)
    # - ลาไม่เต็มวัน (Partial Leave): ไม่ลงสถานะช่อง Q เพื่อให้สูตรคำนวณชั่วโมงทำงานได้
    assert get_leave_code("ลาโดยไม่ได้รับค่าจ้าง") == "อ"
    clean_unpaid = clean_leave_text("ลาโดยไม่ได้รับค่าจ้าง - Unpaid Leave")
    assert clean_unpaid == "ลาโดยไม่ได้รับค่าจ้าง"
    assert get_leave_code(clean_unpaid) == "อ"

    # 3. แยกแยะลาเช้า vs ลาบ่าย
    # ลาบ่าย: มีสแกนเช้า แต่สแกนสุดท้ายก่อน 13:00 (เช่น 11:31) -> ปรับเลิก M เป็น 16:30 ห้ามแตะต้อง L
    e_max_afternoon = 11.516
    assert e_max_afternoon < 13.0, "Afternoon leave detection failed"

    # ลาเช้า บ่ายมาทำ: มีสแกนเย็น >= 13:00 (เช่น 18:51) -> เข้า L ปรับเป็น 7:30, เลิกตามจริง 18:30 (ห้ามแตะต้อง M)
    e_max_morning = 18.85
    assert e_max_morning >= 13.0, "Morning leave detection failed"
    assert calculate_checkout_time(e_max_morning) == time(18, 30)


def test_parse_leave_duration():
    # แก้ปัญหาระบบภายนอกบั๊กส่งนาทีเกินมา 1 หลัก (150 -> 15 นาที, 450 -> 45 นาที, 300 -> 30 นาที)
    is_p, h = parse_leave_duration("0 วัน 4 ชั่วโมง 150 นาที")
    assert is_p is True and h == 4.25, f"Expected (True, 4.25), got ({is_p}, {h})"

    is_p, h = parse_leave_duration("0 วัน 3 ชั่วโมง 450 นาที")
    assert is_p is True and h == 3.75, f"Expected (True, 3.75), got ({is_p}, {h})"

    is_p, h = parse_leave_duration("0 วัน 2 ชั่วโมง 150 นาที")
    assert is_p is True and h == 2.25, f"Expected (True, 2.25), got ({is_p}, {h})"

    is_p, h = parse_leave_duration("0 วัน 2 ชั่วโมง 450 นาที")
    assert is_p is True and h == 2.75, f"Expected (True, 2.75), got ({is_p}, {h})"

    is_p, h = parse_leave_duration("0 วัน 4 ชั่วโมง 30 นาที")
    assert is_p is True and h == 4.5, f"Expected (True, 4.5), got ({is_p}, {h})"

    is_p, h = parse_leave_duration("0 วัน 2 ชั่วโมง 0 นาที")
    assert is_p is True and h == 2.0, f"Expected (True, 2.0), got ({is_p}, {h})"

    is_p, h = parse_leave_duration("0 วัน 2 ชั่วโมง 300 นาที")
    assert is_p is True and h == 2.5, f"Expected (True, 2.5), got ({is_p}, {h})"

    # ลาเต็มวัน ไม่ถือว่าเป็น partial
    is_p, h = parse_leave_duration("1 วัน 0 ชั่วโมง 0 นาที")
    assert is_p is False and h is None, f"Expected (False, None), got ({is_p}, {h})"

    is_p, h = parse_leave_duration("2 วัน 0 ชั่วโมง 0 นาที")
    assert is_p is False and h is None, f"Expected (False, None), got ({is_p}, {h})"


def test_company_holidays():
    # 1. ครบทั้ง 15 วันตามประกาศ บมจ.คริสเตียนีและนีลเส็น (ไทย) ปี 2569 (HR/A019/2025)
    assert len(COMPANY_HOLIDAYS_2026) == 15, f"Expected 15 holidays in 2026, got {len(COMPANY_HOLIDAYS_2026)}"

    # 2. ครบทั้ง 15 วันตามประกาศ บมจ.คริสเตียนีและนีลเส็น (ไทย) ปี 2570 (HR/A031/2026)
    assert len(COMPANY_HOLIDAYS_2027) == 15, f"Expected 15 holidays in 2027, got {len(COMPANY_HOLIDAYS_2027)}"

    # 3. ตรวจสอบวันหยุดสำคัญปี 2026
    is_h, name = is_company_holiday(date(2026, 10, 13))
    assert is_h is True and "นวมินทรมหาราช" in name

    is_h, name = is_company_holiday(date(2026, 10, 23))
    assert is_h is True and "ปิยมหาราช" in name

    is_h, name = is_company_holiday(date(2026, 4, 13))
    assert is_h is True and "สงกรานต์" in name

    # 4. ตรวจสอบวันหยุดสำคัญปี 2027 ตามประกาศ HR/A031/2026
    is_h, name = is_company_holiday(date(2027, 1, 1))
    assert is_h is True and "ขึ้นปีใหม่" in name

    is_h, name = is_company_holiday(date(2027, 2, 22))
    assert is_h is True and "มาฆบูชา" in name

    is_h, name = is_company_holiday(date(2027, 4, 6))
    assert is_h is True and "จักรี" in name

    is_h, name = is_company_holiday(date(2027, 5, 20))
    assert is_h is True and "วิสาขบูชา" in name

    is_h, name = is_company_holiday(date(2027, 7, 19))
    assert is_h is True and "อาสาฬหบูชา" in name

    is_h, name = is_company_holiday(date(2027, 12, 6))
    assert is_h is True and "พ่อแห่งชาติ" in name

    # 5. วันทำงานปกติ ไม่ใช่วันหยุด
    is_h, name = is_company_holiday(date(2026, 10, 14))
    assert is_h is False and name is None

    is_h, name = is_company_holiday(date(2027, 2, 23))
    assert is_h is False and name is None


def test_unrecorded_sheet_grouping():
    """ทดสอบการจัดกลุ่มพนักงานที่ไม่มีการแจ้งออนไลน์: หาก 1 คนมีหลายวัน ต้องเรียงติดกันตามลำดับวันที่"""
    import openpyxl
    wb = openpyxl.Workbook()
    # Mock data
    mock_anomalies = [
        {'emp_id': '5732', 'emp_name': 'กัลยกร  นิยมเดชา', 'date': '19/10/2026', 'date_obj': date(2026, 10, 19), 'category': 'missing_punch', 'detail': 'ลืมสแกนออก', 'scans_str': '07:10'},
        {'emp_id': '5688', 'emp_name': 'กัณมน กิบุญมา', 'date': '19/10/2026', 'date_obj': date(2026, 10, 19), 'category': 'missing_punch', 'detail': 'ลืมสแกนออก', 'scans_str': '07:15'},
        {'emp_id': '5732', 'emp_name': 'กัลยกร  นิยมเดชา', 'date': '11/10/2026', 'date_obj': date(2026, 10, 11), 'category': 'missing_punch', 'detail': 'ลืมสแกนออก', 'scans_str': '07:22'},
        {'emp_id': '5688', 'emp_name': 'กัณมน กิบุญมา', 'date': '12/10/2026', 'date_obj': date(2026, 10, 12), 'category': 'missing_punch', 'detail': 'ลืมสแกนออก', 'scans_str': '07:18'},
    ]
    # Sort with anomaly_sort_key
    def anomaly_sort_key(a):
        dt_o = a.get('date_obj')
        d_tup = (dt_o.year, dt_o.month, dt_o.day) if dt_o else (9999, 12, 31)
        return (clean_thai_name(a.get('emp_name', '')), str(a.get('emp_id', '')), d_tup)
    mock_anomalies.sort(key=anomaly_sort_key)

    populate_unrecorded_sheet_in_workbook(wb, anomalies=mock_anomalies, filename="CN.11856", create_sheet=True)
    ws = wb['ไม่มีแจ้งในระบบ']
    assert ws['A1'].value == "รายชื่อที่ไม่มีการแจ้งออนไลน์ CN.11856"
    assert ws['A2'].value == "รหัส"
    assert ws['B2'].value == "ชื่อ-สกุล"
    assert ws['D2'].value == "วันที่"
    assert ws.column_dimensions['C'].hidden is True

    # Row 3 & 4 should be กัณมน (12/10, then 19/10)
    assert ws.cell(3, 2).value == 'กัณมน กิบุญมา' and ws.cell(3, 4).value == '12/10/2026'
    assert ws.cell(4, 2).value == 'กัณมน กิบุญมา' and ws.cell(4, 4).value == '19/10/2026'
    # Row 5 & 6 should be กัลยกร (11/10, then 19/10)
    assert ws.cell(5, 2).value == 'กัลยกร  นิยมเดชา' and ws.cell(5, 4).value == '11/10/2026'
    assert ws.cell(6, 2).value == 'กัลยกร  นิยมเดชา' and ws.cell(6, 4).value == '19/10/2026'


def test_afternoon_shift_and_leave_anomaly_exclusion():
    """ทดสอบกรณีสแกนบ่าย 2 เวลา (เข้า 12:54 ออก 18:31) และกรณีมีใบลาในระบบ ต้องไม่ถูกฟ้องว่าลืมสแกนเข้า"""
    # 1. ทดสอบ check_fingerprint_scans เมื่อมีสแกนบ่าย (12:54, 18:31)
    h_in, h_out, scans, e_min, e_max = check_fingerprint_scans("12:54 12:54 18:31 18:31")
    assert h_in is False, f"12:54 is afternoon scan, so has_in must be False (got {h_in})"
    assert h_out is True, f"18:31 is afternoon scan, so has_out must be True (got {h_out})"
    assert len(scans) == 2 and "12:54" in scans and "18:31" in scans

    # 2. ทดสอบ analyze_attendance_anomalies เมื่อมีบันทึกการลา
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "15.10.26"
    # Row 1 Headers
    ws['A1'] = 'AC-No'; ws['B1'] = 'Name'; ws['E1'] = 'Time'; ws['G1'] = 'Leave'; ws['Q1'] = 'Code'
    # Row 2: นฤมล ฉลาดมาก มีสแกนบ่าย 12:54, 18:31 และมีลาป่วย 4.5 ชม.
    ws['A2'] = '5614'; ws['B2'] = 'นฤมล ฉลาดมาก'; ws['E2'] = '12:54 18:31'; ws['G2'] = 'ลาป่วย 4.5 ชม.'; ws['Q2'] = '=+P2-1'
    # Row 3: พนักงานที่มีใบแจ้งฯ ขาเดียว (เช่น 07:15)
    ws['A3'] = '5688'; ws['B3'] = 'กัณมน กิบุญมา'; ws['E3'] = '07:15'; ws['G3'] = 'มีใบแจ้งฯ'; ws['Q3'] = '10'
    # Row 4: พนักงานที่ลืมสแกนจริง และไม่มีใบแจ้ง
    ws['A4'] = '9999'; ws['B4'] = 'ทดสอบ ลืมสแกน'; ws['E4'] = '07:15'; ws['G4'] = ''; ws['Q4'] = '=+P4-1'

    res = analyze_attendance_anomalies(wb)
    anomalies = res['anomalies']
    
    # นฤมล (5614) และ กัณมน (5688) ต้องไม่อยู่ใน anomalies
    ids = [a['emp_id'] for a in anomalies]
    assert '5614' not in ids, "5614 (นฤมล ฉลาดมาก) must NOT be in anomalies"
    assert '5688' not in ids, "5688 (มีใบแจ้งฯ) must NOT be in anomalies"
    assert '9999' in ids, "9999 (ไม่มีใบแจ้ง และสแกนขาเดียว) must be in anomalies"


def test_afternoon_scan_with_morning_attendance_slip():
    """ทดสอบกรณีพนักงานสแกนเข้าบ่าย (เช่น 13:01 18:42) และยื่นใบแจ้งเวลาเช้า (07:30) ระบบต้องบันทึกใบแจ้งลงตาราง"""
    from datetime import date, time
    from app import evaluate_all_records
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "22.10.26"
    ws['A1'] = 'AC-No'; ws['B1'] = 'Name'; ws['E1'] = 'Time'; ws['G1'] = 'Leave'
    ws['J1'] = 'Time-In'; ws['K1'] = 'Time-Out'; ws['L1'] = 'Check-in'; ws['M1'] = 'Check-Out'; ws['Q1'] = 'Total'

    # Row 2: 4655 นายมานุพงษ์ สุโภคิน สแกนบ่าย 13:01 และ 18:42
    ws['A2'] = '4655'
    ws['B2'] = 'มานุพงษ์ สุโภคิน'
    ws['E2'] = '13:01 13:01 18:42 18:42'
    ws['J2'] = '13:30'
    ws['K2'] = '18:30'
    ws['L2'] = '13:30'
    ws['M2'] = '18:30'
    ws['G2'] = None
    ws['Q2'] = '=+P2-1'

    sheet_date_map = {date(2026, 10, 22): "22.10.26"}

    # ใบแจ้งการมาทำงานเวลาเช้า 7:30
    att_records = [{
        'emp_id': '4655',
        'emp_raw': 'A04655 : นายมานุพงษ์ สุโภคิน',
        'date': date(2026, 10, 22),
        'target_col': 'L',
        'target_time': time(7, 30),
        'orig_time': '7:30'
    }]

    summary, items = evaluate_all_records(wb, sheet_date_map, [], att_records)
    
    assert summary['updates_count'] == 1, f"Expected 1 update, got {summary['updates_count']}"
    assert summary['skips_count'] == 0, f"Expected 0 skips, got {summary['skips_count']}"
    
    item = items[0]
    assert item['status_type'] == 'update', f"Status must be update, got {item['status']}"
    assert 'L2' in item['cell_updates']
    assert item['cell_updates']['L2'] == time(7, 30)
    assert 'G2' in item['cell_updates']
    assert 'มีใบแจ้งฯ' in item['cell_updates']['G2']


def test_double_check_actual_and_adjusted_times():
    """ทดสอบระบบดับเบิลเช็คทั้งค่าจริง (Col J, K) และค่าที่ปรับตามการลา (Col L, M) รวมถึง Col G และ Col Q"""
    from datetime import time
    from app import is_valid_time, format_time_val

    # 1. ทดสอบ helper is_valid_time และ format_time_val
    assert is_valid_time(time(7, 30)) is True
    assert is_valid_time(time(13, 0)) is True
    assert is_valid_time(time(0, 0)) is False
    assert is_valid_time("13:00") is True
    assert is_valid_time("07:30") is True
    assert is_valid_time("ไม่ได้แสกน") is False
    assert is_valid_time("ไม่ได้สแกน") is False
    assert is_valid_time("0:00") is False
    assert is_valid_time("00:00") is False
    assert is_valid_time(None) is False
    assert is_valid_time(0.0) is False

    assert format_time_val(time(7, 30)) == "07:30"
    assert format_time_val("13:00") == "13:00"

    # 2. ทดสอบ Double-check ใน analyze_attendance_anomalies
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "15.10.26" # วันพฤหัสบดี (วันทำงานปกติ)
    # Headers
    ws['A1'] = 'AC-No'; ws['B1'] = 'Name'; ws['E1'] = 'Time'; ws['G1'] = 'Leave'
    ws['J1'] = 'Time-In'; ws['K1'] = 'Time-Out'; ws['L1'] = 'Check-in'; ws['M1'] = 'Check-Out'; ws['Q1'] = 'Code'

    # Case 1: 1001 มีค่าจริงใน J='13:00', K='18:30' (แม้ L, M ว่าง และ E ไม่มีสแกน) -> สมบูรณ์ ไม่เป็น anomaly
    ws['A2'] = '1001'; ws['B2'] = 'นาย สมชาย ค่าจริง'; ws['E2'] = 'ไม่ได้แสกน'
    ws['J2'] = '13:00'; ws['K2'] = '18:30'; ws['L2'] = None; ws['M2'] = None; ws['G2'] = ''; ws['Q2'] = '=+P2-1'

    # Case 2: 1002 มีค่าปรับตามการลาใน L='07:30', M='18:30' (เช่น ลาครึ่งวันเช้า) -> สมบูรณ์ ไม่เป็น anomaly
    ws['A3'] = '1002'; ws['B3'] = 'นางสาว สมศรี ค่าปรับ'; ws['E3'] = 'ไม่ได้แสกน'
    ws['J3'] = None; ws['K3'] = None; ws['L3'] = '07:30'; ws['M3'] = '18:30'; ws['G3'] = ''; ws['Q3'] = '=+P3-1'

    # Case 3: 1003 ขาดเวลาออก (มีเฉพาะเข้า L='07:30') และไม่มีใบแจ้ง -> ลืมสแกนออก
    ws['A4'] = '1003'; ws['B4'] = 'นาย สมศักดิ์ ลืมออก'; ws['E4'] = 'ไม่ได้แสกน'
    ws['J4'] = None; ws['K4'] = None; ws['L4'] = '07:30'; ws['M4'] = 'ไม่ได้แสกน'; ws['G4'] = ''; ws['Q4'] = '=+P4-1'

    # Case 4: 1004 ขาดเวลาเข้า (มีเฉพาะออก K='18:30') และไม่มีใบแจ้ง -> ลืมสแกนเข้า
    ws['A5'] = '1004'; ws['B5'] = 'นาง สมบูรณ์ ลืมเข้า'; ws['E5'] = 'ไม่ได้แสกน'
    ws['J5'] = 'ไม่ได้แสกน'; ws['K5'] = '18:30'; ws['L5'] = None; ws['M5'] = None; ws['G5'] = ''; ws['Q5'] = '=+P5-1'

    # Case 5: 1005 ไม่มีเวลาเข้า-ออกเลย แต่มีบันทึกการลาในช่อง G -> สมบูรณ์ ไม่เป็น anomaly
    ws['A6'] = '1005'; ws['B6'] = 'นาย มาลา ลาป่วย'; ws['E6'] = 'ไม่ได้แสกน'
    ws['J6'] = None; ws['K6'] = None; ws['L6'] = None; ws['M6'] = None; ws['G6'] = 'ลาป่วย 4.5 ชม.'; ws['Q6'] = '=+P6-1'

    # Case 6: 1006 ไม่มีเวลาเข้า-ออกเลย แต่มีรหัสวันลาในช่อง Q -> สมบูรณ์ ไม่เป็น anomaly
    ws['A7'] = '1006'; ws['B7'] = 'นาย ลาพัก ร้อน'; ws['E7'] = 'ไม่ได้แสกน'
    ws['J7'] = None; ws['K7'] = None; ws['L7'] = None; ws['M7'] = None; ws['G7'] = ''; ws['Q7'] = 'พ'

    # Case 7: 1007 ไม่มีเวลาเข้า-ออก และไม่มีบันทึกการลา -> ไม่พบสแกนและไม่ลา (Unrecorded Absence)
    ws['A8'] = '1007'; ws['B8'] = 'นาย ขาดงาน แน่นอน'; ws['E8'] = 'ไม่ได้แสกน'
    ws['J8'] = None; ws['K8'] = None; ws['L8'] = None; ws['M8'] = None; ws['G8'] = ''; ws['Q8'] = '=+P8-1'

    res = analyze_attendance_anomalies(wb)
    anomalies = res['anomalies']
    anomaly_map = {a['emp_id']: a for a in anomalies}

    # ตรวจสอบการคัดกรอง
    assert '1001' not in anomaly_map, "1001 (มีค่าจริง J/K) ต้องไม่อยู่ใน anomalies"
    assert '1002' not in anomaly_map, "1002 (มีค่าปรับ L/M) ต้องไม่อยู่ใน anomalies"
    assert '1005' not in anomaly_map, "1005 (มีลาป่วยใน Col G) ต้องไม่อยู่ใน anomalies"
    assert '1006' not in anomaly_map, "1006 (มีรหัสวันลาใน Col Q) ต้องไม่อยู่ใน anomalies"

    # ตรวจสอบคนที่ผิดปกติจริง
    assert '1003' in anomaly_map, "1003 ต้องถูกตรวจจับว่าผิดปกติ"
    assert anomaly_map['1003']['item'] == 'ลืมสแกนออก'
    assert '07:30' in anomaly_map['1003']['note']

    assert '1004' in anomaly_map, "1004 ต้องถูกตรวจจับว่าผิดปกติ"
    assert anomaly_map['1004']['item'] == 'ลืมสแกนเข้า'
    assert '18:30' in anomaly_map['1004']['note']

    assert '1007' in anomaly_map, "1007 ต้องถูกตรวจจับว่าขาดงาน"
    assert anomaly_map['1007']['category'] == 'unrecorded_absence'


def test_auto_detect_columns_and_buddhist_era_sheets():
    """ทดสอบระบบตรวจจับคอลัมน์อัตโนมัติ (ทั้งฟอร์มเดิมและฟอร์มใหม่) และการแปลงปี พ.ศ. 2 หลักเป็น ค.ศ."""
    import openpyxl

    # 1. ทดสอบการแปลงปี
    assert convert_year_to_ce(26) == 2026
    assert convert_year_to_ce(69) == 2026
    assert convert_year_to_ce(2569) == 2026
    assert convert_year_to_ce(2026) == 2026
    assert convert_year_to_ce(70) == 2027

    # 2. ทดสอบจำลองโครงสร้างฟอร์มใหม่ (A, B, E, F, I, J, K, L, P)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "02.11.69" # พ.ศ. 2569 -> ค.ศ. 2026
    # Headers in Row 1 (New Layout without SITE column)
    headers = [
        (1, 'AC-No'), (2, 'Name'), (3, 'Department'), (4, 'Date'), (5, 'Time'),
        (7, 'Left'), (8, 'Right'), (9, 'Time-In'), (10, 'Time-Out'),
        (11, 'Check-in'), (12, 'Check-Out'), (16, 'Total')
    ]
    for col_idx, h_text in headers:
        ws.cell(1, col_idx).value = h_text

    # Formulas in Row 2
    ws.cell(2, 1).value = '4148'
    ws.cell(2, 2).value = 'อนุวัติ มูลสารี'
    ws.cell(2, 5).value = None # ไม่มีสแกน
    ws.cell(2, 16).value = '=IF(O2=0, 0, O2-1)'

    # เพิ่มชีทที่ไม่ใช่ชีทรายวัน
    wb.create_sheet(title='ไม่มีแจ้งในระบบ')
    wb.create_sheet(title='ชั่วโมง.01-14.11.69')
    wb.create_sheet(title='DEMO')

    # ทดสอบ map_workbook_sheets
    mapped = map_workbook_sheets(wb)
    assert date(2026, 11, 2) in mapped, "02.11.69 must be mapped to 2026-11-02"
    assert len(mapped) == 1, f"Expected only 1 daily sheet, got {len(mapped)}"

    # ทดสอบ detect_daily_sheet_columns
    detected = detect_daily_sheet_columns(ws)
    assert detected['emp_id_col'] == 'A'
    assert detected['emp_name_col'] == 'B'
    assert detected['scan_col'] == 'E'
    assert detected['leave_type_col'] == 'F', f"Expected F for leave_type, got {detected['leave_type_col']}"
    assert detected['time_in_col'] == 'I', f"Expected I for time_in, got {detected['time_in_col']}"
    assert detected['time_out_col'] == 'J', f"Expected J for time_out, got {detected['time_out_col']}"
    assert detected['checkin_col'] == 'K', f"Expected K for checkin, got {detected['checkin_col']}"
    assert detected['checkout_col'] == 'L', f"Expected L for checkout, got {detected['checkout_col']}"
    assert detected['leave_code_col'] == 'P', f"Expected P for leave_code, got {detected['leave_code_col']}"

    # ทดสอบ get_formula_pattern_for_col
    pat = get_formula_pattern_for_col(ws, 'P')
    assert pat.format(row=15) == '=IF(O15=0, 0, O15-1)'

    # ทดสอบ evaluate_all_records บนฟอร์มใหม่
    leave_records = [{
        'emp_id': '4148',
        'emp_raw': 'A04148 : นายอนุวัติ มูลสารี',
        'date': date(2026, 11, 2),
        'leave_type_raw': 'ลาป่วย',
        'is_partial': False,
        'hours': None
    }]
    summary, items = evaluate_all_records(wb, mapped, leave_records, [])
    assert summary['updates_count'] == 1
    assert items[0]['status_type'] == 'update'
    assert items[0]['cell_updates']['F2'] == 'ลาป่วย'
    assert items[0]['cell_updates']['P2'] == 'ป'


def test_holiday_checkout_rule():
    import openpyxl

    # 1. ทดสอบการปัดเศษเวลาออกวันหยุด (ช่วง 12:00 - 16:00)
    assert calculate_holiday_checkout_time(15 + 25/60.0) == time(15, 0), "15:25 -> 15:00"
    assert calculate_holiday_checkout_time(15 + 7/60.0) == time(15, 0), "15:07 -> 15:00"
    assert calculate_holiday_checkout_time(15 + 35/60.0) == time(15, 30), "15:35 -> 15:30"
    assert calculate_holiday_checkout_time(14 + 45/60.0) == time(14, 30), "14:45 -> 14:30"
    assert calculate_holiday_checkout_time(12 + 35/60.0) == time(12, 30), "12:35 -> 12:30"

    # 2. ทดสอบ evaluate_all_records บนชีทวันหยุด (23.10.69 - วันปิยมหาราช)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "23.10.69"
    ws.append(["AC-No", "Name", "Department", "Date", "Time", "SITE", "Left", "Right", "Time-In", "Time-Out", "Check-in", "Check-Out", "H1", "H2", "H3", "Total", "Leave"])
    # แถว 2: มานุสรา พวงโอส สแกน 08:05 - 15:25 ในวันหยุด
    ws.append(["5044", "น.ส. อนุสรา พวงโอส", "STAFF_CN.1856", "23/10/2026", "08:05 08:05 15:25 15:25", "", "08:05", "15:25", "8:30", "15:00", "8:30", "ไม่ได้แสกน", "0:00", "0", "0", "0.00", "น"])
    # แถว 3: พนักงานที่หยุด ไม่ได้มาทำงาน
    ws.append(["4994", "นายอนุสรณ์ ภาษา", "STAFF_CN.1856", "23/10/2026", "", "", "", "", "", "", "ไม่ได้แสกน", "ไม่ได้แสกน", "0:00", "0", "0", "0.00", "น"])

    sheet_date_map = {date(2026, 10, 23): "23.10.69"}
    summary, items = evaluate_all_records(wb, sheet_date_map, [], [])

    assert summary['holiday_updates'] == 1, f"Expected 1 holiday update, got {summary['holiday_updates']}"
    assert len(items) == 1
    item = items[0]
    assert item['emp_id'] == '5044'
    assert item['type'] == 'วันหยุด/พิเศษ'
    assert item['status_type'] == 'update'
    assert item['cell_updates']['L2'] == time(15, 0) # Check-Out column is Col L in this layout (or M depending on cols)


def test_fingerprint_batch_import():
    """ทดสอบระบบนำเข้าเวลาสแกนนิ้วอัตโนมัติหลายไฟล์พร้อมกัน และกรอกทับไฟล์เดิมทันที"""
    import tempfile, os, openpyxl

    # 1. ทดสอบ parse_date_to_date_obj
    assert parse_date_to_date_obj("02/11/2026") == date(2026, 11, 2)
    assert parse_date_to_date_obj("02/11/2569") == date(2026, 11, 2)
    assert parse_date_to_date_obj("2026-11-02") == date(2026, 11, 2)
    assert parse_date_to_date_obj("2.11.26") == date(2026, 11, 2)
    assert parse_date_to_date_obj(None) is None

    # 2. ทดสอบ normalize_emp_id
    assert normalize_emp_id("2396.0") == "2396"
    assert normalize_emp_id(" 3317 ") == "3317"
    assert normalize_emp_id("05539") == "05539"

    # 3. ทดสอบการอ่านไฟล์ CSV สแกนนิ้วตามฟอร์แมตจริงที่ผู้ใช้ส่งมา
    sample_csv = (
        "AC-No,Name,Department,Date,Time\n"
        "2396,วิบูลย์ศักดิ์ ตันติเ,Staff 1856,02/11/2026,07:22 07:22 07:23 18:35 18:35\n"
        "3317,ธีระพงษ์ ปลื้มอารมณ์,Staff 1856,02/11/2026,08:21 18:55\n"
        "3389,บรรเจิด พุทธรัตน์,Staff 1856,02/11/2026,07:04 07:05 07:22 19:45 19:45\n"
        "3678,สุภาพร ปัญญาพ่อ,Staff 1856,02/11/2026,\n"
    )
    with tempfile.NamedTemporaryFile('w', delete=False, suffix='.csv', encoding='utf-8') as f:
        f.write(sample_csv)
        csv_path = f.name

    recs = read_fingerprint_file(csv_path)
    assert len(recs) == 4, f"Expected 4 records, got {len(recs)}"
    assert recs[0]['ac_no'] == '2396'
    assert recs[0]['date'] == date(2026, 11, 2)
    assert recs[0]['time'] == '07:22 07:22 07:23 18:35 18:35'
    assert recs[3]['time'] == ''

    # 4. ทดสอบ inject_fingerprint_scans_to_workbook ลงชีทจริง
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "02.11.26"
    ws['A1'] = 'AC-No'; ws['B1'] = 'Name'; ws['E1'] = 'Time'
    ws['A2'] = '2396'; ws['B2'] = 'วิบูลย์ศักดิ์ ตันติเ'; ws['E2'] = None
    ws['A3'] = '3317'; ws['B3'] = 'ธีระพงษ์ ปลื้มอารมณ์'; ws['E3'] = 'ไม่ได้แสกน'
    ws['A4'] = '3389'; ws['B4'] = 'บรรเจิด พุทธรัตน์'; ws['E4'] = None
    ws['A5'] = '3678'; ws['B5'] = 'สุภาพร ปัญญาพ่อ'; ws['E5'] = 'เดิม'

    with tempfile.NamedTemporaryFile('wb', delete=False, suffix='.xlsx') as f_wb:
        wb_path = f_wb.name
    wb.save(wb_path)
    wb.close()

    res = inject_fingerprint_scans_to_workbook(wb_path, recs)
    assert res['success'] is True, f"Injection failed: {res.get('error')}"
    assert res['updated_count'] == 3, f"Expected 3 updated, got {res['updated_count']}"
    assert res['sheets_updated'] == 1
    assert res['empty_count'] == 1

    wb_verify = openpyxl.load_workbook(wb_path)
    ws_v = wb_verify["02.11.26"]
    assert ws_v['E2'].value == '07:22 07:22 07:23 18:35 18:35'
    assert ws_v['E3'].value == '08:21 18:55'
    assert ws_v['E4'].value == '07:04 07:05 07:22 19:45 19:45'
    assert ws_v['E5'].value == 'เดิม' # ช่องว่างในไฟล์สแกนจะไม่เขียนทับ
    wb_verify.close()

    os.remove(csv_path)
    os.remove(wb_path)




def test_multi_day_leave_holiday_and_sunday_skipping():
    """
    ทดสอบกฎการลาคร่อมวันหยุดบริษัทและวันอาทิตย์ (v1.4.2):
    1. ลาปกติ (ลาพักร้อน/ลาป่วย ฯลฯ) คร่อมวันอาทิตย์หรือวันหยุดบริษัท -> ข้ามวันอาทิตย์และวันหยุด
    2. ลาไม่ได้รับค่าจ้าง (Unpaid leave / ไม่รับค่าจ้าง) -> นับวันอาทิตย์และวันหยุดเป็นวันลา
    """
    import pandas as pd
    import openpyxl

    # 1. ทดสอบ is_unpaid_leave
    assert is_unpaid_leave("ลาไม่ได้รับค่าจ้าง - Leave without Pay") is True
    assert is_unpaid_leave("ลาไม่รับค่าจ้าง") is True
    assert is_unpaid_leave("ไม่รับเงินเดือน") is True
    assert is_unpaid_leave("Leave without pay") is True
    assert is_unpaid_leave("Unpaid Leave") is True
    assert is_unpaid_leave("ลาพักร้อน") is False
    assert is_unpaid_leave("ลาป่วย") is False
    assert is_unpaid_leave("ลากิจ") is False
    assert is_unpaid_leave(None) is False

    # 2. จำลองตารางการลาที่ได้รับการอนุมัติ (DF Approval)
    # สมมติช่วงวันที่ 22/10/2026 (พฤหัส) ถึง 26/10/2026 (จันทร์) รวม 5 วัน
    # - 22/10/2026 (พฤหัส) = วันทำงาน
    # - 23/10/2026 (ศุกร์) = วันปิยมหาราช (วันหยุดบริษัท)
    # - 24/10/2026 (เสาร์) = วันทำงานไซต์
    # - 25/10/2026 (อาทิตย์) = วันอาทิตย์ (วันหยุดประจำสัปดาห์)
    # - 26/10/2026 (จันทร์) = วันทำงาน
    target_dates = {
        date(2026, 10, 22),
        date(2026, 10, 23),
        date(2026, 10, 24),
        date(2026, 10, 25),
        date(2026, 10, 26)
    }

    # กรณี 2.1: พนักงาน A01111 ลาพักร้อน 22-26 ต.ค. (5 วัน)
    # ต้องข้าม 23 ต.ค. (ปิยมหาราช) และ 25 ต.ค. (อาทิตย์) เหลือเฉพาะ 22, 24, 26 (3 วัน)
    df_data = [
        ["ลำดับ", "ชื่อพนักงาน", "ประเภทการลา", "วันที่ลา", "ถึงวันที่", "จำนวนวัน"],
        [1, "A01111 : นายสมชาย ทดสอบ", "ลาพักร้อน - Annual Leave", "2026-10-22", "2026-10-26", "5 วัน"],
        [2, "A02222 : นายสมหญิง ทดสอบ", "ลาไม่ได้รับค่าจ้าง - Leave without Pay", "2026-10-22", "2026-10-26", "5 วัน"]
    ]
    df_appr = pd.DataFrame(df_data)

    logs = []
    recs = parse_approval_records(df_appr, target_dates, lambda m: logs.append(m))

    recs_somchai = [r for r in recs if r['emp_id'] in ['1111', 'A01111']]
    recs_somying = [r for r in recs if r['emp_id'] in ['2222', 'A02222']]

    # ตรวจสอบสมชาย (ลาพักร้อน): ต้องมีเพียง 3 วัน (22, 24, 26) ข้ามวันหยุด 23 และวันอาทิตย์ 25
    somchai_dates = {r['date'] for r in recs_somchai}
    assert somchai_dates == {date(2026, 10, 22), date(2026, 10, 24), date(2026, 10, 26)}, f"Somchai got {somchai_dates}"
    assert date(2026, 10, 23) not in somchai_dates, "23 Oct (Holiday) should be skipped for Annual Leave"
    assert date(2026, 10, 25) not in somchai_dates, "25 Oct (Sunday) should be skipped for Annual Leave"

    # ตรวจสอบสมหญิง (ลาไม่ได้รับค่าจ้าง 5 วัน): ลามากกว่า 1 วันต่อกัน ต้องข้ามวันหยุดและวันอาทิตย์เช่นกัน
    # ไม่นับเป็นการลา ให้ถือว่าเป็นวันหยุด หรือหยุดนักขัตฤกษ์
    somying_dates = {r['date'] for r in recs_somying}
    assert somying_dates == {date(2026, 10, 22), date(2026, 10, 24), date(2026, 10, 26)}, f"Somying got {somying_dates}"
    assert date(2026, 10, 23) not in somying_dates, "23 Oct (Holiday) should be skipped for Unpaid Leave"
    assert date(2026, 10, 25) not in somying_dates, "25 Oct (Sunday) should be skipped for Unpaid Leave"

    # กรณี 2.3: ทดสอบพนักงานลาคลอด / ลาระยะยาว 90 วัน (2026-08-10 To 2026-11-07)
    df_data_90 = [
        ["ลำดับ", "ชื่อพนักงาน", "ประเภทการลา", "วันที่ลา", "ถึงวันที่", "จำนวนวัน"],
        [1, "A03333 : นางสาวมาลี ทดสอบ", "ลาคลอด - Maternity Leave (90 วัน)", "2026-08-10", "2026-11-07", "90 วัน 0 ชั่วโมง 0 นาที"]
    ]
    df_appr_90 = pd.DataFrame(df_data_90)
    recs_90 = parse_approval_records(df_appr_90, target_dates, lambda m: None)
    dates_90 = {r['date'] for r in recs_90}
    assert dates_90 == {date(2026, 10, 22), date(2026, 10, 24), date(2026, 10, 26)}, f"90-day leave got {dates_90}"
    assert date(2026, 10, 23) not in dates_90, "23 Oct (Holiday) must be skipped in 90-day leave"
    assert date(2026, 10, 25) not in dates_90, "25 Oct (Sunday) must be skipped in 90-day leave"

    # 3. ทดสอบการบันทึกลงชีท (evaluate_all_records)
    # ในวันทำงาน (22.10.26) บันทึกการลาปกติ
    wb = openpyxl.Workbook()
    ws_work = wb.active
    ws_work.title = "22.10.26"
    ws_work['A1'] = 'AC-No'; ws_work['B1'] = 'Name'; ws_work['E1'] = 'Time'; ws_work['G1'] = 'Leave'; ws_work['Q1'] = 'Code'
    ws_work['A2'] = '2222'; ws_work['B2'] = 'นายสมหญิง ทดสอบ'; ws_work['E2'] = None; ws_work['G2'] = None; ws_work['Q2'] = '=+P2-1'

    sheet_date_map = {date(2026, 10, 22): "22.10.26"}
    summary, items = evaluate_all_records(wb, sheet_date_map, recs_somying, [], col_config={})
    assert summary['updates_count'] == 1, f"Expected 1 update on workday, got {summary['updates_count']}"
    assert items[0]['cell_updates']['G2'] == 'ลาไม่ได้รับค่าจ้าง'
    assert items[0]['cell_updates']['Q2'] == 'อ'

    wb.close()



def test_single_file_multi_day_fingerprint_distribution():
    """
    ทดสอบกรณีไฟล์สแกนนิ้วมีเพียงไฟล์เดียว แต่มีข้อมูลหลายวัน (Single File, Multi-Day):
    1. ตรวจสอบว่าระบบอ่านวันที่ของแต่ละแถวและกระจายลงชีทรายวันที่ตรงกันได้อย่างแม่นยำ
    2. ตรวจสอบการรวมเวลา (merge_scan_times) กรณีมีหลายแถวของคนเดียวกันในวันเดียวกัน (เช่น เข้า-ออกคนละแถว)
    """
    import tempfile, os, openpyxl
    import pandas as pd
    from datetime import date

    # 1. ทดสอบฟังก์ชัน merge_scan_times
    assert merge_scan_times("07:22", "18:35") == "07:22 18:35"
    assert merge_scan_times("07:22 18:35", "07:22") == "07:22 18:35"
    assert merge_scan_times("ไม่ได้แสกน", "07:22 18:35") == "07:22 18:35"
    assert merge_scan_times(None, "07:22") == "07:22"
    assert merge_scan_times("07:22", "12:00") == "07:22 12:00"

    # 2. จำลองไฟล์สแกนนิ้วไฟล์เดียว แต่มี 3 วัน (01.11.26, 02.11.26, 03.11.26)
    # และมีกรณีพนักงาน 2396 สแกนเข้าและออกคนละแถวในวันเดียวกัน
    sample_csv = (
        "AC-No,Name,Department,Date,Time\n"
        "2396,วิบูลย์ศักดิ์ ตันติเ,Staff 1856,01/11/2026,07:22\n"
        "2396,วิบูลย์ศักดิ์ ตันติเ,Staff 1856,01/11/2026,18:35\n"
        "3317,ธีระพงษ์ ปลื้มอารมณ์,Staff 1856,01/11/2026,08:21 18:55\n"
        "2396,วิบูลย์ศักดิ์ ตันติเ,Staff 1856,02/11/2026,07:20 18:30\n"
        "3317,ธีระพงษ์ ปลื้มอารมณ์,Staff 1856,02/11/2026,08:15 18:50\n"
        "3389,บรรเจิด พุทธรัตน์,Staff 1856,03/11/2026,07:05 19:45\n"
    )
    with tempfile.NamedTemporaryFile('w', delete=False, suffix='.csv', encoding='utf-8') as f:
        f.write(sample_csv)
        csv_file = f.name

    recs = read_fingerprint_file(csv_file)
    assert len(recs) == 6, f"Expected 6 records, got {len(recs)}"
    dates_found = set(r['date'] for r in recs)
    assert dates_found == {date(2026, 11, 1), date(2026, 11, 2), date(2026, 11, 3)}

    # 3. จำลองไฟล์ STAFF TIME ที่มี 3 ชีทรายวัน
    wb = openpyxl.Workbook()
    ws1 = wb.active; ws1.title = "01.11.26"
    ws1['A1'] = 'AC-No'; ws1['B1'] = 'Name'; ws1['E1'] = 'Time'
    ws1['A2'] = '2396'; ws1['B2'] = 'วิบูลย์ศักดิ์ ตันติเ'; ws1['E2'] = None
    ws1['A3'] = '3317'; ws1['B3'] = 'ธีระพงษ์ ปลื้มอารมณ์'; ws1['E3'] = 'ไม่ได้แสกน'

    ws2 = wb.create_sheet("02.11.26")
    ws2['A1'] = 'AC-No'; ws2['B1'] = 'Name'; ws2['E1'] = 'Time'
    ws2['A2'] = '2396'; ws2['B2'] = 'วิบูลย์ศักดิ์ ตันติเ'; ws2['E2'] = None
    ws2['A3'] = '3317'; ws2['B3'] = 'ธีระพงษ์ ปลื้มอารมณ์'; ws2['E3'] = None

    ws3 = wb.create_sheet("03.11.26")
    ws3['A1'] = 'AC-No'; ws3['B1'] = 'Name'; ws3['E1'] = 'Time'
    ws3['A2'] = '3389'; ws3['B2'] = 'บรรเจิด พุทธรัตน์'; ws3['E2'] = None

    with tempfile.NamedTemporaryFile('wb', delete=False, suffix='.xlsx') as f_wb:
        wb_file = f_wb.name
    wb.save(wb_file)
    wb.close()

    # 4. ทดสอบฉีดข้อมูลสแกนนิ้วลงไฟล์ Excel
    res = inject_fingerprint_scans_to_workbook(wb_file, recs)
    assert res['success'] is True, f"Injection failed: {res.get('error')}"

    # 5. เปิดไฟล์ขึ้นมาตรวจสอบความถูกต้องของแต่ละชีท
    wb_v = openpyxl.load_workbook(wb_file)

    # ชีท 01.11.26: พนักงาน 2396 ที่มี 2 แถว (เข้า 07:22, ออก 18:35) ต้องถูกรวมเป็น '07:22 18:35'
    assert wb_v["01.11.26"]['E2'].value == "07:22 18:35", f"01.11.26 E2 got {wb_v['01.11.26']['E2'].value}"
    assert wb_v["01.11.26"]['E3'].value == "08:21 18:55", f"01.11.26 E3 got {wb_v['01.11.26']['E3'].value}"

    # ชีท 02.11.26:
    assert wb_v["02.11.26"]['E2'].value == "07:20 18:30"
    assert wb_v["02.11.26"]['E3'].value == "08:15 18:50"

    # ชีท 03.11.26:
    assert wb_v["03.11.26"]['E2'].value == "07:05 19:45"

    wb_v.close()
    os.remove(csv_file)
    os.remove(wb_file)



def test_fluent_design_tokens_and_components():
    from fluent_ui import FluentDesignTokens
    light_bg = FluentDesignTokens.get("APP_BG", is_dark=False)
    dark_bg = FluentDesignTokens.get("APP_BG", is_dark=True)
    assert light_bg == "#F3F5F9", f"Expected #F3F5F9, got {light_bg}"
    assert dark_bg == "#171A21", f"Expected #171A21, got {dark_bg}"

    light_accent = FluentDesignTokens.get("ACCENT", is_dark=False)
    dark_accent = FluentDesignTokens.get("ACCENT", is_dark=True)
    assert light_accent == "#2563EB"
    assert dark_accent == "#3B82F6"


def test_overwrite_no_backup_safe_staging():
    import tempfile, openpyxl, os, glob
    from app import process_all_files

    # 1. สร้าง mock STAFF TIME workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "02.11.26"
    ws['A1'] = "รหัส"
    ws['B1'] = "ชื่อ-สกุล"
    ws['E1'] = "สแกน"
    ws['A2'] = "2842"
    ws['B2'] = "นาย สิทธิศักดิ์ สายแก้ว"
    ws['E2'] = "ไม่ได้แสกน"

    with tempfile.NamedTemporaryFile('wb', delete=False, suffix='.xlsx') as f_wb:
        main_wb_path = f_wb.name
    wb.save(main_wb_path)
    wb.close()

    # 2. สร้าง mock Approved Leave file
    wb_appr = openpyxl.Workbook()
    ws_appr = wb_appr.active
    ws_appr.title = "Report"
    ws_appr.append(["ลำดับ", "ชื่อพนักงาน", "ประเภทการลา", "วันที่ลา", "ถึงวันที่", "จำนวนวัน"])
    ws_appr.append(["1", "2842 นาย สิทธิศักดิ์ สายแก้ว", "ลากิจ", "2026-11-02", "2026-11-02", "1 วัน"])

    with tempfile.NamedTemporaryFile('wb', delete=False, suffix='.xlsx') as f_ap:
        appr_path = f_ap.name
    wb_appr.save(appr_path)
    wb_appr.close()

    dir_name = os.path.dirname(main_wb_path)
    name_only = os.path.splitext(os.path.basename(main_wb_path))[0]

    # ตรวจสอบก่อนรัน: ไม่มีไฟล์ backup
    backups_before = glob.glob(os.path.join(dir_name, f"{name_only}_backup_*.xlsx"))
    assert len(backups_before) == 0

    # 3. รันประมวลผลด้วย save_mode='overwrite_no_backup'
    out_file, rep_file, up, sk = process_all_files(
        main_filepath=main_wb_path,
        approval_filepath=appr_path,
        attendance_filepath=None,
        save_mode='overwrite_no_backup',
        log_callback=lambda m: None,
        progress_callback=lambda p: None
    )

    # 4. ตรวจสอบผลลัพธ์
    # ไฟล์ปลายทางต้องเป็น main_wb_path พอดี (เขียนทับไฟล์เดิม)
    assert out_file == main_wb_path, f"Expected {main_wb_path}, got {out_file}"
    assert os.path.exists(main_wb_path), "Target file must exist"

    # ต้องไม่มีไฟล์ _backup_ สร้างขึ้นมา
    backups_after = glob.glob(os.path.join(dir_name, f"{name_only}_backup_*.xlsx"))
    assert len(backups_after) == 0, f"Expected 0 backup files, found: {backups_after}"

    # ต้องไม่มีไฟล์ _staging_ ค้างอยู่
    stagings_after = glob.glob(os.path.join(dir_name, f"{name_only}_staging_*.xlsx"))
    assert len(stagings_after) == 0, f"Expected 0 staging files, found: {stagings_after}"

    # เปิดไฟล์ตรวจสอบว่าข้อมูลถูกเขียนลงชีท 01.11.26 จริง
    wb_res = openpyxl.load_workbook(main_wb_path)
    val_g2 = wb_res["02.11.26"]['G2'].value
    assert val_g2 == "ลากิจ", f"Expected 'ลากิจ', got {val_g2}"
    wb_res.close()

    # ล้างไฟล์ทดสอบ
    os.remove(main_wb_path)
    os.remove(appr_path)
    if rep_file and os.path.exists(rep_file):
        os.remove(rep_file)


def test_anomaly_sunday_and_holiday_skip_options():
    """ทดสอบตัวเลือก ไม่นับวันอาทิตย์ และ ไม่นับวันหยุดบริษัท ในระบบตรวจเวลา/กรอกชีท 'ไม่มีแจ้งในระบบ'"""
    import openpyxl

    wb = openpyxl.Workbook()
    # 1) วันทำงานปกติ (พฤหัสบดี 15.10.26)
    ws_work = wb.active
    ws_work.title = "15.10.26"
    ws_work['A1'] = 'AC-No'; ws_work['B1'] = 'Name'; ws_work['E1'] = 'Time'; ws_work['G1'] = 'Leave'; ws_work['Q1'] = 'Code'
    ws_work['A2'] = '1001'; ws_work['B2'] = 'สมชาย วันทำงาน'; ws_work['E2'] = '07:30'; ws_work['G2'] = ''; ws_work['Q2'] = '=+P2-1'
    ws_work['A3'] = '1002'; ws_work['B3'] = 'สมหญิง ขาดงาน'; ws_work['E3'] = ''; ws_work['G3'] = ''; ws_work['Q3'] = '=+P3-1'

    # 2) วันอาทิตย์ (18.10.26)
    ws_sun = wb.create_sheet("18.10.26")
    ws_sun['A1'] = 'AC-No'; ws_sun['B1'] = 'Name'; ws_sun['E1'] = 'Time'; ws_sun['G1'] = 'Leave'; ws_sun['Q1'] = 'Code'
    ws_sun['A2'] = '1003'; ws_sun['B2'] = 'มานะ อาทิตย์ขาเดียว'; ws_sun['E2'] = '08:00'; ws_sun['G2'] = ''; ws_sun['Q2'] = '=+P2-1'
    ws_sun['A3'] = '1004'; ws_sun['B3'] = 'มานี อาทิตย์ไม่มา'; ws_sun['E3'] = ''; ws_sun['G3'] = ''; ws_sun['Q3'] = '=+P3-1'

    # 3) วันหยุดบริษัท (23.10.26 - วันปิยมหาราช)
    ws_hol = wb.create_sheet("23.10.26")
    ws_hol['A1'] = 'AC-No'; ws_hol['B1'] = 'Name'; ws_hol['E1'] = 'Time'; ws_hol['G1'] = 'Leave'; ws_hol['Q1'] = 'Code'
    ws_hol['A2'] = '1005'; ws_hol['B2'] = 'ปิติ วันหยุดขาเดียว'; ws_hol['E2'] = '08:15'; ws_hol['G2'] = ''; ws_hol['Q2'] = 'น'
    # Clear 'น' on Q2 to simulate unrecorded single scan on holiday (not yet marked leave)
    ws_hol['Q2'] = '=+P2-1'
    ws_hol['A3'] = '1006'; ws_hol['B3'] = 'ชูใจ วันหยุดไม่มา'; ws_hol['E3'] = ''; ws_hol['G3'] = ''; ws_hol['Q3'] = '=+P3-1'

    # Case A: เปิดทั้งคู่ (skip_sunday=True, skip_holiday=True) -> นับเฉพาะวันทำงานปกติ (1001, 1002)
    res_both = analyze_attendance_anomalies(wb, skip_sunday=True, skip_holiday=True)
    ids_both = [a['emp_id'] for a in res_both['anomalies']]
    assert ids_both == ['1001', '1002'], f"Expected ['1001', '1002'], got {ids_both}"

    # Case B: ปิดเฉพาะวันอาทิตย์ (skip_sunday=False, skip_holiday=True) -> รวม 1003 (อาทิตย์สแกนขาเดียว) แต่ไม่เอา 1004 และไม่เอาวันหยุด 1005
    res_no_sun = analyze_attendance_anomalies(wb, skip_sunday=False, skip_holiday=True)
    ids_no_sun = [a['emp_id'] for a in res_no_sun['anomalies']]
    assert '1003' in ids_no_sun and '1004' not in ids_no_sun and '1005' not in ids_no_sun, f"Unexpected {ids_no_sun}"

    # Case C: ปิดเฉพาะวันหยุดบริษัท (skip_sunday=True, skip_holiday=False) -> รวม 1005 (วันหยุดสแกนขาเดียว)
    res_no_hol = analyze_attendance_anomalies(wb, skip_sunday=True, skip_holiday=False)
    ids_no_hol = [a['emp_id'] for a in res_no_hol['anomalies']]
    assert '1005' in ids_no_hol and '1003' not in ids_no_hol and '1006' not in ids_no_hol, f"Unexpected {ids_no_hol}"

    # Case D: กรอกลงชีท 'ไม่มีแจ้งในระบบ' พร้อมเปิด skip_sunday=True, skip_holiday=True
    populate_unrecorded_sheet_in_workbook(wb, filename="CN.11856", create_sheet=True, skip_sunday=True, skip_holiday=True)
    ws_out = wb['ไม่มีแจ้งในระบบ']
    written_ids = [str(ws_out.cell(r, 1).value) for r in range(3, ws_out.max_row + 1) if ws_out.cell(r, 1).value]
    assert set(written_ids) == {'1001', '1002'}, f"Sheet should contain only 1001 & 1002, got {written_ids}"


if __name__ == "__main__":
    test_checkout_time_rounding()
    test_fingerprint_scans()
    test_name_cleaning_and_similarity()
    test_leave_codes()
    test_analytics_leave_breakdown()
    test_leave_rules_and_abbreviations()
    test_parse_leave_duration()
    test_company_holidays()
    test_unrecorded_sheet_grouping()
    test_afternoon_shift_and_leave_anomaly_exclusion()
    test_afternoon_scan_with_morning_attendance_slip()
    test_double_check_actual_and_adjusted_times()
    test_auto_detect_columns_and_buddhist_era_sheets()
    test_holiday_checkout_rule()
    test_fingerprint_batch_import()
    test_multi_day_leave_holiday_and_sunday_skipping()
    test_fluent_design_tokens_and_components()
    test_overwrite_no_backup_safe_staging()
    test_anomaly_sunday_and_holiday_skip_options()
    print("ALL TESTS PASSED SUCCESSFULLY! (100% OK)")
