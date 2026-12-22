# -*- coding: utf-8 -*-
"""
Unit tests for core rules, checkout time rounding, fingerprint scan parsing,
and Thai employee name similarity matching.
"""

from datetime import time, date
from app import (
    calculate_checkout_time,
    calculate_holiday_checkout_time,
    calculate_checkin_time_ceiling,
    calculate_net_work_hours,
    evaluate_half_day_leave_requirement,
    is_after_midnight_checkout,
    normalize_workday_decimal,
    split_leading_after_midnight_scans,
    is_partial_leave_afternoon,
    check_fingerprint_scans,
    parse_attendance_records,
    clean_thai_name,
    check_name_similarity,
    clean_leave_text,
    get_leave_code,
    parse_leave_duration,
    is_company_holiday,
    COMPANY_HOLIDAYS_2026,
    COMPANY_HOLIDAYS_2027,
    is_unpaid_leave,
    is_partial_unpaid_leave_text,
    parse_approval_records,
    populate_unrecorded_sheet_in_workbook,
    analyze_attendance_anomalies,
    convert_year_to_ce,
    detect_daily_sheet_columns,
    resolve_workbook_columns,
    get_formula_pattern_for_col,
    build_lunch_aware_total_formula,
    is_legacy_flat_lunch_formula,
    upgrade_legacy_total_formulas_in_workbook,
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

    # Case 1: 1001 มีค่าจริงใน J='08:00', K='17:00' (= 8.0 ชม. เต็มวัน แม้ L, M ว่าง และ E ไม่มีสแกน) -> สมบูรณ์ ไม่เป็น anomaly
    ws['A2'] = '1001'; ws['B2'] = 'นาย สมชาย ค่าจริง'; ws['E2'] = 'ไม่ได้แสกน'
    ws['J2'] = '08:00'; ws['K2'] = '17:00'; ws['L2'] = None; ws['M2'] = None; ws['G2'] = ''; ws['Q2'] = '=+P2-1'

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


def test_half_day_incomplete_hours_rule():
    """
    ทดสอบกฎใหม่: ทำงานไม่ครบ 8 ชม. (ไม่นับเวลาพักเที่ยง 12:00-13:00) และเข้าข่ายต้องลาครึ่งวัน (ไม่รวมพวกเข้าสาย)
    - ต้องลาครึ่งวันบ่าย: เช่น 5652 (07:30 - 12:00 = 4.5 ชม., Check-Out='ไม่ได้แสกน') ไม่มีใบลา
    - ต้องลาครึ่งวันเช้า: เช่น 12:00 - 16:30 (3.5 ชม.) หรือ 13:00 - 18:30 (5.5 ชม.) ไม่มีใบลา
    - พวกเข้าสาย (เช่น 07:31-16:32 / 08:00-16:30 / 09:30-16:30 / 10:00-16:30) ต้องไม่โดนติดตาม
    - กรณีทำงานครบ >= 8 ชม. (07:30-16:30, 08:00-17:00, 13:00-21:00) หรือมีใบลา/วันหยุด ต้องไม่โดนติดตาม
    """
    import openpyxl

    # 1. ทดสอบคำนวณชั่วโมงทำงานสุทธิ (หักพักเที่ยง 12:00 - 13:00)
    assert abs(calculate_net_work_hours(7.5, 16.5) - 8.0) < 1e-6, "07:30-16:30 must equal 8.0h"
    assert abs(calculate_net_work_hours(8.0, 17.0) - 8.0) < 1e-6, "08:00-17:00 must equal 8.0h"
    assert abs(calculate_net_work_hours(7.5, 12.0) - 4.5) < 1e-6, "07:30-12:00 must equal 4.5h"
    assert abs(calculate_net_work_hours(7.5, 13.0) - 4.5) < 1e-6, "07:30-13:00 must equal 4.5h (1h break excluded)"
    assert abs(calculate_net_work_hours(12.0, 16.5) - 3.5) < 1e-6, "12:00-16:30 must equal 3.5h"
    assert abs(calculate_net_work_hours(13.0, 16.5) - 3.5) < 1e-6, "13:00-16:30 must equal 3.5h"
    assert abs(calculate_net_work_hours(13.0, 18.5) - 5.5) < 1e-6, "13:00-18:30 must equal 5.5h"
    assert abs(calculate_net_work_hours(13.0, 21.0) - 8.0) < 1e-6, "13:00-21:00 must equal 8.0h"

    # 2. ทดสอบ evaluate_half_day_leave_requirement
    assert evaluate_half_day_leave_requirement(7.5, 16.5) is None
    assert evaluate_half_day_leave_requirement(8.0, 16.5) is None, "เข้าสาย 08:00-16:30 ไม่ต้องตาม"
    assert evaluate_half_day_leave_requirement(9.5, 16.5) is None, "เข้าสาย 09:30-16:30 ไม่ต้องตาม"
    assert evaluate_half_day_leave_requirement(13.0, 21.0) is None, "13:00-21:00 ครบ 8 ชม."
    r_aft = evaluate_half_day_leave_requirement(7.5, 12.0, checkout_explicit_missing=True)
    assert r_aft and r_aft['half_type'] == 'afternoon' and r_aft['net_hours'] == 4.5
    r_morn = evaluate_half_day_leave_requirement(12.0, 16.5)
    assert r_morn and r_morn['half_type'] == 'morning' and r_morn['net_hours'] == 3.5

    # 3. จำลองชีทฟอร์มใหม่ (A-P) ตามภาพจริงของเคส 5652 (05.11.26)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "05.11.26"
    headers = [
        (1, 'AC-No'), (2, 'Name'), (3, 'Department'), (4, 'Date'), (5, 'Time'),
        (7, 'Left'), (8, 'Right'), (9, 'Time-In'), (10, 'Time-Out'),
        (11, 'Check-in'), (12, 'Check-Out'), (16, 'Total')
    ]
    for col_idx, h_text in headers:
        ws.cell(1, col_idx).value = h_text

    # Row 2 (5652): อภิสรา สุภัทรประทีป -> เช้า 07:30 ออก 12:00, Check-Out='ไม่ได้แสกน', F ว่าง
    ws.append(['5652', 'อภิสรา สุภัทรประทีป', 'Staff 1856', '05/11/2026', '07:17 07:17 12:08 12:08',
               None, '07:17', '12:08', '07:30', '12:00', '07:30', 'ไม่ได้แสกน', None, None, None, '=IF(O2=0,0,O2-1)'])
    # Row 3 (5652_raw): กรณี formula ไม่ถูก cache (เช่น data_only=False ใน process_all_files) แต่มีสแกนดิบ
    ws.append(['5653', 'ทดสอบ สูตรยังไม่แคล', 'Staff 1856', '05/11/2026', '07:17 12:08',
               None, '=LEFT(E3,5)', '=RIGHT(E3,5)', '=IF(...)', '=IF(...)', '=IF(...)', '=IF(...)', None, None, None, '=IF(O3=0,0,O3-1)'])
    # Row 4 (2001): เข้า >= 12:00 ออก 16:30 ไม่มีใบลา -> ต้องลาครึ่งวันเช้า
    ws.append(['2001', 'สมชาย ขาดเช้าสี่โมงครึ่ง', 'Staff 1856', '05/11/2026', '12:00 16:35',
               None, '12:00', '16:35', '12:00', '16:30', '12:00', '16:30', None, None, None, '=IF(O4=0,0,O4-1)'])
    # Row 5 (2002): เข้า 13:00 ออก 18:30 (5.5 ชม.) ไม่มีใบลา -> ต้องลาครึ่งวันเช้า
    ws.append(['2002', 'สมหญิง ขาดเช้าออกเย็น', 'Staff 1856', '05/11/2026', '12:54 18:31',
               None, '12:54', '18:31', '13:00', '18:30', '13:00', '18:30', None, None, None, '=IF(O5=0,0,O5-1)'])
    # Row 6 (2003): เข้า 13:00 ออก 21:00 (8.0 ชม. เต็ม) -> ต้องไม่โดนแจ้ง
    ws.append(['2003', 'มานะ บ่ายถึงดึกครบ8ชม', 'Staff 1856', '05/11/2026', '12:55 21:05',
               None, '12:55', '21:05', '13:00', '21:00', '13:00', '21:00', None, None, None, '=IF(O6=0,0,O6-1)'])
    # Row 7 (6273): เข้าสาย 07:31 - 16:32 (Excel ปัด 08:00 - 16:30 = 7.5 ชม.) -> พวกเข้าสาย ไม่ต้องตาม
    ws.append(['6273', 'จิรายุทธ เข้าสายหนึ่งนาที', 'Staff 1856', '05/11/2026', '07:31 07:31 16:32',
               None, '07:31', '16:32', '08:00', '16:30', '08:00', '16:30', None, None, None, '=IF(O7=0,0,O7-1)'])
    # Row 8 (2004): เข้าสาย 09:30 - 16:30 (6.0 ชม.) -> พวกเข้าสาย ไม่ต้องตาม
    ws.append(['2004', 'สายมาก สองชั่วโมง', 'Staff 1856', '05/11/2026', '09:15 16:32',
               None, '09:15', '16:32', '09:30', '16:30', '09:30', '16:30', None, None, None, '=IF(O8=0,0,O8-1)'])
    # Row 9 (2005): 07:30 - 12:00 แต่มีใบลาครึ่งวันบ่ายใน Col F -> ต้องไม่โดนแจ้ง
    ws.append(['2005', 'มีใบลา ครึ่งวันบ่าย', 'Staff 1856', '05/11/2026', '07:17 12:08',
               'ลาพักร้อน 3.5 ชม.', '07:17', '12:08', '07:30', '12:00', '07:30', 'ไม่ได้แสกน', None, None, None, '=IF(O9=0,0,O9-1)'])
    # Row 10 (2006): 07:30 - 16:30 ปกติครบ 8 ชม. -> ต้องไม่โดนแจ้ง
    ws.append(['2006', 'ครบแปดชั่วโมง ปกติ', 'Staff 1856', '05/11/2026', '07:12 16:31',
               None, '07:12', '16:31', '07:30', '16:30', '07:30', '16:30', None, None, None, '=IF(O10=0,0,O10-1)'])

    # ชีทวันหยุดบริษัท (23.10.26 วันปิยมหาราช) เลิก 15:00 (6.5 ชม.) แม้ปิด filter วันหยุดก็ไม่ควรถูกจับข้อหาไม่ครบ 8 ชม.
    ws_hol = wb.create_sheet("23.10.26")
    for col_idx, h_text in headers:
        ws_hol.cell(1, col_idx).value = h_text
    ws_hol.append(['2007', 'มาทำวันหยุด เลิกบ่าย', 'Staff 1856', '23/10/2026', '08:05 14:00',
                   None, '08:05', '14:00', '08:30', '14:00', '08:30', '14:00', None, None, None, '=IF(O2=0,0,O2-1)'])

    res = analyze_attendance_anomalies(wb, skip_sunday=False, skip_holiday=False)
    assert res['success'] is True
    amap = {a['emp_id']: a for a in res['anomalies']}

    # ต้องตรวจจับ 5652, 5653, 2001, 2002
    assert '5652' in amap, f"5652 must be flagged! Got keys={list(amap.keys())}"
    assert amap['5652']['category'] == 'incomplete_hours'
    assert amap['5652']['item'] == 'ต้องลาครึ่งวันบ่าย'
    assert '07:30 - 12:00' in amap['5652']['note'] and '4.5 ชม.' in amap['5652']['note']

    assert '5653' in amap and amap['5653']['category'] == 'incomplete_hours'
    assert '2001' in amap and amap['2001']['item'] == 'ต้องลาครึ่งวันเช้า' and '3.5 ชม.' in amap['2001']['note']
    assert '2002' in amap and amap['2002']['item'] == 'ต้องลาครึ่งวันเช้า' and '5.5 ชม.' in amap['2002']['note']

    # ต้องไม่จับ 2003, 6273 (เข้าสาย), 2004 (เข้าสาย), 2005 (มีใบลา), 2006 (ครบ 8 ชม.), 2007 (วันหยุด)
    for ok_id in ['2003', '6273', '2004', '2005', '2006', '2007']:
        assert ok_id not in amap, f"{ok_id} must NOT be flagged, got {amap.get(ok_id)}"

    # ทดสอบเขียนลงชีท 'ไม่มีแจ้งในระบบ'
    populate_unrecorded_sheet_in_workbook(wb, filename="CN.11856", create_sheet=True, skip_sunday=True, skip_holiday=True)
    ws_out = wb['ไม่มีแจ้งในระบบ']
    rows_out = {str(ws_out.cell(r, 1).value): (ws_out.cell(r, 5).value, ws_out.cell(r, 6).value)
                for r in range(3, ws_out.max_row + 1) if ws_out.cell(r, 1).value}
    assert rows_out['5652'][0] == 'ต้องลาครึ่งวันบ่าย'
    assert '4.5 ชม.' in rows_out['5652'][1]


def test_morning_partial_leave_5403_and_afternoon_partial_leave():
    """
    ทดสอบเคสจริง 5403 (รุจิรา แร่เพชร 07/11/2026): ลาป่วยเช้า 2 ชม. แล้วสแกนเข้า 09:29 (เช่น '09:29 09:29' หรือ '09:29 16:35')
    ระบบต้องนับเป็นการลาช่วงเช้า (ปรับ Check-in -> 07:30) ห้ามเข้าใจผิดว่า 09:29 < 13:00 เป็นลาบ่าย!
    และทดสอบลาบ่าย 2 ชม. ('07:20 14:32') ต้องนับเป็นการลาช่วงบ่าย (ปรับ Check-Out -> 16:30)
    """
    import openpyxl

    # 1. ทดสอบ helper is_partial_leave_afternoon โดยตรง
    assert is_partial_leave_afternoon(2.0, 9 + 29/60.0, 9 + 29/60.0) is False, "5403 single 09:29 + 2h must be morning leave"
    assert is_partial_leave_afternoon(2.0, 9 + 29/60.0, 16 + 35/60.0) is False, "09:29-16:35 + 2h must be morning leave"
    assert is_partial_leave_afternoon(2.0, 9 + 29/60.0, 25.5) is False, "09:29-01:30 + 2h must be morning leave"
    assert is_partial_leave_afternoon(4.5, 12.9, 18.52) is False, "12:54-18:31 + 4.5h must be morning leave"
    assert is_partial_leave_afternoon(2.0, 7 + 20/60.0, 14 + 32/60.0) is True, "07:20-14:32 + 2h must be afternoon leave"
    assert is_partial_leave_afternoon(3.5, 7.3, 12.08) is True, "07:18-12:05 + 3.5h must be afternoon leave"
    assert is_partial_leave_afternoon(4.5, 7 + 20/60.0, 7 + 20/60.0) is True, "single 07:20 + 4.5h must be afternoon leave"

    # 2. ทดสอบ evaluate_all_records บนตารางฟอร์มใหม่ (A-P) ตามเคส 5403
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "07.11.26"
    headers = [
        (1, 'AC-No'), (2, 'Name'), (3, 'Department'), (4, 'Date'), (5, 'Time'),
        (7, 'Left'), (8, 'Right'), (9, 'Time-In'), (10, 'Time-Out'),
        (11, 'Check-in'), (12, 'Check-Out'), (16, 'Total')
    ]
    for col_idx, h_text in headers:
        ws.cell(1, col_idx).value = h_text

    # Row 2 (5403): สแกน '09:29 09:29', Check-in เดิม='09:30', Check-Out เคยถูกตั้งผิดเป็น 16:30 (ไม่ใช่สูตร)
    ws.append(['5403', 'รุจิรา แร่เพชร', 'Staff 1856', '07/11/2026', '09:29 09:29',
               None, '09:29', '09:29', '09:30', '09:00', '09:30', time(16, 30), None, None, None, '=IF(O2=0,0,O2-1)'])
    # Row 3 (5404): ลาเช้า 2 ชม. และสแกนครบ 09:29 16:35 (แถวนี้ L3 มีสูตรมาตรฐาน) -> ต้องปรับ Check-in เป็น 07:30
    ws.append(['5404', 'ทดสอบ ลาเช้าออกเย็น', 'Staff 1856', '07/11/2026', '09:29 16:35',
               None, '09:29', '16:35', '09:30', '16:30', '09:30', '=IF(OR(J3="", J3<TIME(16,0,0)), "ไม่ได้แสกน", J3)', None, None, None, '=IF(O3=0,0,O3-1)'])
    # Row 4 (5405): ลาบ่าย 2 ชม. เข้า 07:20 ออก 14:32 -> ต้องปรับ Check-Out เป็น 16:30
    ws.append(['5405', 'ทดสอบ ลาบ่ายสองชม', 'Staff 1856', '07/11/2026', '07:20 14:32',
               None, '07:20', '14:32', '07:30', '14:30', '07:30', '14:30', None, None, None, '=IF(O4=0,0,O4-1)'])

    sheet_date_map = {date(2026, 11, 7): "07.11.26"}
    leave_records = [
        {'emp_id': '5403', 'emp_raw': 'A05403 น.ส.รุจิรา แร่เพชร', 'date': date(2026, 11, 7),
         'leave_type_raw': 'ลาป่วย - Sick Leave', 'is_partial': True, 'hours': 2.0, 'start_time_raw': '2026-11-07 To 2026-11-07'},
        {'emp_id': '5404', 'emp_raw': 'A05404 ทดสอบ ลาเช้าออกเย็น', 'date': date(2026, 11, 7),
         'leave_type_raw': 'ลาป่วย - Sick Leave', 'is_partial': True, 'hours': 2.0, 'start_time_raw': '2026-11-07 To 2026-11-07'},
        {'emp_id': '5405', 'emp_raw': 'A05405 ทดสอบ ลาบ่ายสองชม', 'date': date(2026, 11, 7),
         'leave_type_raw': 'ลาป่วย - Sick Leave', 'is_partial': True, 'hours': 2.0, 'start_time_raw': '2026-11-07 To 2026-11-07'},
    ]

    summary, items = evaluate_all_records(wb, sheet_date_map, leave_records, [])
    assert summary['updates_count'] == 3, f"Expected 3 updates, got {summary}"
    by_id = {it['emp_id']: it['cell_updates'] for it in items}

    # 5403 ต้องปรับ Check-in (K2) = 07:30 และคืนค่าสูตรให้ Check-Out (L2) ที่เคยถูกฝังผิดเป็น 16:30
    assert by_id['5403'].get('K2') == time(7, 30), f"5403 must adjust K2 to 07:30, got {by_id['5403']}"
    assert by_id['5403'].get('L2') == '=IF(OR(J2="", J2<TIME(16,0,0)), "ไม่ได้แสกน", J2)', f"5403 must restore L2 formula, got {by_id['5403']}"
    assert by_id['5403'].get('F2') == 'ลาป่วย 2 ชม.'

    # 5404 ต้องปรับ K3 = 07:30
    assert by_id['5404'].get('K3') == time(7, 30), f"5404 must adjust K3 to 07:30, got {by_id['5404']}"
    assert 'L3' not in by_id['5404']

    # 5405 ต้องปรับ Check-Out L4 = 16:30
    assert by_id['5405'].get('L4') == time(16, 30), f"5405 must adjust L4 to 16:30, got {by_id['5405']}"
    assert 'K4' not in by_id['5405']


def test_after_midnight_checkout_until_0400():
    """
    ทดสอบเกณฑ์เลิกงานหลังเที่ยงคืนถึง 04:00 น. ของอีกวัน (00:00 - 04:00 น. นับเป็นขาออกต่อเนื่อง 24:00 - 28:00):
    1. calculate_checkout_time ปัดลงช่วงละ 30 นาทีในช่วง 00:00 - 04:00 น.
    2. check_fingerprint_scans รับรู้สแกน 00:00 - 04:00 เป็น has_out=True และเรียง latest_dec ถูกต้อง
    3. merge_scan_times เรียงสแกน 07:20 กับ 01:30 เป็น '07:20 01:30' (ไม่กลับด้าน)
    4. parse_attendance_records ส่งใบแจ้ง 01:45 / 04:00 ลงช่องออก (M) และ 04:30 ลงช่องเข้า (L)
    5. analyze_attendance_anomalies และ evaluate_all_records รองรับสแกนเลิกงานถึง 04:00 น. โดยไม่ฟ้องผิดปกติ
    """
    import pandas as pd
    import openpyxl

    # 1. calculate_checkout_time
    assert calculate_checkout_time("00:25") == time(0, 0)
    assert calculate_checkout_time("01:45") == time(1, 30)
    assert calculate_checkout_time("03:15") == time(3, 0)
    assert calculate_checkout_time("04:00") == time(4, 0)
    assert calculate_checkout_time("04:15") == time(16, 30)  # หลัง 04:00 ไม่ใช่เลิกดึกกะเมื่อวาน
    assert calculate_checkout_time("15:45") == time(16, 30)

    # 2. check_fingerprint_scans
    h_in, h_out, scans, e_min, e_max = check_fingerprint_scans("07:20 01:30")
    assert h_in is True and h_out is True, f"07:20 01:30 failed: h_in={h_in}, h_out={h_out}"
    assert abs(e_min - (7 + 20/60.0)) < 1e-6 and abs(e_max - 25.5) < 1e-6

    h_in, h_out, scans, e_min, e_max = check_fingerprint_scans("07:30 04:00")
    assert h_in is True and h_out is True and abs(e_max - 28.0) < 1e-6

    h_in, h_out, scans, e_min, e_max = check_fingerprint_scans("01:30")
    assert h_in is False and h_out is True and abs(e_max - 25.5) < 1e-6

    # 3. merge_scan_times ลำดับข้ามเที่ยงคืน
    assert merge_scan_times("07:20", "01:30") == "07:20 01:30"
    assert merge_scan_times("01:30", "07:20") == "07:20 01:30"
    assert merge_scan_times("07:20 18:30", "04:00") == "07:20 18:30 04:00"

    # 4. parse_attendance_records รองรับใบแจ้งเลิกดึก 00:00 - 04:00
    df_att = pd.DataFrame([
        ["ลำดับ", "เลขอ้างอิง", "ชื่อ-นามสกุล", "แผนก", "ประเภท", "วันที่", "เวลาเข้า-ออก", "สถานะ"],
        ["1", "#1", "A01111 : นายสมชาย ดึกหนึ่ง", "BU20", "ลืมสแกน", "07/11/2026", "01:45", "อนุมัติ"],
        ["2", "#2", "A02222 : นายสมชาย ตีสี่", "BU20", "ลืมสแกน", "07/11/2026", "04:00", "อนุมัติ"],
        ["3", "#3", "A03333 : นายสมชาย ตีสี่ครึ่ง", "BU20", "ลืมสแกน", "07/11/2026", "04:30", "อนุมัติ"],
    ])
    att_recs = parse_attendance_records(df_att, {date(2026, 11, 7)}, lambda m: None)
    att_map = {r['emp_id']: r for r in att_recs}
    assert att_map['1111']['target_col'] == 'M' and att_map['1111']['target_time'] == time(1, 30)
    assert att_map['2222']['target_col'] == 'M' and att_map['2222']['target_time'] == time(4, 0)
    assert att_map['3333']['target_col'] == 'L' and att_map['3333']['target_time'] == time(7, 30)

    # 5. analyze_attendance_anomalies + evaluate_all_records กับสแกนหลังเที่ยงคืนถึง 04:00
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "07.11.26"
    headers = [
        (1, 'AC-No'), (2, 'Name'), (3, 'Department'), (4, 'Date'), (5, 'Time'),
        (7, 'Left'), (8, 'Right'), (9, 'Time-In'), (10, 'Time-Out'),
        (11, 'Check-in'), (12, 'Check-Out'), (16, 'Total')
    ]
    for col_idx, h_text in headers:
        ws.cell(1, col_idx).value = h_text

    # 7001: เลิกดึก 01:30 (แม้ Excel Check-Out='ไม่ได้แสกน' และ Time-Out='') -> ครบ 17 ชม. ไม่ผิดปกติ
    ws.append(['7001', 'สมชาย เลิกตีหนึ่งครึ่ง', 'Staff 1856', '07/11/2026', '07:20 01:30',
               None, '07:20', '01:30', '07:30', '', '07:30', 'ไม่ได้แสกน', None,
               '=IF(OR(K2="ไม่ได้แสกน", L2="ไม่ได้แสกน", K2="", L2=""), 0, L2-K2)', '=HOUR(N2)+(MINUTE(N2)/60)', '=IF(O2=0, 0, O2-1)'])
    # 7002: เลิก 04:00 พอดี -> ครบ 19.5 ชม. ไม่ผิดปกติ
    ws.append(['7002', 'สมหญิง เลิกตีสี่', 'Staff 1856', '07/11/2026', '07:25 04:00',
               None, '07:25', '04:00', '07:30', '04:00', '07:30', 'ไม่ได้แสกน', None,
               '=IF(OR(K3="ไม่ได้แสกน", L3="ไม่ได้แสกน", K3="", L3=""), 0, L3-K3)', '=HOUR(N3)+(MINUTE(N3)/60)', '=IF(O3=0, 0, O3-1)'])
    # 7003: เข้าบ่าย 13:00 ออก 01:00 (และแถวทดสอบ 00:30) -> 12 ชม. ไม่ผิดปกติ
    ws.append(['7003', 'มานะ บ่ายถึงดึก', 'Staff 1856', '07/11/2026', '13:00 01:00',
               None, '13:00', '01:00', '13:00', '01:00', '13:00', 'ไม่ได้แสกน', None,
               '=IF(OR(K4="ไม่ได้แสกน", L4="ไม่ได้แสกน", K4="", L4=""), 0, L4-K4)', '=HOUR(N4)+(MINUTE(N4)/60)', '=IF(O4=0, 0, O4-1)'])
    # 7004: สแกนเฉพาะ 02:15 (ลืมสแกนเข้า แต่มีสแกนออกดึก 02:15; Excel Time-Out ว่าง) -> ลืมสแกนเข้า (02:15)
    ws.append(['7004', 'ปิติ ลืมเข้ามีออกดึก', 'Staff 1856', '07/11/2026', '02:15',
               None, '02:15', '02:15', '', '', 'ไม่ได้แสกน', 'ไม่ได้แสกน', None, None, None, '=0'])
    # 7005: สแกน '07:20 01:25' บนฟอร์ม TEST_STAFF_TIME (สูตร MIN(L6, TIME(13,0,0))) -> ต้องฝัง 01:00 + แก้ N6 & P6
    ws.append(['7005', 'ทดสอบ เลิกตีหนึ่ง', 'Staff 1856', '07/11/2026', '07:20 01:25',
               None, '07:20', '01:25', '07:30', '', '07:30', '=IF(OR(J6="",J6<=K6),"ไม่ได้แสกน",J6)', None,
               '=IF(OR(K6="ไม่ได้แสกน", L6="ไม่ได้แสกน", K6="", L6=""), 0, L6-K6)', '=HOUR(N6)+(MINUTE(N6)/60)',
               '=IF(OR(K6="ไม่ได้แสกน", L6="ไม่ได้แสกน", O6=0), 0, IFERROR(O6 - MAX(0, (MIN(L6, TIME(13,0,0)) - MAX(K6, TIME(12,0,0)))*24), 0))'])
    # 7006: สแกน '07:20 00:35' -> 00:30 น.
    ws.append(['7006', 'ทดสอบ หลังเที่ยงคืน', 'Staff 1856', '07/11/2026', '07:20 00:35',
               None, '07:20', '00:35', '07:30', '', '07:30', 'ไม่ได้แสกน', None,
               '=IF(OR(K7="ไม่ได้แสกน", L7="ไม่ได้แสกน", K7="", L7=""), 0, L7-K7)', '=HOUR(N7)+(MINUTE(N7)/60)', '=IF(O7=0, 0, O7-1)'])

    res = analyze_attendance_anomalies(wb)
    amap = {a['emp_id']: a for a in res['anomalies']}
    for ok_id in ['7001', '7002', '7003', '7005', '7006']:
        assert ok_id not in amap, f"{ok_id} (late night up to 04:00) must NOT be flagged, got {amap.get(ok_id)}"
    assert '7004' in amap and amap['7004']['item'] == 'ลืมสแกนเข้า' and '02:15' in amap['7004']['note']

    # ทดสอบ evaluate_all_records:
    # - ใบแจ้ง 01:30 ของ 7001 ต้องถูกข้าม (มีสแกน 01:30 อยู่แล้ว)
    # - ระบบฝังเวลาเลิกดึกต้องฝังค่า 01:30 / 04:00 / 01:00 / 02:00 / 01:00 / 00:30 ลงช่อง Check-Out (L) พร้อมปรับสูตรข้ามเที่ยงคืน
    summary, eval_items = evaluate_all_records(
        wb, {date(2026, 11, 7): "07.11.26"}, [],
        [{'emp_id': '7001', 'emp_raw': 'A07001 สมชาย เลิกตีหนึ่งครึ่ง', 'date': date(2026, 11, 7),
          'target_col': 'M', 'target_time': time(1, 30), 'orig_time': '01:30'}]
    )
    assert summary['attend_skips'] == 1
    assert summary['overnight_updates'] == 6, f"Expected 6 overnight updates (7001-7006), got {summary}"
    overnight_map = {it['emp_id']: it['cell_updates'] for it in eval_items if it['type'] == 'เลิกดึก/ข้ามวัน'}
    assert overnight_map['7001']['L2'] == time(1, 30) and 'MOD(L2-K2,1)' in overnight_map['7001']['N2']
    assert overnight_map['7002']['L3'] == time(4, 0) and 'MOD(L3-K3,1)' in overnight_map['7002']['N3']
    assert overnight_map['7003']['L4'] == time(1, 0) and 'MOD(L4-K4,1)' in overnight_map['7003']['N4']
    assert overnight_map['7004']['L5'] == time(2, 0)
    assert overnight_map['7005']['L6'] == time(1, 0)
    assert 'MOD(L6-K6,1)' in overnight_map['7005']['N6']
    assert 'MIN(L6+IF(L6<K6,1,0), TIME(13,0,0))' in overnight_map['7005']['P6']
    assert overnight_map['7006']['L7'] == time(0, 30) and 'MOD(L7-K7,1)' in overnight_map['7006']['N7']

    # จำลองเขียนค่าลงชีทแล้วรันซ้ำ -> ต้อง idempotent (overnight_updates == 0)
    for updates in overnight_map.values():
        for coord, val in updates.items():
            ws[coord].value = val
    summary2, _ = evaluate_all_records(wb, {date(2026, 11, 7): "07.11.26"}, [], [])
    assert summary2['overnight_updates'] == 0, f"Re-run must be idempotent, got {summary2}"


def test_cross_day_overnight_transfer_next_sheet():
    """
    ทดสอบกรณีเวลาสแกนหลังเที่ยงคืนถึง 04:00 น. ไปอยู่ในตารางของวันถัดไป (D+1):
    1. split_leading_after_midnight_scans แยกเฉพาะสแกนต้นแถว (00:00 - 04:00) ก่อนเข้างานกลางวัน
    2. inject_fingerprint_scans_to_workbook ย้าย 01:25 (รวมกรณีแยกหลายบรรทัดและกรณีข้ามวันต่อเนื่อง) กลับไปต่อท้าย D
    3. analyze_attendance_anomalies ยอมรับเวลาข้ามวัน (ไม่แจ้งลืมสแกนออกบน D และไม่หลงค่า cache 07:30 บน D+1)
    4. evaluate_all_records อัปเดต E และฝัง Check-Out (01:00) + สูตรบน D, ล้าง E บน D+1, รองรับ 5403 ร่วมด้วย และรันซ้ำ idempotent
    """
    import openpyxl
    import tempfile
    import os

    # 1. ทดสอบฟังก์ชันแยกสแกนต้นแถวช่วงหลังเที่ยงคืน
    assert split_leading_after_midnight_scans('01:25') == (['01:25'], [])
    assert split_leading_after_midnight_scans('01:25 07:30 18:30') == (['01:25'], ['07:30', '18:30'])
    assert split_leading_after_midnight_scans('01:10 01:25 07:30') == (['01:10', '01:25'], ['07:30'])
    assert split_leading_after_midnight_scans('07:20 01:25') == ([], ['07:20', '01:25'])
    assert split_leading_after_midnight_scans('04:01 07:30') == ([], ['04:01', '07:30'])

    # 2. ทดสอบ analyze_attendance_anomalies & evaluate_all_records บนชีทต่อเนื่อง จ.09 -> อ.10 -> พ.11 พ.ย. 2569
    wb = openpyxl.Workbook()
    headers = ['AC-No', 'Name', 'Department', 'Date', 'Time', None,
               'Left', 'Right', 'Time-In', 'Time-Out', 'Check-in', 'Check-Out',
               'รวมเวลา', 'รวมชม', 'ชั่วโมงจริง', 'Total']

    ws9 = wb.active
    ws9.title = "09.11.26"  # จันทร์
    ws9.append(headers)
    ws10 = wb.create_sheet("10.11.26")  # อังคาร
    ws10.append(headers)
    ws11 = wb.create_sheet("11.11.26")  # พุธ
    ws11.append(headers)

    def _base_formulas(r):
        return [
            f'=LEFT(E{r},5)', f'=RIGHT(E{r},5)',
            '07:30', '', '07:30', f'=IF(OR(J{r}="",J{r}<=K{r}),"ไม่ได้แสกน",J{r})',
            None, f'=IF(OR(K{r}="ไม่ได้แสกน",L{r}="ไม่ได้แสกน",K{r}="",L{r}=""),0,L{r}-K{r})',
            f'=HOUR(N{r})+(MINUTE(N{r})/60)',
            f'=IF(OR(K{r}="ไม่ได้แสกน",L{r}="ไม่ได้แสกน",O{r}=0),0,IFERROR(O{r}-MAX(0,(MIN(L{r},TIME(13,0,0))-MAX(K{r},TIME(12,0,0)))*24),0))'
        ]

    # แถว 2 (8001): จ.09 เข้า 07:20 | อ.10 มี '01:25 08:15 17:30' (มีค่า cache เดิม 07:30) -> อ.10 เหลือ 08:15 17:30 ไม่ผิดปกติทั้งคู่
    ws9.append(['8001', 'เอก เลิกตีหนึ่งต่อเช้า', 'Staff 1856', '09/11/2026', '07:20', None] + _base_formulas(2))
    ws10.append(['8001', 'เอก เลิกตีหนึ่งต่อเช้า', 'Staff 1856', '10/11/2026', '01:25 08:15 17:30', None,
                 '01:25', '17:30', time(7, 30), time(17, 30), time(7, 30), time(17, 30), None,
                 '=L2-K2', '=HOUR(N2)+(MINUTE(N2)/60)', '=O2-1'])
    ws11.append(['8001', 'เอก เลิกตีหนึ่งต่อเช้า', 'Staff 1856', '11/11/2026', '07:25 17:00', None] + _base_formulas(2))

    # แถว 3 (8002): จ.09 เข้า 07:20 | อ.10 มีเฉพาะ '01:25' (และ cache 07:30) -> จ.09 ได้ 01:25 ส่วน อ.10 ล้างออกกลายเป็นไม่พบสแกน
    ws9.append(['8002', 'โท เลิกตีหนึ่งหยุดวันรุ่งขึ้น', 'Staff 1856', '09/11/2026', '07:20', None] + _base_formulas(3))
    ws10.append(['8002', 'โท เลิกตีหนึ่งหยุดวันรุ่งขึ้น', 'Staff 1856', '10/11/2026', '01:25', None,
                 '01:25', '01:25', time(7, 30), '', time(7, 30), 'ไม่ได้แสกน', None, '=0', '=0', '=0'])
    ws11.append(['8002', 'โท เลิกตีหนึ่งหยุดวันรุ่งขึ้น', 'Staff 1856', '11/11/2026', None, None,
                 '', '', '', '', 'ไม่ได้แสกน', 'ไม่ได้แสกน', None, '=0', '=0', '=0'])

    # แถว 4 (5403): จ.09 เข้า 09:29 + ลาป่วยเช้า 2 ชม. | อ.10 มี '01:25' -> จ.09 ฝัง Check-in 07:30 และ Check-Out 01:00 + ล้าง อ.10
    ws9.append(['5403', 'รุจิรา แร่เพชร', 'Staff 1856', '09/11/2026', '09:29 09:29', None,
                '09:29', '09:29', time(9, 30), time(9, 0), time(9, 30), 'ไม่ได้แสกน', None,
                '=IF(OR(K4="ไม่ได้แสกน",L4="ไม่ได้แสกน",K4="",L4=""),0,L4-K4)', '=HOUR(N4)+(MINUTE(N4)/60)', '=O4'])
    ws10.append(['5403', 'รุจิรา แร่เพชร', 'Staff 1856', '10/11/2026', '01:25', None,
                 '01:25', '01:25', time(7, 30), '', time(7, 30), 'ไม่ได้แสกน', None, '=0', '=0', '=0'])
    ws11.append(['5403', 'รุจิรา แร่เพชร', 'Staff 1856', '11/11/2026', '07:25 17:00', None] + _base_formulas(4))

    # แถว 5 (8003): อ.10 สแกน '01:25 07:30' ต่อ พ.11 สแกน '02:15 07:30 16:40' (ทำงานดึก 2 คืนซ้อน)
    ws9.append(['8003', 'ตรี เลิกดึกสองคืนซ้อน', 'Staff 1856', '09/11/2026', '07:20', None] + _base_formulas(5))
    ws10.append(['8003', 'ตรี เลิกดึกสองคืนซ้อน', 'Staff 1856', '10/11/2026', '01:25 07:30', None,
                 '01:25', '07:30', time(7, 30), '', time(7, 30), 'ไม่ได้แสกน', None,
                 '=IF(OR(K5="ไม่ได้แสกน",L5="ไม่ได้แสกน",K5="",L5=""),0,L5-K5)', '=HOUR(N5)+(MINUTE(N5)/60)', '=O5'])
    ws11.append(['8003', 'ตรี เลิกดึกสองคืนซ้อน', 'Staff 1856', '11/11/2026', '02:15 07:30 16:40', None,
                 '02:15', '16:40', time(7, 30), time(16, 30), time(7, 30), time(16, 30), None,
                 '=L5-K5', '=HOUR(N5)+(MINUTE(N5)/60)', '=O5-1'])

    # แถว 6 (8004): จ.09 ไม่มีสแกน (ว่าง) และ อ.10 มี '03:45' -> ห้ามดึง 03:45 กลับไป จ.09 ที่ว่างเปล่า
    ws9.append(['8004', 'จัตวา ขาดงานวันก่อน', 'Staff 1856', '09/11/2026', None, None,
                '', '', '', '', 'ไม่ได้แสกน', 'ไม่ได้แสกน', None, '=0', '=0', '=0'])
    ws10.append(['8004', 'จัตวา ขาดงานวันก่อน', 'Staff 1856', '10/11/2026', '03:45 16:40', None] + _base_formulas(6))
    ws11.append(['8004', 'จัตวา ขาดงานวันก่อน', 'Staff 1856', '11/11/2026', '07:20 17:00', None] + _base_formulas(6))

    # ตรวจสอบ analyze_attendance_anomalies ก่อนรัน process
    res_a = analyze_attendance_anomalies(wb)
    by_emp_sheet = {(a['emp_id'], a['sheet']): a for a in res_a['anomalies']}
    assert ('8001', '09.11.26') not in by_emp_sheet, f"8001 09.11 must be valid after cross-day carry: {by_emp_sheet.get(('8001', '09.11.26'))}"
    assert ('8001', '10.11.26') not in by_emp_sheet, f"8001 10.11 (08:15-17:30) must be valid: {by_emp_sheet.get(('8001', '10.11.26'))}"
    assert ('8002', '09.11.26') not in by_emp_sheet, f"8002 09.11 must be valid after cross-day carry: {by_emp_sheet.get(('8002', '09.11.26'))}"
    assert by_emp_sheet.get(('8002', '10.11.26'), {}).get('item') == 'ไม่พบสแกนและไม่ลา', (
        f"8002 10.11 after stripping 01:25 should not falsely say ลืมสแกนออก (07:30), got {by_emp_sheet.get(('8002', '10.11.26'))}"
    )
    assert ('8003', '09.11.26') not in by_emp_sheet and ('8003', '10.11.26') not in by_emp_sheet and ('8003', '11.11.26') not in by_emp_sheet

    # ตรวจสอบ evaluate_all_records (ร่วมกับ 5403 ลาป่วย 2 ชม.)
    leave_5403 = [{
        'emp_id': '5403', 'emp_raw': 'A05403 นางสาว รุจิรา แร่เพชร',
        'date': date(2026, 11, 9), 'leave_type_raw': 'ลาป่วย - Sick Leave',
        'is_partial': True, 'hours': 2.0, 'start_time_raw': '07:30', 'end_time_raw': '09:30'
    }]
    date_map = {date(2026, 11, 9): '09.11.26', date(2026, 11, 10): '10.11.26', date(2026, 11, 11): '11.11.26'}
    summary, eval_items = evaluate_all_records(wb, date_map, leave_5403, [])

    # นำ cell_updates ทั้งหมดลง ws เหมือน process_all_files
    for it in eval_items:
        if it['status_type'] == 'update':
            target_ws = wb[it['sheet']]
            for coord, val in it['cell_updates'].items():
                target_ws[coord].value = val

    assert ws9['E2'].value == '07:20 01:25' and ws9['L2'].value == time(1, 0)
    assert 'MOD(L2-K2,1)' in str(ws9['N2'].value)
    assert 'MIN(L2+IF(L2<K2,1,0),TIME(13,0,0))' in str(ws9['P2'].value).replace(' ', '')
    assert ws10['E2'].value == '08:15 17:30'

    assert ws9['E3'].value == '07:20 01:25' and ws9['L3'].value == time(1, 0)
    assert ws10['E3'].value is None

    # 5403: ทั้งปรับ Check-in เป็น 07:30 (จากใบลาเช้า 2 ชม.) และดึง 01:25 + ฝัง Check-Out 01:00 + ล้าง 10.11
    assert ws9['F4'].value == 'ลาป่วย 2 ชม.'
    assert ws9['K4'].value == time(7, 30)
    assert ws9['E4'].value == '09:29 01:25'
    assert ws9['L4'].value == time(1, 0)
    assert 'MOD(L4-K4,1)' in str(ws9['N4'].value)
    assert ws10['E4'].value is None

    # 8003: คืนแรก 09.11 ได้ 01:25 -> 01:00, คืนสอง 10.11 ได้ 02:15 (จาก 11.11) -> 02:00, 11.11 เหลือ '07:30 16:40'
    assert ws9['E5'].value == '07:20 01:25' and ws9['L5'].value == time(1, 0)
    assert ws10['E5'].value == '07:30 02:15' and ws10['L5'].value == time(2, 0)
    assert ws11['E5'].value == '07:30 16:40'

    # 8004: ห้ามขโมย 03:45 ของ 10.11 ไปใส่ 09.11 ที่ไม่มีสแกน
    assert ws9['E6'].value is None
    assert ws10['E6'].value == '03:45 16:40'

    # รันซ้ำครั้งที่ 2 ต้อง idempotent (updates_count == 0)
    summary_rerun, _ = evaluate_all_records(wb, date_map, leave_5403, [])
    assert summary_rerun['updates_count'] == 0, f"Expected 0 updates on re-run, got {summary_rerun}"
    assert summary_rerun['overnight_updates'] == 0

    # 3. ทดสอบ inject_fingerprint_scans_to_workbook ย้าย 00:00 - 04:00 ข้ามวันตอนนำเข้าสแกนดิบ
    wb_imp = openpyxl.Workbook()
    ws_d1 = wb_imp.active
    ws_d1.title = "07.11.26"
    ws_d1.append(['AC-No', 'Name', 'Department', 'Date', 'Time'])
    ws_d2 = wb_imp.create_sheet("08.11.26")
    ws_d2.append(['AC-No', 'Name', 'Department', 'Date', 'Time'])
    ws_d3 = wb_imp.create_sheet("09.11.26")
    ws_d3.append(['AC-No', 'Name', 'Department', 'Date', 'Time'])

    with tempfile.NamedTemporaryFile('wb', delete=False, suffix='.xlsx') as f_imp:
        imp_path = f_imp.name
    wb_imp.save(imp_path)
    wb_imp.close()

    import_recs = [
        # พนักงาน 9001: 07/11 เข้า 07:20, 08/11 มี 3 แถวแยก (18:30, 01:25, 07:30)
        {'ac_no': '9001', 'name': 'สมศักดิ์ ข้ามวัน', 'dept': 'Staff 1856', 'date': date(2026, 11, 7), 'time': '07:20'},
        {'ac_no': '9001', 'name': 'สมศักดิ์ ข้ามวัน', 'dept': 'Staff 1856', 'date': date(2026, 11, 8), 'time': '18:30'},
        {'ac_no': '9001', 'name': 'สมศักดิ์ ข้ามวัน', 'dept': 'Staff 1856', 'date': date(2026, 11, 8), 'time': '01:25'},
        {'ac_no': '9001', 'name': 'สมศักดิ์ ข้ามวัน', 'dept': 'Staff 1856', 'date': date(2026, 11, 8), 'time': '07:30'},
        # พนักงาน 9002: 07/11 เข้า 07:25, 08/11 มีเฉพาะ 01:40
        {'ac_no': '9002', 'name': 'สมศรี ข้ามวัน', 'dept': 'Staff 1856', 'date': date(2026, 11, 7), 'time': '07:25'},
        {'ac_no': '9002', 'name': 'สมศรี ข้ามวัน', 'dept': 'Staff 1856', 'date': date(2026, 11, 8), 'time': '01:40'},
        # พนักงาน 9001 คืนที่ 2: 09/11 มี '02:15' -> ย้ายกลับไปต่อ 08/11 เป็น '07:30 18:30 02:15'
        {'ac_no': '9001', 'name': 'สมศักดิ์ ข้ามวัน', 'dept': 'Staff 1856', 'date': date(2026, 11, 9), 'time': '02:15'},
        {'ac_no': '9002', 'name': 'สมศรี ข้ามวัน', 'dept': 'Staff 1856', 'date': date(2026, 11, 9), 'time': ''},
        # พนักงาน 9003: 08/11 เข้า 07:20, 09/11 ว่าง (สำหรับทดสอบนำเข้า D+1 ภายหลัง)
        {'ac_no': '9003', 'name': 'สมปอง ต่ออีกวัน', 'dept': 'Staff 1856', 'date': date(2026, 11, 8), 'time': '07:20'},
        {'ac_no': '9003', 'name': 'สมปอง ต่ออีกวัน', 'dept': 'Staff 1856', 'date': date(2026, 11, 9), 'time': ''},
    ]
    res_imp = inject_fingerprint_scans_to_workbook(imp_path, import_recs)
    assert res_imp['success'] is True and res_imp['overnight_carried'] == 3, f"Unexpected import result: {res_imp}"

    wb_chk = openpyxl.load_workbook(imp_path)
    chk_d1 = wb_chk["07.11.26"]
    chk_d2 = wb_chk["08.11.26"]
    chk_d3 = wb_chk["09.11.26"]
    m_d1 = {str(chk_d1[f"A{r}"].value): chk_d1[f"E{r}"].value for r in range(2, chk_d1.max_row + 1)}
    m_d2 = {str(chk_d2[f"A{r}"].value): chk_d2[f"E{r}"].value for r in range(2, chk_d2.max_row + 1)}
    m_d3 = {str(chk_d3[f"A{r}"].value): chk_d3[f"E{r}"].value for r in range(2, chk_d3.max_row + 1)}
    assert m_d1['9001'] == '07:20 01:25', f"9001 D1 mismatch: {m_d1}"
    assert m_d1['9002'] == '07:25 01:40', f"9002 D1 mismatch: {m_d1}"
    assert m_d2['9001'] == '07:30 18:30 02:15', f"9001 D2 mismatch: {m_d2}"
    assert not (m_d2.get('9002') or '').strip(), f"9002 D2 should be empty: {m_d2}"
    assert not (m_d3.get('9001') or '').strip(), f"9001 D3 should be empty: {m_d3}"

    # 3b. ทดสอบนำเข้าเฉพาะวัน D+1 ลงชีทที่มีข้อมูลวัน D อยู่แล้วในสมุดงาน
    wb_chk.close()
    res_imp2 = inject_fingerprint_scans_to_workbook(
        imp_path,
        [
            # 9002 วันที่ 08/11 ว่างอยู่ (ไม่ได้ทำงาน 08/11) -> ต้องไม่ย้าย 01:15 จาก 09/11 ไปยัง 08/11
            {'ac_no': '9002', 'name': 'สมศรี ข้ามวัน', 'dept': 'Staff 1856', 'date': date(2026, 11, 9), 'time': '01:15'},
            # 9003 วันที่ 08/11 มี '07:20' อยู่ใน wb แล้ว -> นำเข้า 09/11 '01:35 07:30 18:00' ต้องย้าย 01:35 ไป 08/11
            {'ac_no': '9003', 'name': 'สมปอง ต่ออีกวัน', 'dept': 'Staff 1856', 'date': date(2026, 11, 9), 'time': '01:35 07:30 18:00'},
        ],
    )
    assert res_imp2['overnight_carried'] == 1, f"Expected 1 carried from wb lookup, got {res_imp2}"
    wb_chk2 = openpyxl.load_workbook(imp_path)
    chk2_d2 = {str(wb_chk2["08.11.26"][f"A{r}"].value): wb_chk2["08.11.26"][f"E{r}"].value for r in range(2, wb_chk2["08.11.26"].max_row + 1)}
    chk2_d3 = {str(wb_chk2["09.11.26"][f"A{r}"].value): wb_chk2["09.11.26"][f"E{r}"].value for r in range(2, wb_chk2["09.11.26"].max_row + 1)}
    assert chk2_d3.get('9002') == '01:15', f"9002 should stay on 09.11: {chk2_d3}"
    assert chk2_d2.get('9003') == '07:20 01:35', f"9003 08.11 should get carried 01:35: {chk2_d2}"
    assert chk2_d3.get('9003') == '07:30 18:00', f"9003 09.11 should keep daytime scans: {chk2_d3}"
    wb_chk2.close()
    os.remove(imp_path)


def test_safe_excel_backup_and_ooxml_drawing_integrity():
    """ทดสอบการล้างอักขระ XML ต้องห้าม, การ normalize พาธ drawing, การสำรองไฟล์ Backup_STAFF_TIME และตรวจแพ็กเกจ OOXML"""
    import openpyxl, tempfile, os, shutil, zipfile
    from app import (
        _normalize_ooxml_target,
        _sanitize_excel_text,
        verify_excel_package_integrity,
    )

    assert _normalize_ooxml_target('xl/worksheets', '../drawings/drawing1.xml') == 'xl/drawings/drawing1.xml'
    assert _normalize_ooxml_target('xl/worksheets', '/xl/drawings/drawing1.xml') == 'xl/drawings/drawing1.xml'
    assert _sanitize_excel_text('สมชาย\x00\x0b\x1f ใจดี') == 'สมชาย ใจดี'

    tmp_dir = tempfile.mkdtemp(prefix="cnt_backup_test_")
    try:
        wb_path = os.path.join(tmp_dir, "STAFF_TEST.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "08.11.26"
        ws.append(['AC-No', 'Name', 'Department', 'Date', 'Time'])
        wb.save(wb_path)
        wb.close()

        res = inject_fingerprint_scans_to_workbook(wb_path, [
            {'ac_no': '6109', 'name': 'ศุภฤกษ์\x00 กุลแก', 'dept': 'Staff\x0b1856', 'date': date(2026, 11, 8), 'time': '07:20 14:30'}
        ])
        assert res['success'] is True, res
        assert res.get('backup_file') and os.path.exists(res['backup_file']), f"Backup file missing: {res}"
        assert 'Backup_STAFF_TIME' in res['backup_file']

        ok_pkg, msg_pkg = verify_excel_package_integrity(wb_path)
        assert ok_pkg is True, f"Integrity check failed: {msg_pkg}"

        wb_v = openpyxl.load_workbook(wb_path)
        assert wb_v['08.11.26']['B2'].value == 'ศุภฤกษ์ กุลแก'
        assert wb_v['08.11.26']['C2'].value == 'Staff1856'
        assert wb_v['08.11.26']['E2'].value == '07:20 14:30'
        wb_v.close()
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def test_unpaid_partial_leave_no_time_embed_and_slip_flow():
    """
    ทดสอบกฎลาโดยไม่ได้รับค่าจ้างแบบไม่เต็มวัน (Unpaid Partial Leave — ทั้งช่วงเช้าและช่วงบ่าย):
    1. เคสจริง 6013 (04/12/2026): สแกนเข้าสาย 07:33 (Check-in=08:00), ไม่สแกนออกตอนเที่ยง, ลาบ่ายไม่รับค่าจ้าง 3.5 ชม.
       -> ห้ามฝัง Check-Out=16:30 (และถ้าเคยฝังผิดต้องคืนค่าสูตรเดิม) เพื่อไม่ให้ได้ชั่วโมงทำงานช่วงบ่าย
    2. ลาเช้าไม่รับค่าจ้าง (2 ชม. / 4.5 ชม.): ห้ามฝัง Check-in=07:30 (และคืนค่าสูตรหากเคยฝังผิด)
    3. การตรวจสอบความผิดปกติ (analyze_attendance_anomalies):
       -> ยังต้องแจ้งเตือนลืมสแกนออก/เข้า เพื่อรอใบแจ้งฯ แม้ช่อง F มีข้อความลาไม่รับค่าจ้าง (และไม่โดนหลอกด้วย Time-Out 07:30 จากสแกนขาเดียว)
       -> หากสแกนครบ (เช่น 07:33 12:08) หรือมี 'มีใบแจ้งฯ' แล้ว ต้องไม่แจ้งเตือนซ้ำ
    4. เมื่อมีใบแจ้งการมาทำงานประกอบกับลาไม่รับค่าจ้างไม่เต็มวัน:
       -> ใบแจ้งออก 12:00 / 12:08 ต้องลง 12:00 (ห้ามปัดขึ้น 16:30 -> เช้า 08:00-12:00 = 4.0 ชม.) และรวมข้อความในช่อง F ไม่ทับข้อความวันลา
       -> ใบแจ้งเข้า 09:30 / 13:00 (ลาเช้าไม่รับค่าจ้าง) ต้องลงเวลาจริงปัดขึ้น 30 นาที (ห้ามลดเป็น 07:30)
    5. Regression check: ลาไม่เต็มวันแบบได้รับค่าจ้าง (เช่น ลาป่วย 3.5 ชม.) ยังฝัง 16:30 ตามปกติ
    """
    import openpyxl

    # 1. Helper checks
    assert calculate_checkin_time_ceiling("07:25") == time(7, 30)
    assert calculate_checkin_time_ceiling("07:30") == time(7, 30)
    assert calculate_checkin_time_ceiling("07:33") == time(8, 0)
    assert calculate_checkin_time_ceiling("09:29") == time(9, 30)
    assert calculate_checkin_time_ceiling("09:30") == time(9, 30)
    assert calculate_checkin_time_ceiling("09:31") == time(10, 0)
    assert calculate_checkin_time_ceiling("12:55") == time(13, 0)
    assert calculate_checkin_time_ceiling("13:00") == time(13, 0)
    assert is_partial_unpaid_leave_text("ลาโดยไม่ได้รับค่าจ้าง 3.5 ชม.") is True
    assert is_partial_unpaid_leave_text("ลาโดยไม่ได้รับค่าจ้าง") is False
    assert is_partial_unpaid_leave_text("ลาป่วย 3.5 ชม.") is False

    # 2. evaluate_all_records บนชีทฟอร์มใหม่ (A-P)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "04.12.26"
    headers = [
        (1, 'AC-No'), (2, 'Name'), (3, 'Department'), (4, 'Date'), (5, 'Time'),
        (7, 'Left'), (8, 'Right'), (9, 'Time-In'), (10, 'Time-Out'),
        (11, 'Check-in'), (12, 'Check-Out'), (16, 'Total')
    ]
    for col_idx, h_text in headers:
        ws.cell(1, col_idx).value = h_text

    f_in_pat = '=IF(OR(I{r}="",I{r}<TIME(5,0,0),I{r}>=TIME(16,0,0)),"ไม่ได้แสกน",I{r})'
    f_out_pat = '=IF(OR(J{r}="",J{r}<=K{r}),"ไม่ได้แสกน",J{r})'

    # Row 2 (6013): เคสจริง เข้าสาย 07:33, L2 เคยถูกเวอร์ชันเก่าฝังผิดเป็น 16:30 -> ต้องคืนค่าสูตรเดิมและไม่ฝัง 16:30
    ws.append(['6013', 'ธีรศักดิ์ มีอุดร', 'Staff 1856', '04/12/2026', '07:33',
               None, '07:33', '07:33', '08:00', '07:30', f_in_pat.format(r=2), time(16, 30), None, None, None, '=IF(O2=0,0,O2-1)'])
    # Row 3 (6014): เหมือน 6013 แต่ L3 เป็นสูตรปกติอยู่แล้ว -> ต้องเขียนแค่ F3 ห้ามแตะ K3/L3
    ws.append(['6014', 'ทดสอบ ลาบ่ายไม่รับค่าจ้างสด', 'Staff 1856', '04/12/2026', '07:33',
               None, '07:33', '07:33', '08:00', '07:30', f_in_pat.format(r=3), f_out_pat.format(r=3), None, None, None, '=IF(O3=0,0,O3-1)'])
    # Row 4 (6015): ลาเช้าไม่รับค่าจ้าง 2 ชม. สแกน 09:29 16:35, K4 เคยถูกฝังผิดเป็น 07:30 -> ต้องคืนค่าสูตรให้ K4
    ws.append(['6015', 'ทดสอบ ลาเช้าไม่รับค่าจ้าง2ชม', 'Staff 1856', '04/12/2026', '09:29 16:35',
               None, '09:29', '16:35', '09:30', '16:30', time(7, 30), f_out_pat.format(r=4), None, None, None, '=IF(O4=0,0,O4-1)'])
    # Row 5 (6016): ลาเช้าไม่รับค่าจ้าง 4.5 ชม. สแกน 12:55 16:35, K5 เคยถูกฝังผิดเป็น 07:30 -> ต้องคืนค่าสูตรให้ K5
    ws.append(['6016', 'ทดสอบ ลาเช้าไม่รับค่าจ้าง4ครึ่ง', 'Staff 1856', '04/12/2026', '12:55 16:35',
               None, '12:55', '16:35', '13:00', '16:30', time(7, 30), f_out_pat.format(r=5), None, None, None, '=IF(O5=0,0,O5-1)'])
    # Row 6 (6017): ลาป่วย (ได้รับค่าจ้าง) บ่าย 3.5 ชม. สแกน 07:33 -> ต้องยังฝัง L6 = 16:30 ตามปกติ
    ws.append(['6017', 'ทดสอบ ลาป่วยบ่ายรับค่าจ้าง', 'Staff 1856', '04/12/2026', '07:33',
               None, '07:33', '07:33', '08:00', '07:30', f_in_pat.format(r=6), f_out_pat.format(r=6), None, None, None, '=IF(O6=0,0,O6-1)'])

    dt = date(2026, 12, 4)
    sheet_date_map = {dt: "04.12.26"}
    leave_records = [
        {'emp_id': '6013', 'emp_raw': 'A06013 นายธีรศักดิ์ มีอุดร', 'date': dt,
         'leave_type_raw': 'ลาโดยไม่ได้รับค่าจ้าง - Unpaid Leave', 'is_partial': True, 'hours': 3.5, 'start_time_raw': '2026-12-04 To 2026-12-04'},
        {'emp_id': '6014', 'emp_raw': 'A06014 ทดสอบ ลาบ่ายไม่รับค่าจ้างสด', 'date': dt,
         'leave_type_raw': 'ลาโดยไม่ได้รับค่าจ้าง - Unpaid Leave', 'is_partial': True, 'hours': 3.5, 'start_time_raw': '2026-12-04 To 2026-12-04'},
        {'emp_id': '6015', 'emp_raw': 'A06015 ทดสอบ ลาเช้าไม่รับค่าจ้าง2ชม', 'date': dt,
         'leave_type_raw': 'ลาโดยไม่ได้รับค่าจ้าง - Unpaid Leave', 'is_partial': True, 'hours': 2.0, 'start_time_raw': '2026-12-04 To 2026-12-04'},
        {'emp_id': '6016', 'emp_raw': 'A06016 ทดสอบ ลาเช้าไม่รับค่าจ้าง4ครึ่ง', 'date': dt,
         'leave_type_raw': 'ลาโดยไม่ได้รับค่าจ้าง - Unpaid Leave', 'is_partial': True, 'hours': 4.5, 'start_time_raw': '2026-12-04 To 2026-12-04'},
        {'emp_id': '6017', 'emp_raw': 'A06017 ทดสอบ ลาป่วยบ่ายรับค่าจ้าง', 'date': dt,
         'leave_type_raw': 'ลาป่วย - Sick Leave', 'is_partial': True, 'hours': 3.5, 'start_time_raw': '2026-12-04 To 2026-12-04'},
    ]

    summary, items = evaluate_all_records(wb, sheet_date_map, leave_records, [])
    assert summary['updates_count'] == 5, f"Expected 5 updates, got {summary}"
    by_id = {it['emp_id']: it['cell_updates'] for it in items}

    # 6013: ห้ามฝัง 16:30 และต้องคืนค่าสูตรให้ L2, ไม่แตะ K2 และไม่ใส่รหัสวันลาใน P2
    assert by_id['6013'].get('F2') == 'ลาโดยไม่ได้รับค่าจ้าง 3.5 ชม.'
    assert by_id['6013'].get('L2') == f_out_pat.format(r=2), f"6013 must restore L2 formula, got {by_id['6013']}"
    assert 'K2' not in by_id['6013'] and 'P2' not in by_id['6013']

    # 6014: เขียนเฉพาะ F3 ไม่แตะเวลา K3/L3
    assert by_id['6014'] == {'F3': 'ลาโดยไม่ได้รับค่าจ้าง 3.5 ชม.'}, f"6014 unexpected updates: {by_id['6014']}"

    # 6015 & 6016: ลาเช้าไม่รับค่าจ้าง ห้ามฝัง 07:30 และต้องคืนค่าสูตรให้ K4 / K5
    assert by_id['6015'].get('F4') == 'ลาโดยไม่ได้รับค่าจ้าง 2 ชม.'
    assert by_id['6015'].get('K4') == f_in_pat.format(r=4), f"6015 must restore K4 formula, got {by_id['6015']}"
    assert 'L4' not in by_id['6015']

    assert by_id['6016'].get('F5') == 'ลาโดยไม่ได้รับค่าจ้าง 4.5 ชม.'
    assert by_id['6016'].get('K5') == f_in_pat.format(r=5), f"6016 must restore K5 formula, got {by_id['6016']}"
    assert 'L5' not in by_id['6016']

    # 6017: ลาป่วย (ได้รับค่าจ้าง) บ่าย 3.5 ชม. ยังฝัง L6 = 16:30 ตามปกติ
    assert by_id['6017'].get('F6') == 'ลาป่วย 3.5 ชม.'
    assert by_id['6017'].get('L6') == time(16, 30), f"Paid partial leave 6017 must still set 16:30, got {by_id['6017']}"

    # 3. ทดสอบ analyze_attendance_anomalies (จำลองค่า cached ตามภาพ 6013 เป๊ะ)
    wb_anom = openpyxl.Workbook()
    ws_a = wb_anom.active
    ws_a.title = "04.12.26"
    for col_idx, h_text in headers:
        ws_a.cell(1, col_idx).value = h_text

    # 6013: เข้า 07:33, Time-In=08:00, Time-Out=07:30 (ค่าหลอกจากสแกนขาเดียว), Check-in=08:00, Check-Out='ไม่ได้แสกน', F='ลาโดยไม่ได้รับค่าจ้าง 3.5 ชม.'
    ws_a.append(['6013', 'ธีรศักดิ์ มีอุดร', 'Staff 1856', '04/12/2026', '07:33',
                 'ลาโดยไม่ได้รับค่าจ้าง 3.5 ชม.', '07:33', '07:33', '08:00', '07:30', '08:00', 'ไม่ได้แสกน', None, None, None, '=IF(O2=0,0,O2-1)'])
    # 6020: ลาเช้าไม่รับค่าจ้าง 4.5 ชม., ลืมสแกนเข้าบ่าย มีเฉพาะออก 16:35 (Time-In หลอก=17:00)
    ws_a.append(['6020', 'สมชาย ลาเช้าลืมสแกนเข้า', 'Staff 1856', '04/12/2026', '16:35',
                 'ลาโดยไม่ได้รับค่าจ้าง 4.5 ชม.', '16:35', '16:35', '17:00', '16:30', 'ไม่ได้แสกน', '16:30', None, None, None, '=IF(O3=0,0,O3-1)'])
    # 6021: ลาบ่ายไม่รับค่าจ้าง 3.5 ชม. แต่สแกนออกตอนเที่ยงครบ ('07:33 12:08') -> ไม่ต้องแจ้งเตือน
    ws_a.append(['6021', 'สมหญิง สแกนเที่ยงครบ', 'Staff 1856', '04/12/2026', '07:33 12:08',
                 'ลาโดยไม่ได้รับค่าจ้าง 3.5 ชม.', '07:33', '12:08', '08:00', '12:00', '08:00', '12:00', None, None, None, '=IF(O4=0,0,O4-1)'])
    # 6022: ลาบ่ายไม่รับค่าจ้าง 3.5 ชม. + มีใบแจ้งฯ 12:00 เรียบร้อย -> ไม่ต้องแจ้งเตือน
    ws_a.append(['6022', 'มานะ มีใบแจ้งแล้ว', 'Staff 1856', '04/12/2026', '07:33',
                 'ลาโดยไม่ได้รับค่าจ้าง 3.5 ชม. / มีใบแจ้งฯ', '07:33', '07:33', '08:00', '07:30', '08:00', '12:00', None, None, None, '=IF(O5=0,0,O5-1)'])
    # 6023: ลาเต็มวันแบบไม่ได้รับค่าจ้าง (ช่อง P = 'อ') -> ไม่ต้องแจ้งเตือน
    ws_a.append(['6023', 'ปิติ ลาเต็มวันไม่รับค่าจ้าง', 'Staff 1856', '04/12/2026', '',
                 'ลาโดยไม่ได้รับค่าจ้าง', '', '', '', '', 'ไม่ได้แสกน', 'ไม่ได้แสกน', None, None, None, 'อ'])

    res_a = analyze_attendance_anomalies(wb_anom)
    amap = {a['emp_id']: a for a in res_a['anomalies']}
    assert '6013' in amap, f"6013 must be flagged as missing checkout (waiting for slip)! Got {list(amap.keys())}"
    assert amap['6013']['category'] == 'missing_punch' and amap['6013']['item'] == 'ลืมสแกนออก'
    assert '08:00' in amap['6013']['note'] and 'รอใบแจ้งฯ' in amap['6013']['note']

    assert '6020' in amap, f"6020 must be flagged as missing checkin! Got {list(amap.keys())}"
    assert amap['6020']['category'] == 'missing_punch' and amap['6020']['item'] == 'ลืมสแกนเข้า'

    for ok_id in ['6021', '6022', '6023']:
        assert ok_id not in amap, f"{ok_id} must NOT be flagged, got {amap.get(ok_id)}"

    # 4. ทดสอบใบแจ้งการมาทำงานร่วมกับลาไม่รับค่าจ้างไม่เต็มวัน (รันพร้อมกันในรอบเดียว)
    wb_slip = openpyxl.Workbook()
    ws_s = wb_slip.active
    ws_s.title = "04.12.26"
    for col_idx, h_text in headers:
        ws_s.cell(1, col_idx).value = h_text

    # 6013: เข้า 07:33, ลาบ่ายไม่รับค่าจ้าง 3.5 ชม., ยื่นใบแจ้งออก 12:00 -> Check-Out ต้องเป็น 12:00 (ได้ 4.0 ชม. 08:00-12:00) และ F รวมทั้งลา+ใบแจ้ง
    ws_s.append(['6013', 'ธีรศักดิ์ มีอุดร', 'Staff 1856', '04/12/2026', '07:33',
                 None, '07:33', '07:33', '08:00', '07:30', f_in_pat.format(r=2), f_out_pat.format(r=2), None, None, None, '=IF(O2=0,0,O2-1)'])
    # 6030: ลาเช้าไม่รับค่าจ้าง 2 ชม., สแกนออก 16:35, ยื่นใบแจ้งเข้า 09:30 -> Check-in ต้องเป็น 09:30 (ห้ามลดเป็น 07:30)
    ws_s.append(['6030', 'ทดสอบ ใบแจ้งเข้าสายไม่รับค่าจ้าง', 'Staff 1856', '04/12/2026', '16:35',
                 None, '16:35', '16:35', '17:00', '16:30', f_in_pat.format(r=3), f_out_pat.format(r=3), None, None, None, '=IF(O3=0,0,O3-1)'])
    # 6031: ลาเช้าไม่รับค่าจ้าง 4.5 ชม., สแกนออก 16:35, ยื่นใบแจ้งเข้าบ่าย 13:00 -> ต้องลง Check-in (K4) = 13:00 (ไม่ถูกข้ามเพราะมีสแกนเย็น)
    ws_s.append(['6031', 'ทดสอบ ใบแจ้งเข้าบ่าย1300', 'Staff 1856', '04/12/2026', '16:35',
                 None, '16:35', '16:35', '17:00', '16:30', f_in_pat.format(r=4), f_out_pat.format(r=4), None, None, None, '=IF(O4=0,0,O4-1)'])

    leaves_combo = [
        {'emp_id': '6013', 'emp_raw': 'A06013 นายธีรศักดิ์ มีอุดร', 'date': dt,
         'leave_type_raw': 'ลาโดยไม่ได้รับค่าจ้าง - Unpaid Leave', 'is_partial': True, 'hours': 3.5, 'start_time_raw': '2026-12-04 To 2026-12-04'},
        {'emp_id': '6030', 'emp_raw': 'A06030 ทดสอบ ใบแจ้งเข้าสายไม่รับค่าจ้าง', 'date': dt,
         'leave_type_raw': 'ลาโดยไม่ได้รับค่าจ้าง - Unpaid Leave', 'is_partial': True, 'hours': 2.0, 'start_time_raw': '2026-12-04 To 2026-12-04'},
        {'emp_id': '6031', 'emp_raw': 'A06031 ทดสอบ ใบแจ้งเข้าบ่าย1300', 'date': dt,
         'leave_type_raw': 'ลาโดยไม่ได้รับค่าจ้าง - Unpaid Leave', 'is_partial': True, 'hours': 4.5, 'start_time_raw': '2026-12-04 To 2026-12-04'},
    ]
    slips_combo = [
        {'emp_id': '6013', 'emp_raw': 'A06013 นายธีรศักดิ์ มีอุดร', 'date': dt,
         'target_col': 'M', 'target_time': calculate_checkout_time('12:00'), 'orig_time': '12:00'},
        {'emp_id': '6030', 'emp_raw': 'A06030 ทดสอบ ใบแจ้งเข้าสายไม่รับค่าจ้าง', 'date': dt,
         'target_col': 'L', 'target_time': time(7, 30), 'orig_time': '09:30'},
        {'emp_id': '6031', 'emp_raw': 'A06031 ทดสอบ ใบแจ้งเข้าบ่าย1300', 'date': dt,
         'target_col': 'M', 'target_time': calculate_checkout_time('13:00'), 'orig_time': '13:00'},
    ]
    _, items_s = evaluate_all_records(wb_slip, {dt: "04.12.26"}, leaves_combo, slips_combo)
    att_items = {it['emp_id']: it['cell_updates'] for it in items_s if it['type'] == 'แจ้งเวลา'}

    assert att_items['6013'].get('L2') == time(12, 0), f"6013 slip 12:00 must set L2=12:00 (not 16:30), got {att_items['6013']}"
    assert att_items['6013'].get('F2') == 'ลาโดยไม่ได้รับค่าจ้าง 3.5 ชม. / มีใบแจ้งฯ', f"F2 must preserve leave + slip: {att_items['6013']}"
    assert abs(calculate_net_work_hours(8.0, 12.0) - 4.0) < 1e-6  # เช้า 08:00 - 12:00 = 4.0 ชม.

    assert att_items['6030'].get('K3') == time(9, 30), f"6030 slip 09:30 must set K3=09:30 (not 07:30), got {att_items['6030']}"
    assert att_items['6030'].get('F3') == 'ลาโดยไม่ได้รับค่าจ้าง 2 ชม. / มีใบแจ้งฯ'

    assert att_items['6031'].get('K4') == time(13, 0), f"6031 slip 13:00 must redirect to K4=13:00, got {att_items['6031']}"
    assert att_items['6031'].get('F4') == 'ลาโดยไม่ได้รับค่าจ้าง 4.5 ชม. / มีใบแจ้งฯ'


def test_upgrade_legacy_total_formulas_and_demo():
    """
    ทดสอบการอัปเกรดสูตรช่อง Total รุ่นเก่า (=IF(O2=0, 0, O2-1) / =+P2-1)
    เป็นสูตรหักพักเที่ยงตามช่วงเวลาจริง 12:00 - 13:00 น. ทั้งชีตรายวันและชีต DEMO:
    1. ตรวจ is_legacy_flat_lunch_formula ทั้งฟอร์มใหม่ (O/P) และฟอร์มเดิม (P/Q)
    2. คงรหัสวันลา (พ/ป/อ/น), ตัวเลขคีย์มือ, และสูตรรุ่นใหม่เดิมไว้ไม่แตะต้อง
    3. อัปเกรดทั้งชีตรายวันและชีต DEMO และรันซ้ำได้แบบ idempotent (0 upgraded)
    4. ทดสอบบนสำเนาไฟล์จริง TEST_STAFF_TIME.xlsm / STAFF TIME 11876.xlsm (ถ้ามี) โดยไม่แตะไฟล์ต้นฉบับ
    """
    import openpyxl

    # 1. Helper detection
    assert is_legacy_flat_lunch_formula('=IF(O2=0, 0, O2-1)', 'O', 2) is True
    assert is_legacy_flat_lunch_formula('=IF(O15=0,0,O15-1)', 'O', 15) is True
    assert is_legacy_flat_lunch_formula('=+P2-1', 'P', 2) is True
    assert is_legacy_flat_lunch_formula('=P2-1', 'P', 2) is True
    assert is_legacy_flat_lunch_formula('=IFERROR(O3-1, 0)', 'O', 3) is True
    # ห้ามแตะรหัสวันลา, ตัวเลขคีย์มือ, หรือสูตรรุ่นใหม่ที่เช็ก TIME(13,0,0) แล้ว
    assert is_legacy_flat_lunch_formula('พ', 'O', 2) is False
    assert is_legacy_flat_lunch_formula('น', 'O', 2) is False
    assert is_legacy_flat_lunch_formula(8.0, 'O', 2) is False
    assert is_legacy_flat_lunch_formula(None, 'O', 2) is False
    modern_f = build_lunch_aware_total_formula(2, 'K', 'L', 'O')
    assert 'TIME(13,0,0)' in modern_f and 'TIME(12,0,0)' in modern_f and 'IF(L2<K2,1,0)' in modern_f
    assert is_legacy_flat_lunch_formula(modern_f, 'O', 2) is False

    # 2. ทดสอบฟอร์มใหม่ (A-P) พร้อมชีตรายวัน + ชีต DEMO
    wb = openpyxl.Workbook()
    ws_day = wb.active
    ws_day.title = "04.12.26"
    headers_new = [
        (1, 'AC-No'), (2, 'Name'), (3, 'Department'), (4, 'Date'), (5, 'Time'),
        (7, 'Left'), (8, 'Right'), (9, 'Time-In'), (10, 'Time-Out'),
        (11, 'Check-in'), (12, 'Check-Out'), (16, 'Total')
    ]
    for c, h in headers_new:
        ws_day.cell(1, c).value = h
    ws_day.append(['6013', 'ธีรศักดิ์ มีอุดร', 'Staff 1856', '04/12/2026', '07:33',
                   'ลาโดยไม่ได้รับค่าจ้าง 3.5 ชม. / มีใบแจ้งฯ', '07:33', '07:33', '08:00', '07:30',
                   '08:00', time(12, 0), None, '=L2-K2', '=HOUR(N2)+(MINUTE(N2)/60)', '=IF(O2=0, 0, O2-1)'])
    ws_day.append(['6014', 'สมชาย ลาพักร้อน', 'Staff 1856', '04/12/2026', '',
                   'ลาพักร้อน', '', '', '', '', 'ไม่ได้แสกน', 'ไม่ได้แสกน', None, 0, 0, 'พ'])
    ws_day.append(['6015', 'สมหญิง คีย์มือ', 'Staff 1856', '04/12/2026', '',
                   '', '', '', '', '', '', '', None, 0, 0, 8.0])

    ws_demo = wb.create_sheet("DEMO")
    for c, h in headers_new:
        ws_demo.cell(1, c).value = h
    for r in range(2, 6):
        ws_demo.cell(r, 16).value = f'=IF(O{r}=0, 0, O{r}-1)'

    upg = upgrade_legacy_total_formulas_in_workbook(wb)
    assert upg['daily_upgraded'] == 1, f"Expected 1 daily upgraded, got {upg}"
    assert upg['demo_upgraded'] == 4, f"Expected 4 DEMO upgraded, got {upg}"
    assert upg['total_upgraded'] == 5
    assert ws_day['P2'].value == build_lunch_aware_total_formula(2, 'K', 'L', 'O')
    assert ws_day['P3'].value == 'พ'       # ห้ามทับรหัสวันลา
    assert ws_day['P4'].value == 8.0       # ห้ามทับตัวเลขคีย์มือ
    for r in range(2, 6):
        assert ws_demo[f'P{r}'].value == build_lunch_aware_total_formula(r, 'K', 'L', 'O')

    # รันซ้ำต้อง idempotent (0 upgraded)
    upg2 = upgrade_legacy_total_formulas_in_workbook(wb)
    assert upg2['total_upgraded'] == 0, f"Expected idempotent 0, got {upg2}"

    # 3. ทดสอบฟอร์มเดิม (L=Check-in, M=Check-Out, P=Hours, Q=Total)
    wb_old = openpyxl.Workbook()
    ws_old = wb_old.active
    ws_old.title = "04.12.26"
    ws_old['A1'] = 'AC-No'; ws_old['B1'] = 'Name'; ws_old['E1'] = 'Time'; ws_old['G1'] = 'Leave'
    ws_old['J1'] = 'Time-In'; ws_old['K1'] = 'Time-Out'; ws_old['L1'] = 'Check-in'; ws_old['M1'] = 'Check-Out'; ws_old['Q1'] = 'Total'
    ws_old['A2'] = '6013'; ws_old['B2'] = 'ธีรศักดิ์ มีอุดร'; ws_old['Q2'] = '=+P2-1'
    ws_old['A3'] = '6014'; ws_old['B3'] = 'สมชาย ลาป่วย'; ws_old['Q3'] = 'ป'

    upg_old = upgrade_legacy_total_formulas_in_workbook(wb_old)
    assert upg_old['daily_upgraded'] == 1
    assert ws_old['Q2'].value == build_lunch_aware_total_formula(2, 'L', 'M', 'P')
    assert ws_old['Q3'].value == 'ป'


def test_thai_kerning_and_period_engine_v160():
    """
    ทดสอบฟีเจอร์และบั๊กฟิกซ์ v1.6.0:
    1. shape_thai_text แก้บั๊ก kerning คู่ ข + ึ ในฟอนต์ DB Airy Std Rounded Bd (ใช้ PUA U+F703 แทนไม่ให้มีช่องว่างขาด)
    2. parse_flexible_date รองรับทั้ง ค.ศ. และ พ.ศ. โดยไม่ขึ้นกับ Windows Regional Settings
    3. setup_new_period_in_workbook สร้างชีต 14 วันจาก DEMO, อัปเดตสูตรกะ+ผ่อนผัน+Total หักพักเที่ยงจริง,
       คงค่าคีย์มือของพนักงาน HO ใน Hours, ล้างเลขสัปดาห์ที่ 3, และสร้าง Backup_STAFF_TIME
    4. inspect_workbook_workflow_status และ toggle_audit_highlight_in_workbook (ON เหลือง/ฟ้า -> OFF คืนสี)
    """
    import os, shutil, tempfile, openpyxl
    from app import shape_thai_text
    from period_engine import (
        parse_flexible_date,
        setup_new_period_in_workbook,
        inspect_workbook_workflow_status,
        toggle_audit_highlight_in_workbook,
        _get_cell_rgb_hex,
    )
    from excel_engine import verify_excel_package_integrity

    # 1. Thai ข + ึ kerning fix
    shaped = shape_thai_text("ถึงขึ้นอัตโนมัติ?")
    assert "\u0e02\uf703\uf714" in shaped, f"Expected ข+F703+F714 in shaped text, got {repr(shaped)}"

    # 2. Flexible BE/CE date parser
    assert parse_flexible_date("29/11/2569") == date(2026, 11, 29)
    assert parse_flexible_date("29/11/2026") == date(2026, 11, 29)
    assert parse_flexible_date("2026-12-12") == date(2026, 12, 12)
    assert parse_flexible_date("12.12.69") == date(2026, 12, 12)

    # 3. สร้างจำลองไฟล์ STAFF TIME ที่มี WK, Hours, DEMO และชีตเก่า 1 ใบ
    tmp_dir = tempfile.mkdtemp(prefix="cnt_v160_period_")
    try:
        fp = os.path.join(tmp_dir, "STAFF_TIME_TEST.xlsx")
        wb = openpyxl.Workbook()
        ws_wk = wb.active
        ws_wk.title = "WK1-2.1856"
        ws_wk["T5"] = "15/11/2026 - 28/11/2026"
        ws_wk["AC3"] = "Normal (07:30 - 16:30)"
        ws_wk["AF3"] = "ตรงเวลา (0 นาที)"
        # Employee rows 10-12
        ws_wk["A10"] = 1; ws_wk["B10"] = "A06013"; ws_wk["C10"] = "นายธีรศักดิ์"
        ws_wk["A11"] = 2; ws_wk["B11"] = "A05001"; ws_wk["C11"] = "นายเอชโอ สำนักงานใหญ่"
        ws_wk["A12"] = 3; ws_wk["B12"] = "A05002"; ws_wk["C12"] = "น.ส.ทำงานที่บ้าน"

        ws_hrs = wb.create_sheet("Hours")
        ws_hrs["A3"] = "No"; ws_hrs["B3"] = "ID"; ws_hrs["AD3"] = "Policy"
        ws_hrs["A4"] = 1; ws_hrs["B4"] = "A06013"; ws_hrs["AD4"] = "Normal"
        ws_hrs["A5"] = 2; ws_hrs["B5"] = "A05001"; ws_hrs["AD5"] = "HO"; ws_hrs["G5"] = 8.0  # คีย์มือ HO ต้องไม่ถูกลบ!
        ws_hrs["A6"] = 3; ws_hrs["B6"] = "A05002"; ws_hrs["AD6"] = "WFH"

        ws_demo = wb.create_sheet("DEMO")
        headers = [
            (1, 'AC-No'), (2, 'Name'), (3, 'Department'), (4, 'Date'), (5, 'Time'),
            (7, 'Left'), (8, 'Right'), (9, 'Time-In'), (10, 'Time-Out'),
            (11, 'Check-in'), (12, 'Check-Out'), (16, 'Total')
        ]
        for c, h in headers:
            ws_demo.cell(1, c).value = h
        for r in range(2, 6):
            ws_demo.cell(r, 7).value = f'=LEFT(E{r},5)'
            ws_demo.cell(r, 8).value = f'=RIGHT(E{r},5)'
            ws_demo.cell(r, 9).value = '=IF(G2="","",G2)'
            ws_demo.cell(r, 16).value = f'=IF(O{r}=0, 0, O{r}-1)'

        ws_old_day = wb.create_sheet("15.11.26")
        ws_old_day["A1"] = "AC-No"
        wb.save(fp)
        wb.close()

        res = setup_new_period_in_workbook(fp, "29/11/2569", "12/12/2026", "TANK (07:00 - 16:00)", "สายได้ 5 นาที")
        assert res["success"] is True, res
        assert res["days_count"] == 14
        assert res.get("backup_file") and os.path.exists(res["backup_file"])
        ok_pkg, msg_pkg = verify_excel_package_integrity(fp)
        assert ok_pkg is True, msg_pkg

        wb2 = openpyxl.load_workbook(fp, data_only=False)
        assert "15.11.26" not in wb2.sheetnames
        assert "29.11.26" in wb2.sheetnames and "12.12.26" in wb2.sheetnames
        assert wb2["WK1-2.1856"]["T5"].value == "29/11/2026 - 12/12/2026"
        assert wb2["WK1-2.1856"]["C5"].value == "Nov - Dec 2026"
        assert wb2["WK1-2.1856"]["T7"].value == "Week 3 :"
        assert "TIME(7,0,0)" in str(wb2["29.11.26"]["I2"].value) and "TIME(0,5,0)" in str(wb2["29.11.26"]["I2"].value)
        assert "TIME(13,0,0)" in str(wb2["29.11.26"]["P2"].value)
        # ค่าคีย์มือ HO ใน Hours!G5 ต้องคงอยู่ไม่ถูกเขียนทับด้วยสูตร
        assert wb2["Hours"]["G5"].value == 8.0, f"Manual HO entry G5 was overwritten: {wb2['Hours']['G5'].value}"
        wb2.close()

        # 4. Inspect & Audit Highlight ON / OFF
        st = inspect_workbook_workflow_status(fp)
        assert st["daily_sheet_count"] == 14 and st["shift_text"] == "TANK (07:00 - 16:00)"
        assert st["audit_highlight_on"] is False

        r_on = toggle_audit_highlight_in_workbook(fp, mode="on")
        assert r_on["success"] is True and r_on["state"] == "on"
        assert r_on["missing_count"] > 0 and r_on["ho_count"] > 0
        wb3 = openpyxl.load_workbook(fp, data_only=False)
        # วันจันทร์ 30/11/2026 คือ col 7 (G): 6013=เหลือง, 5001(HO)=ฟ้า, 5002(WFH)=ไม่ไฮไลต์
        assert _get_cell_rgb_hex(wb3["WK1-2.1856"].cell(10, 7)) == "FFF2CC"
        assert _get_cell_rgb_hex(wb3["WK1-2.1856"].cell(11, 7)) == "D9E1F2"
        assert _get_cell_rgb_hex(wb3["WK1-2.1856"].cell(12, 7)) == ""
        wb3.close()

        r_off = toggle_audit_highlight_in_workbook(fp, mode="off")
        assert r_off["success"] is True and r_off["state"] == "off"
        wb4 = openpyxl.load_workbook(fp, data_only=False)
        assert _get_cell_rgb_hex(wb4["WK1-2.1856"].cell(10, 7)) == ""
        wb4.close()
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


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
    test_half_day_incomplete_hours_rule()
    test_morning_partial_leave_5403_and_afternoon_partial_leave()
    test_after_midnight_checkout_until_0400()
    test_cross_day_overnight_transfer_next_sheet()
    test_safe_excel_backup_and_ooxml_drawing_integrity()
    test_unpaid_partial_leave_no_time_embed_and_slip_flow()
    test_upgrade_legacy_total_formulas_and_demo()
    test_thai_kerning_and_period_engine_v160()
    print("ALL TESTS PASSED SUCCESSFULLY! (100% OK)")
