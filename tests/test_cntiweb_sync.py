import os
import unittest
import pandas as pd
from datetime import datetime, date
import tempfile
import shutil

from unittest.mock import MagicMock

from cntiweb_sync import (
    load_saved_credentials,
    save_credentials,
    parse_html_table_to_dataframe,
    parse_leave_status_options,
    fetch_leave_data_from_cntiweb,
    fetch_attendance_data_from_cntiweb,
    is_excluded_leave_status,
    is_waiting_leave_status,
    export_dataframe_to_excel,
    normalize_dept_code,
    DEFAULT_DEPARTMENTS,
    convert_year_to_ce,
    extract_project_info_from_staff_time,
    match_department_option
)
from app import parse_approval_records, parse_attendance_records, read_excel_safely

class TestCNTIWEBSync(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.mkdtemp()
        self.config_path = os.path.join(self.temp_dir, "test_auth.json")

    def tearDown(self):
        shutil.rmtree(self.temp_dir, ignore_errors=True)

    def test_credentials_save_and_load(self):
        # Save credentials
        success = save_credentials("A04323", "SecretPass123", remember=True, last_dept="1856", filepath=self.config_path)
        self.assertTrue(success)
        self.assertTrue(os.path.exists(self.config_path))

        # Load credentials
        creds = load_saved_credentials(filepath=self.config_path)
        self.assertEqual(creds["username"], "A04323")
        self.assertEqual(creds["password"], "SecretPass123")
        self.assertTrue(creds["remember"])
        self.assertEqual(creds["last_dept"], "1856")

        # Save with remember=False
        save_credentials("A04323", "SecretPass123", remember=False, filepath=self.config_path)
        creds2 = load_saved_credentials(filepath=self.config_path)
        self.assertEqual(creds2["password"], "")

    def test_normalize_dept_code(self):
        # 5-digit project code starting with 1 (e.g. 11210 -> 1210, 11856 -> 1856)
        self.assertEqual(normalize_dept_code("11210"), "1210")
        self.assertEqual(normalize_dept_code("11856"), "1856")
        self.assertEqual(normalize_dept_code("11867"), "1867")
        self.assertEqual(normalize_dept_code("11845"), "1845")
        
        # Already 4-digit or 2-digit code
        self.assertEqual(normalize_dept_code("1856"), "1856")
        self.assertEqual(normalize_dept_code("1210"), "1210")
        self.assertEqual(normalize_dept_code("40"), "40")
        
        # With text labels or brackets
        self.assertEqual(normalize_dept_code("BU20-Pineapple Data Center (11856) [1856]"), "1856")
        self.assertEqual(normalize_dept_code("BU20-Pineapple Data Center (11856)"), "1856")
        self.assertEqual(normalize_dept_code("ฝ่ายก่อสร้าง (40)"), "40")
        self.assertEqual(normalize_dept_code("STAFF TIME 11856.xlsx"), "1856")

    def test_parse_html_table_leave(self):
        sample_leave_html = """
        <table id="tb1">
            <thead>
                <tr>
                    <th>No</th>
                    <th>ชื่อพนักงาน</th>
                    <th>ประเภทการลา</th>
                    <th>วันที่ลา</th>
                    <th>เดือน</th>
                    <th>จำนวนวันที่ลา</th>
                    <th>สถานะ</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td>L.001</td>
                    <td>A04777 MISS PONGAMPAI SITTITO</td>
                    <td>ลาป่วย - Sick Leave</td>
                    <td>2026-11-02 To 2026-11-02</td>
                    <td>2026-11</td>
                    <td>1 วัน 0 ชม 0 นาที</td>
                    <td>Complete</td>
                </tr>
            </tbody>
        </table>
        """
        df = parse_html_table_to_dataframe(sample_leave_html, table_id="tb1")
        self.assertEqual(len(df), 2) # header + 1 row
        
        # Test export to excel and re-read via read_excel_safely
        out_excel = os.path.join(self.temp_dir, "leave_sample.xlsx")
        ok, res_path = export_dataframe_to_excel(df, out_excel)
        self.assertTrue(ok)
        self.assertTrue(os.path.exists(out_excel))

        df_read = read_excel_safely(out_excel)
        target_dates = {date(2026, 11, 2)}
        logs = []
        records = parse_approval_records(df_read, target_dates, logs.append)
        self.assertEqual(len(records), 1)
        self.assertEqual(records[0]["emp_id"], "4777")
        self.assertEqual(records[0]["date"], date(2026, 11, 2))

    def test_parse_html_table_attendance(self):
        sample_att_html = """
        <table id="tb1">
            <thead>
                <tr>
                    <th>ลำดับ</th>
                    <th>เลขอ้างอิง</th>
                    <th>ชื่อ-นามสกุล</th>
                    <th>หน่วยงาน</th>
                    <th>ประเภท</th>
                    <th>วันที่</th>
                    <th>เวลาเข้า-ออก</th>
                    <th>หมายเหตุ</th>
                    <th>สถานะ</th>
                </tr>
            </thead>
            <tbody>
                <tr>
                    <td>1.</td>
                    <td>#83535</td>
                    <td>A05686 : น.ส.ดวงฤทัย อินทราช</td>
                    <td>BU20-Pineapple Data Center (11856)</td>
                    <td>ลืมสแกน เข้า - ออก</td>
                    <td>02/11/2026</td>
                    <td>07:25 --></td>
                    <td>ลืมสแกนบัตร</td>
                    <td>อนุมัติ</td>
                </tr>
            </tbody>
        </table>
        """
        df = parse_html_table_to_dataframe(sample_att_html, table_id="tb1")
        self.assertEqual(len(df), 2)
        
        out_excel = os.path.join(self.temp_dir, "att_sample.xlsx")
        ok, res_path = export_dataframe_to_excel(df, out_excel)
        self.assertTrue(ok)

        df_read = read_excel_safely(out_excel)
        target_dates = {date(2026, 11, 2)}
        logs = []
        records = parse_attendance_records(df_read, target_dates, logs.append)
        self.assertEqual(len(records), 1)
        self.assertEqual(records[0]["emp_id"], "5686")
        self.assertEqual(records[0]["target_col"], "L")
        self.assertEqual(records[0]["target_time"].hour, 7)
        self.assertEqual(records[0]["target_time"].minute, 30)

    def test_convert_year_to_ce(self):
        self.assertEqual(convert_year_to_ce(2569), 2026)
        self.assertEqual(convert_year_to_ce(2567), 2024)
        self.assertEqual(convert_year_to_ce(69), 2026)
        self.assertEqual(convert_year_to_ce(26), 2026)
        self.assertEqual(convert_year_to_ce(2026), 2026)

    def test_match_department_option(self):
        options = [
            "BU20-Coconut 1 (11867)",
            "ฝ่ายก่อสร้าง (40)",
            "ฝ่ายก่อสร้าง ( 40 - Operation )",
            "BU20-Pineapple Data Center (11856)",
            "BU20-Marvel Project (11845)"
        ]
        # Match by normalized 4-digit code
        self.assertEqual(match_department_option(options, "1856"), "BU20-Pineapple Data Center (11856)")
        self.assertEqual(match_department_option(options, "1867"), "BU20-Coconut 1 (11867)")
        self.assertEqual(match_department_option(options, "40"), "ฝ่ายก่อสร้าง (40)")
        
        # Match by 5-digit raw code (11856 -> 1856)
        self.assertEqual(match_department_option(options, "11856"), "BU20-Pineapple Data Center (11856)")
        
        # Match by project name keywords
        self.assertEqual(match_department_option(options, "", project_name="Pineapple Data Center"), "BU20-Pineapple Data Center (11856)")
        self.assertEqual(match_department_option(options, "", project_name="Marvel"), "BU20-Marvel Project (11845)")

    def test_extract_project_info_from_excel(self):
        # Create a mock workbook with Row 4 project and Row 5 period
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "WK.3-4-5.1856"
        ws.cell(4, 1, "โครงการหน่วยงาน : CN.11856 Pineapple Data Center")
        ws.cell(5, 1, "งวดประจำวันที่ 25/10/2026 - 14/11/2026")
        
        # Add daily sheet
        wb.create_sheet(title="25.10.26")
        wb.create_sheet(title="14.11.26")
        
        mock_file = os.path.join(self.temp_dir, "STAFF_TIME_TEST.xlsx")
        wb.save(mock_file)
        wb.close()
        
        info = extract_project_info_from_staff_time(mock_file)
        self.assertIsNotNone(info)
        self.assertEqual(info["dept_code"], "1856")
        self.assertIn("Pineapple Data Center", info["project_name"])
        self.assertEqual(info["year"], "2026")
        self.assertEqual(info["start_date"], "2026-10-25")
        self.assertEqual(info["end_date"], "2026-11-14")
        self.assertTrue(info["detected"])

    def test_fetch_leave_includes_waiting_approve_and_excludes_cancelled(self):
        select_html = """
        <select name="st">
            <option value="">-- ทั้งหมด --</option>
            <option value="1">Waiting Approve</option>
            <option value="2" selected>Complete</option>
            <option value="3">Cancel / Reject</option>
        </select>
        """
        html_st2 = f"""
        {select_html}
        <table id="tb1">
            <thead>
                <tr><th>No</th><th>ชื่อพนักงาน</th><th>ประเภทการลา</th><th>วันที่ลา</th><th>เดือน</th><th>จำนวนวันที่ลา</th><th>สถานะ</th></tr>
            </thead>
            <tbody>
                <tr>
                    <td>L.001</td>
                    <td>A04777 MISS PONGAMPAI SITTITO</td>
                    <td>ลาป่วย - Sick Leave</td>
                    <td>2026-11-13 To 2026-11-13</td>
                    <td>2026-11</td>
                    <td>1 วัน 0 ชั่วโมง 0 นาที</td>
                    <td>Complete</td>
                </tr>
            </tbody>
        </table>
        """
        html_st1 = f"""
        {select_html}
        <table id="tb1">
            <thead>
                <tr><th>No</th><th>ชื่อพนักงาน</th><th>ประเภทการลา</th><th>วันที่ลา</th><th>เดือน</th><th>จำนวนวันที่ลา</th><th>สถานะ</th></tr>
            </thead>
            <tbody>
                <tr>
                    <td>L.TOMMPQ</td>
                    <td>A05827 MR. KITTI KANOKCHAN</td>
                    <td>ลาป่วย - Sick Leave</td>
                    <td>2026-11-13 To 2026-11-13</td>
                    <td>2026-11</td>
                    <td>1 วัน 0 ชั่วโมง 0 นาที</td>
                    <td><span class="badge">Waiting Approve</span></td>
                </tr>
                <tr>
                    <td>L.CANC01</td>
                    <td>A09999 MR. CANCEL TEST</td>
                    <td>ลากิจ - Business Leave</td>
                    <td>2026-11-13 To 2026-11-13</td>
                    <td>2026-11</td>
                    <td>1 วัน 0 ชั่วโมง 0 นาที</td>
                    <td>Cancel</td>
                </tr>
            </tbody>
        </table>
        """

        def _fake_get(url, **kwargs):
            resp = MagicMock()
            resp.status_code = 200
            if "st=1" in url:
                resp.text = html_st1
            else:
                resp.text = html_st2
            return resp

        sess = MagicMock()
        sess.get.side_effect = _fake_get

        # 1. include_waiting=True (ค่าเริ่มต้น) -> ต้องดึงทั้ง Complete (4777) และ Waiting Approve (5827) แต่ตัด Cancel (9999)
        ok, df, total, msg = fetch_leave_data_from_cntiweb(sess, "2026", "1856", include_waiting=True)
        self.assertTrue(ok)
        self.assertEqual(total, 2, f"Expected 2 records, got {total}: {msg}")
        self.assertIn("รออนุมัติ 1", msg)

        out_xlsx = os.path.join(self.temp_dir, "merged_leave.xlsx")
        export_dataframe_to_excel(df, out_xlsx)
        df_read = read_excel_safely(out_xlsx)
        logs = []
        records = parse_approval_records(df_read, {date(2026, 11, 13)}, logs.append)
        emp_ids = [r["emp_id"] for r in records]
        self.assertEqual(emp_ids, ["4777", "5827"])
        self.assertTrue(any("Waiting Approve" in m for m in logs))

        # 2. include_waiting=False -> ต้องได้เฉพาะ 4777 (Complete)
        ok2, df2, total2, _ = fetch_leave_data_from_cntiweb(sess, "2026", "1856", include_waiting=False)
        self.assertTrue(ok2)
        self.assertEqual(total2, 1)

    def test_attendance_keeps_waiting_and_skips_cancelled(self):
        att_html = """
        <table id="tb1">
            <thead>
                <tr><th>ลำดับ</th><th>เลขอ้างอิง</th><th>ชื่อ-นามสกุล</th><th>หน่วยงาน</th><th>ประเภท</th><th>วันที่</th><th>เวลาเข้า-ออก</th><th>หมายเหตุ</th><th>สถานะ</th></tr>
            </thead>
            <tbody>
                <tr><td>1</td><td>#1</td><td>A05686 : ทดสอบ รออนุมัติ</td><td>BU20 (11856)</td><td>ลืมสแกน</td><td>13/11/2026</td><td>07:25</td><td>ลืม</td><td>รออนุมัติ</td></tr>
                <tr><td>2</td><td>#2</td><td>A09998 : ทดสอบ ยกเลิก</td><td>BU20 (11856)</td><td>ลืมสแกน</td><td>13/11/2026</td><td>07:25</td><td>ลืม</td><td>ยกเลิก</td></tr>
            </tbody>
        </table>
        """
        resp = MagicMock()
        resp.status_code = 200
        resp.text = att_html
        sess = MagicMock()
        sess.get.return_value = resp

        ok, df, total, _ = fetch_attendance_data_from_cntiweb(sess, "1856", "2026-11-01", "2026-11-15", include_waiting=True)
        self.assertTrue(ok)
        self.assertEqual(total, 1)
        out_xlsx = os.path.join(self.temp_dir, "att_wait.xlsx")
        export_dataframe_to_excel(df, out_xlsx)
        df_read = read_excel_safely(out_xlsx)
        recs = parse_attendance_records(df_read, {date(2026, 11, 13)}, lambda m: None)
        self.assertEqual([r["emp_id"] for r in recs], ["5686"])


if __name__ == "__main__":
    unittest.main()
