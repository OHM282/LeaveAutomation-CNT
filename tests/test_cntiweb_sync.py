import os
import unittest
import pandas as pd
from datetime import datetime, date
import tempfile
import shutil

from cntiweb_sync import (
    load_saved_credentials,
    save_credentials,
    parse_html_table_to_dataframe,
    export_dataframe_to_excel,
    normalize_dept_code,
    DEFAULT_DEPARTMENTS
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

if __name__ == "__main__":
    unittest.main()
