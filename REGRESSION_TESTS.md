# เอกสารบันทึกชุดทดสอบระบบและการป้องกันการถดถอย (Regression Testing Protocol)
## โครงการ: CNT STAFF TIME AUTOMATION v1.2.8
### บริษัท คริสเตียนีและนีลเส็น (ไทย) จำกัด (มหาชน) — Christiani & Nielsen (Thai) PCL.
### สถานะ: ผ่านการทดสอบ 100% สมบูรณ์ทุกโมดูล (ALL TESTS PASSED SUCCESSFULLY)

---

## 1. ปรัชญาการทดสอบแบบ "Regression First"

การปรับปรุงหน้าตาโปรแกรม (UI Modernization) หรือการ Refactor โค้ด **ต้องไม่ทำให้ตรรกะการคำนวณเงินเดือน เวลาเข้า-ออกงาน หรือข้อมูลการลาของพนักงานผิดพลาดแม้แต่วินาทีเดียว**

การทดสอบอัตโนมัติทั้งหมดถูกรันผ่านสคริปต์ [test_rules.py](file:///C:/Users/ohm_2/.gemini/antigravity/scratch/leave_automation/test_rules.py) ซึ่งครอบคลุม 14 โมดูลหลัก

---

## 2. ตารางสรุปผลการทดสอบทั้ง 14 โมดูล (Verification Matrix)

| โมดูลที่ | ชื่อฟังก์ชันทดสอบ | ขอบเขตการทดสอบ (Scope & Assertions) | สถานะ |
| :---: | :--- | :--- | :---: |
| 1 | `test_checkout_time_rounding` | กฎการปัดเศษเวลาเลิกงานตัดรอบ 30 นาที (17:00, 17:30, 18:00, 18:30 น.) | **PASSED** |
| 2 | `test_fingerprint_scans` | การจำแนกเวลาสแกนนิ้วมือ เช้า (04:00–12:00 น.) และ บ่าย (12:00+ น.) | **PASSED** |
| 3 | `test_name_cleaning_and_similarity` | การตัดคำนำหน้า (นาย, นางสาว, MR.) และการจับคู่ชื่อพนักงานแบบยืดหยุ่น | **PASSED** |
| 4 | `test_leave_codes` | การแมปประเภทการลาตามระเบียบบริษัท (พักร้อน, ลากิจ, ลาป่วย, ขาดงาน) | **PASSED** |
| 5 | `test_analytics_leave_breakdown` | การสรุปผลสถิติชั่วโมงการลาแยกตามประเภทพนักงาน | **PASSED** |
| 6 | `test_leave_rules_and_abbreviations` | การแปลงตัวย่อรหัสการลา (พ, ก, ป, ค) และการนับชั่วโมงครึ่งวัน/เต็มวัน | **PASSED** |
| 7 | `test_parse_leave_duration` | การแปลงข้อความระยะเวลาการลาจาก CNTIWEB เป็นชั่วโมงตัวเลข | **PASSED** |
| 8 | `test_company_holidays` | ปฏิทินวันหยุดประเพณีและวันหยุดบริษัท บมจ.คริสเตียนีและนีลเส็น | **PASSED** |
| 9 | `test_unrecorded_sheet_grouping` | การจัดกลุ่มพนักงานที่ไม่มีบันทึกเวลาเพื่อแจ้งเตือนฝ่ายบุคคล | **PASSED** |
| 10 | `test_afternoon_shift_and_leave_anomaly_exclusion` | การยกเว้น Anomaly กรณีพนักงานลากะเช้าแล้วเข้างานกะบ่าย | **PASSED** |
| 11 | `test_afternoon_scan_with_morning_attendance_slip` | การรวมเวลาสแกนบ่ายคู่กับใบแจ้งลืมสแกนเวลาเช้า | **PASSED** |
| 12 | `test_double_check_actual_and_adjusted_times` | การตรวจสอบความสอดคล้องระหว่างเวลาจริงกับเวลาที่ปรับแก้ | **PASSED** |
| 13 | `test_auto_detect_columns_and_buddhist_era_sheets` | ตรวจจับคอลัมน์อัตโนมัติ (A, B, E, G, L, M, Q) และรองรับปี พ.ศ./ค.ศ. | **PASSED** |
| 14 | `test_holiday_checkout_rule` | กฎบันทึกเวลาออก 15:00 น. วันหยุด/อาทิตย์ ป้องกันการหักเวลา 4 ชม. ซ้ำซ้อน | **PASSED** |

---

## 3. รายละเอียดเคสทดสอบพิเศษ (Critical Edge Cases)

### 3.1 เคสกฎวันอาทิตย์และวันหยุด 15:00 น. (`test_holiday_checkout_rule`)
- **ปัญหาเดิม:** เมื่อพนักงานมาทำงานวันอาทิตย์หรือวันหยุดที่มีสัญลักษณ์ "น" แล้วสแกนออกรอบบ่ายช่วง 12:00–16:00 น. ระบบเดิมไม่บันทึกเวลาออกให้ ทำให้ขึ้น "ไม่ได้แสกน" และถูกหัก 4 ชม.
- **การตรวจสอบ:** ทดสอบส่งเวลาสแกน 15:08 น. ในวันอาทิตย์ -> ระบบต้องบันทึก Check-Out 15:00 น. ให้อัตโนมัติ และไม่แสดงข้อผิดพลาด

### 3.2 เคส Smart Middle Ellipsis ป้องกันปุ่มล้างหาย
- **ปัญหาเดิม:** ชื่อไฟล์ยาวมากดันให้ปุ่ม "เปลี่ยน..." และ "ล้าง" หลุดกรอบขวา
- **การตรวจสอบ:** ทดสอบส่งชื่อไฟล์ยาว 65 ตัวอักษร -> `format_display_filename(name, 24)` ตัดทอนเป็น `6-311026_...dated_2.xlsx` โดยปุ่มล้างและเปลี่ยนไฟล์ยังคงแสดงผลที่คอลัมน์ขวาสุด (`sticky="e"`) เสมอ 100%

---

## 4. คำสั่งสำหรับรันการทดสอบ (Execution Guide)

```powershell
Set-Location "C:\Users\ohm_2\.gemini\antigravity\scratch\leave_automation"
python test_rules.py
```
ผลลัพธ์ที่คาดหวัง:
```text
ALL TESTS PASSED SUCCESSFULLY! (100% OK)
```
