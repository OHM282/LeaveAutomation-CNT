# บันทึกประวัติการเปลี่ยนแปลง (Changelog)
## โครงการ: CNT STAFF TIME AUTOMATION
### บริษัท คริสเตียนีและนีลเส็น (ไทย) จำกัด (มหาชน) — Christiani & Nielsen (Thai) PCL.
### ผู้พัฒนาหลัก: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK) | ติดต่อ: 063-960-4230

All notable changes to this project will be documented in this file.
The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

---

## [1.6.0] - 2026-12-22 (All-in-One 6-Stage Senior Guided Mode, Pure Python SetupNewPeriod & Audit Highlight, Dialog Z-Order & Thai Font Fix)

### Added
- **โหมดง่ายทีละขั้น 6 ด่านสำหรับผู้ใหญ่ (`guided_wizard.py`, `app.py`):**
  - เพิ่มสวิตช์สลับโหมด 1 คลิกที่มุมบนขวา `[ 🧭 โหมดง่าย | ⚙️ โหมดเต็ม ]` (จำโหมดล่าสุดไว้ใน `settings.json`)
  - รวมงานทั้งหมดไว้ในโปรแกรมเดียวทีละด่านเหมือนเล่นเกม: `1. เลือกไฟล์` → `2. ตั้งงวดใหม่ (Setup Period)` → `3. นำเข้าสแกนนิ้ว` → `4. ดึงวันลา/ใบแจ้ง` → `5. ประมวลผล` → `6. ตรวจผล & เปิดไฟล์`
  - ระบบตรวจสถานะอัตโนมัติ (Smart Auto-Detect): แสดงป้าย `✅ ทำแล้ว` พร้อมปุ่ม **`ข้ามด่านนี้ ⏭`** ในทุกด่านที่ทำไปแล้ว
- **Pure Python Period & Audit Engine (`period_engine.py`):**
  - ยกตรรกะ `SetupNewPeriod` (สร้างชีต 14–21 วันจาก `DEMO`, ตั้งกะ/ผ่อนผัน, อัปเดต `WK...` & `Hours` โดยไม่ทับค่าคีย์มือ HO และอัปเกรดสูตร `Total` หักพักเที่ยงจริง) และ `ToggleMissingDataHighlight` (ไฮไลต์ช่องขาดสีเหลือง / HO สีฟ้า) มาทำงานด้วย Python 100% — **ไม่มี `MsgBox` ค้าง, ไม่เพี้ยน พ.ศ./ค.ศ. ตามเครื่อง Windows, และผ่าน Safe Staging + `Backup_STAFF_TIME\` ทุกครั้ง**

### Fixed
- **ปุ่มอัปเดต & หน้าต่างโมดอลซ่อนอยู่ด้านหลัง (`app.py`, `cntiweb_dialog.py`):**
  - แก้บั๊ก `UpdateDialog` ขาด `self.font_family_bold` ที่ทำให้เปิดหน้าต่างไม่สมบูรณ์และซ่อนอยู่ด้านหลังหน้าต่างหลัก
  - เพิ่ม `bring_dialog_to_front` ดันหน้าต่างโมดอลทุกตัวขึ้นมาด้านหน้าสุดหลัง CustomTkinter `iconbitmap` 200ms hook เสมอ และกันการเปิดหน้าต่างอัปเดตซ้ำซ้อน
- **แก้บั๊กตัวอักษรไทยคำว่า `ขึ้น` มีช่องว่างขาด (`app.py` — `shape_thai_text`):**
  - แก้ตาราง kerning ผิดพลาดของฟอนต์ `DB Airy Std Rounded Bd` สำหรับคู่ `ข + ึ` (จากเดิมกว้าง `266px` เหลือ `11px` ปกติด้วย PUA `U+F703`) และเพิ่ม `wraplength` บนหัวข้อการ์ดใน `ManualDialog`

---

## [1.5.3] - 2026-12-22 (Auto-Upgrade Total & DEMO Formulas, Modular Core, Slim EXE & Release Pipeline)

### Added & Improved
- **Auto-Upgrade Legacy `Total` & `DEMO` Formulas (`excel_engine.py`, `leave_processor.py`):**
  - อัปเกรดสูตรช่อง `Total` รุ่นเก่าที่หักพักเที่ยงแบบลบ 1 ชม. คงที่ (`=IF(O2=0, 0, O2-1)`, `=+P2-1`) ให้เป็นสูตรหักพักเที่ยงตามช่วงเวลาทับซ้อนจริง `12:00–13:00` น. (รองรับทั้งออกเที่ยง `12:00` เช่น เคส `6013` ได้ `4.00` ชม. และเลิกดึกข้ามเที่ยงคืนถึง `04:00` น.) อัตโนมัติ **ทั้งในชีตรายวันทั้งหมดและชีต `DEMO`** โดยไม่แตะต้องรหัสวันลา (`พ/ป/อ/น`) หรือตัวเลขคีย์มือ
- **Safe Modular Architecture (`time_rules.py`, `excel_engine.py`, `leave_processor.py`):**
  - แยกตรรกะธุรกิจและ Excel OOXML Engine ออกจาก `app.py` (ลดจาก 10,708 บรรทัด เหลือ ~6,600 บรรทัด) พร้อม Re-export ครบ 100% ไม่มี Regression
- **Slim Standalone Executable (`LeaveAutomation.spec`):**
  - ตัดแพ็กเกจหนักที่ไม่ได้ใช้งาน (`llvmlite`, `numba`, `scipy`, `Pythonwin`, `pydantic_core`, `torch`, `IPython` ฯลฯ) และตัดไฟล์ฟอนต์/ภาพซ้ำซ้อน ลดขนาด `LeaveAutomation.exe` ลงจาก ~145 MB เหลือระดับ ~35–55 MB โหลดอัปเดตเร็วขึ้นหลายเท่า
- **Senior-Friendly Single-Font UI Polish (`app.py`, `cntiweb_dialog.py`):**
  - คงระบบฟอนต์ขนาดมาตรฐานเดียว (ไม่มีปุ่มซูม), ขยายฟอนต์เล็ก 12pt ใน `UpdateDialog` เป็น 15–18pt, ขยายปุ่มขนาด `< 36px` ทุกจุดเป็น `38–40px`, ปรับ Toast ให้อ่านชัดขึ้น และอัปเดตคู่มือ `ManualDialog` ให้ตรง `v1.5.3`
- **Project Skill & Automated Release (`release.ps1`, `.agents/skills/cnt-leave-automation/SKILL.md`):**
  - เพิ่ม Project Skill รวมกฎธุรกิจ/ความปลอดภัย OOXML/Runbook ของรีโป และสคริปต์ `release.ps1` อัตโนมัติครบวงจร

---

## [1.5.2] - 2026-12-16 (Unpaid Partial Leave Zero-Hours Rule & Attendance Slip Support)

### Fixed & Improved
- **Unpaid Partial Leave Rule (`evaluate_all_records`, `app.py`):**
  - กรณี **ลาโดยไม่ได้รับค่าจ้างแบบไม่เต็มวัน** (ทั้งลาบ่ายและลาเช้า เช่น `ลาโดยไม่ได้รับค่าจ้าง 3.5 ชม.`): **ไม่ฝังเวลาเข้า `07:30` หรือเวลาออก `16:30` ให้อัตโนมัติ** เพื่อไม่ให้ได้รับชั่วโมงทำงานในช่วงที่ลาไม่รับค่าจ้างทุกเคส
  - **Self-heal อัตโนมัติ:** หากไฟล์เดิมเคยถูกเวอร์ชันก่อนหน้าฝังเวลา `16:30` หรือ `07:30` ค้างไว้โดยไม่มีสแกนจริงรองรับและไม่มีใบแจ้งฯ ระบบจะคืนค่าสูตรเดิมของคอลัมน์ให้กลับเป็น `ไม่ได้แสกน`
- **Attendance Slip Integration for Unpaid Partial Leave (`evaluate_all_records`, `calculate_checkin_time_ceiling`, `app.py`):**
  - รองรับใบแจ้งการมาทำงานที่ยื่นคู่กับลาไม่รับค่าจ้างไม่เต็มวัน: ใบแจ้งเวลาออกช่วงเที่ยง/บ่าย (เช่น `12:00`, `12:08`) ปัดลงช่วงละ 30 นาทีตามจริง (`12:00`) **ไม่ปัดขึ้น `16:30`** และใบแจ้งเวลาเข้าสาย/เข้าบ่าย (เช่น `07:33`, `09:30`, `13:00`) ปัดขึ้น 30 นาทีตามสูตร `Time-In` **ไม่ลดเป็น `07:30`**
  - รวมข้อความในช่องประเภทการลาอย่างปลอดภัย (`ลาโดยไม่ได้รับค่าจ้าง 3.5 ชม. / มีใบแจ้งฯ`) ไม่ทับข้อความวันลาเดิมแม้อยู่ในรอบประมวลผลเดียวกัน
- **Anomaly Detection (`analyze_attendance_anomalies`, `app.py`):**
  - ยังติดตามแจ้งเตือนรายการ **`ลืมสแกนออก` / `ลืมสแกนเข้า`** สำหรับพนักงานที่ลาไม่รับค่าจ้างไม่เต็มวันและยังไม่มี `มีใบแจ้งฯ` (พร้อมหมายเหตุ `รอใบแจ้งฯ`) และหยุดแจ้งเมื่อมีสแกนครบหรือมีใบแจ้งฯ แล้ว
  - แก้ไขปัญหาช่อง `Time-Out` / `Time-In` บนฟอร์มเก่าที่ปัดสแกนขาเดียว (เช่น สแกน `07:33` ➔ `Time-Out = 07:30`) ซึ่งเคยทำให้ระบบเข้าใจผิดว่ามีเวลาออกครบแล้ว

---

## [1.5.1] - 2026-12-01 (Default Same-Name Save + Backup Folder & Safe Staging in Main Process)

### Fixed & Improved
- **Main Save Workflow (`process_all_files`, `app.py`):**
  - เปลี่ยนค่าเริ่มต้นการบันทึกเป็น **"บันทึกไฟล์จริงชื่อเดิม + สำรองต้นฉบับแยกโฟลเดอร์ `Backup_STAFF_TIME\`"** เพื่อให้ผู้ใช้งานเปิดไฟล์ชื่อเดิมได้ทันทีไม่สับสนเรื่อง `_updated_` และยังมีไฟล์สำรองระบุวัน-เวลาแยกโฟลเดอร์ไว้กู้คืนเสมอ
  - ยกระดับโหมดบันทึกทั้ง 3 โหมดใน `process_all_files` (`overwrite`, `overwrite_no_backup`, `new_file`) ให้ใช้ **Safe Staging + `restore_workbook_drawings` (มี `xmlns:r` และ normalize พาธ `.rels`) + `verify_excel_package_integrity`** ก่อนแทนที่ไฟล์จริงทุกครั้ง (แก้ปัญหา `unbound prefix: r:id` บน `sheet1.xml` ที่พบใน `v1.4.9`)

---

## [1.5.0] - 2026-12-01 (Dual-Channel Updater, Adaptive Multi-Monitor Fingerprint UI & Safe Excel Staging/Backup)

### Added & Fixed
- **Dual-Channel Auto-Updater (`auto_updater.py`, `app.py`):**
  - รองรับการตรวจสอบและอัปเดตโปรแกรมได้ทั้ง **2 ช่องทางพร้อมกัน (GitHub Releases + Google Drive)** พร้อมตัวเลือกสลับโหมด `อัตโนมัติ (ทั้ง 2 ทาง)` / `GitHub` / `Google Drive`
  - โหมดอัตโนมัติเลือกเวอร์ชันที่ใหม่กว่าให้อัตโนมัติ และสลับไปใช้ช่องทางสำรองทันทีหากช่องทางหลักเชื่อมต่อไม่ได้หรือดาวน์โหลดไม่สำเร็จ
- **Adaptive Multi-Monitor UI Fix (`app.py` — `center_window` & `FingerprintImportDialog`):**
  - แก้ปัญหาปุ่มดำเนินการ/ซิงค์ในหน้าต่าง **นำเข้าเวลาสแกนนิ้ว (`FingerprintImportDialog`)** หายหรือหลุดขอบจอบนโน้ตบุ๊กที่ต่อจอนอกหรือตั้งค่า DPI Scaling 125%–150%
  - อัปเกรด `center_window` ให้ใช้ Win32 `MonitorFromWindow` + `GetMonitorInfoW` (`rcWork`) ตรวจจับพื้นที่ใช้งานจริงของจอที่เปิดอยู่ (รองรับหลายจอ/พิกัดติดลบ/ไม่ทับ Taskbar)
  - ปักหมุดแถบปุ่มด้านล่าง (`side="bottom"`) ก่อนเนื้อหาหลักและปรับพื้นที่กลางเป็น Scrollable พร้อมลด `minsize` เหลือ `700x460` ทำให้ปุ่มกดมองเห็นตลอดเวลาในทุกขนาดหน้าจอ
- **Zero-Corruption Excel Save & Timestamped Auto-Backup (`app.py`):**
  - แก้สาเหตุไฟล์ `.xlsm`/`.xlsx` เสียหายหลังกรอกสแกนนิ้ว:
    - ปรับ `restore_workbook_drawings` ให้ normalize พาธความสัมพันธ์ (`/xl/drawings/...` == `../drawings/...`) ตัดความสัมพันธ์ drawing ซ้ำซ้อน (`rId1`/`rId2`) และใส่ `xmlns:r` ในตำแหน่ง OOXML ที่ถูกต้อง
    - เพิ่ม `_sanitize_excel_text` ล้างอักขระควบคุมต้องห้ามใน XML 1.0 ที่อาจติดมากับไฟล์สแกนนิ้ว `.csv`/`.txt`
    - เพิ่ม `verify_excel_package_integrity` ตรวจสอบ CRC, XML syntax และความสอดคล้องของ `r:id` ทั้งหมดบนไฟล์พัก (Safe Staging) ก่อนแทนที่ไฟล์จริงแบบ Atomic
    - เพิ่มการสำรองไฟล์ต้นฉบับอัตโนมัติแบบระบุวัน-เวลาในโฟลเดอร์ **`Backup_STAFF_TIME\`** ทุกครั้งก่อนบันทึก (ไม่เขียนทับไฟล์สำรองเดิม)

---

## [1.4.9] - 2026-11-21 (Macro Button & Drawing Relationship Sync Fix)

### Fixed
- **Excel `.xlsm` Drawing & Macro Button Preservation (`app.py`):**
  - แก้ปัญหา `extract_workbook_drawings` / `restore_workbook_drawings` กรณี `openpyxl` เรียงเลข `r:id` ใหม่ใน `sheet*.xml` (เช่น `rId2` ➔ `rId1`) แล้วไม่ตรงกับ `sheet*.xml.rels` เดิม ซึ่งทำให้ Excel แจ้ง `Removed Part: Drawing shape.` และลบปุ่ม Macro หลังบันทึกไฟล์
  - ปรับให้ซิงค์ `r:id` ระหว่าง `sheet*.xml`, `sheet*.xml.rels`, `xl/drawings/*`, `xl/media/*`, `vml`, และ `[Content_Types].xml` ให้ตรงกัน 100%

---

## [1.4.8] - 2026-11-18 (Half-Day Net Hours Audit, Morning Partial Leave & Cross-Day Midnight Checkout)

### Added & Fixed
- **Overnight & Cross-Day After-Midnight Checkout (`00:00 - 04:00 น.`, `app.py`):**
  - รองรับการสแกนเลิกงานหลังเที่ยงคืนถึง `04:00 น.` ทั้งกรณีอยู่ในวันเดิม (`07:20 01:25`) และกรณีที่เครื่องสแกนบันทึกเวลา `00:00 - 04:00 น.` ไว้ใน **ชีท/ไฟล์ของวันถัดไป (`D+1`)** โดยย้ายเวลาต้นวันของ `D+1` กลับมาต่อท้ายวันเดิม (`D`) อัตโนมัติทั้งตอนนำเข้าสแกนนิ้ว (`inject_fingerprint_scans_to_workbook`), ประมวลผลฝังค่า Excel (`evaluate_all_records`), และตรวจเวลา (`analyze_attendance_anomalies`)
  - ฝังเวลาออกปัดเศษลงช่วง 30 นาที (เช่น `01:25 -> 01:00`) ลงช่อง `Check-Out` พร้อมปรับสูตรคำนวณชั่วโมงข้ามคืน (`MOD(L-K,1)` และ `MIN(L+IF(L<K,1,0), TIME(13,0,0))`) และแก้บั๊ก `assigned_checkouts` ให้แยก key ตามชีทป้องกันการชนกันเมื่อทำงานดึกหลายคืนติดกัน
- **Partial Leave Side Detection (`app.py`):**
  - แยกแยะการลาไม่เต็มวันช่วงเช้า (เช่น เคส `5403` ลาป่วยเช้า 2 ชม.) ออกจากช่วงบ่ายอย่างแม่นยำ ฝัง `Check-in = 07:30` และคืนค่าสูตร `Check-Out` ที่เคยถูกฝังผิดพลาดเมื่อไม่มีสแกนออกหรือใบแจ้งฯ
- **Incomplete 8h Net Hours / Half-Day Leave Rule (`app.py`):**
  - ตรวจจับพนักงานที่ทำงานสุทธิไม่ครบ `8 ชม.` (หักพักเที่ยง 12:00–13:00 น.) และเข้าข่ายต้องมีใบลาครึ่งวันเช้า/บ่าย ลงหมวด `'ไม่ครบ 8 ชม. (ขาดใบลา)'` พร้อมการ์ด KPI ใบที่ 5 ในหน้าต่าง `AnomalyDialog` และคอลัมน์ในชีท `'ไม่มีแจ้งในระบบ'` (โดยไม่ติดตามกรณีเข้าสายช่วงเช้าที่อยู่ถึงเวลาเลิกงานปกติ)

---

## [1.4.7] - 2026-11-18 (CNTIWEB Waiting Approve Sync Support)

### Added & Fixed
- **CNTIWEB Leave Sync (`cntiweb_sync.py`, `cntiweb_dialog.py`, `app.py`):**
  - แก้ปัญหาเดิมที่ CNTIWEB Sync ส่งค่า `&st=2` ทำให้ดึงมาเฉพาะรายการ **`Complete`** และขาดรายการสถานะ **`Waiting Approve` (รออนุมัติ)** ทั้งที่พนักงานยื่นลาเข้าระบบแล้ว
  - อัปเดตให้ `fetch_leave_data_from_cntiweb` วิเคราะห์ `<select name="st">` บนหน้า CNTIWEB และดึงทั้ง **`Complete` + `Waiting Approve`** พร้อมกัน (และยังคงคัดรายการยกเลิก/ไม่อนุมัติ เช่น `Cancel`, `Reject`, `Disapprove`, `ยกเลิก`, `ไม่อนุมัติ` ออกเสมอ)
  - เพิ่มตัวเลือก `☑ รวมรายการสถานะ 'รออนุมัติ' (Waiting Approve) ด้วย` ในหน้าต่างซิงค์ CNTIWEB (ติ๊กเปิดเป็นค่าเริ่มต้น) พร้อมรายงานยอดแยก *"อนุมัติแล้ว / รออนุมัติ"*
  - รองรับการคัดกรองสถานะใน `parse_approval_records` และ `parse_attendance_records` เมื่อนำเข้าไฟล์ Excel จาก CNTIWEB ด้วยเช่นกัน
- **UI Layout Fix (`app.py`):**
  - แยกแถวป้าย Pill (`📄 XLSX / XLSM / XLS`, `📦 สูงสุด 50 MB`, `⚡ ตรวจจับคอลัมน์อัตโนมัติ`) ให้วางเต็มความกว้างกล่อง Dropzone ป้องกันการโดนปุ่ม *"เลือกไฟล์"* บีบตัดขอบซ้าย/ขวา โดยคงขนาดตัวอักษรเดิม 100%

---

## [1.4.6] - 2026-11-18 (Google Drive Auto-Updater & Holiday Anomaly Skip Options)

### Added
- **Google Drive Auto-Updater (`auto_updater.py` & `app.py`):**
  - ย้ายระบบตรวจสอบเวอร์ชันและดาวน์โหลดอัปเดตอัตโนมัติจาก GitHub (ที่ถูกบล็อก) มาเป็น **Google Drive** เต็มรูปแบบ (`https://drive.google.com/drive/folders/1EmeLDa8UQrkTeTBcy9X4FwE6IvhcSwq8`)
  - รองรับทั้ง **ลิงก์โฟลเดอร์ Google Drive**, **ลิงก์ `version.json`**, และ **ลิงก์ไฟล์ `.exe` / `.zip` โดยตรง** โดยไม่ต้องให้เครื่องลูกข่ายล็อกอิน Google Account
  - รองรับการดาวน์โหลดไฟล์ขนาดใหญ่ (>100 MB) ผ่านหน้า Virus Scan Warning ของ Google Drive พร้อมตรวจเช็ค Magic Header (`MZ`/`PK`), SHA-256 และคงระบบ Atomic Rollback 6 ขั้นตอนครบถ้วน
  - แสดงคำแนะนำขั้นตอนเปิดสิทธิ์แชร์อัตโนมัติเมื่อโฟลเดอร์ยังไม่ได้ตั้งเป็น "ทุกคนที่มีลิงก์สามารถดูได้"
- **Holiday & Sunday Skip Options in Anomaly Analyzer (`⚠️ ตรวจเวลา`):**
  - เพิ่ม 2 ตัวเลือกแบบแยกอิสระในหน้าต่างตรวจเวลา/กรอกชีท `'ไม่มีแจ้งในระบบ'`:
    - `☑ ไม่นับวันอาทิตย์ (ปกติไม่รับใบแจ้งฯ)` *(ค่าเริ่มต้น: เปิด)*
    - `☑ ไม่นับวันหยุดบริษัท (นักขัตฤกษ์)` *(ค่าเริ่มต้น: เปิด)*
  - จดจำค่าที่เลือกลงใน `settings.json` และส่งต่อเข้าสู่ทั้งการกรอกลงชีท `'ไม่มีแจ้งในระบบ'` ด้วยตนเองและการอัปเดตอัตโนมัติหลังประมวลผลหลัก
  - แสดงป้ายจำนวนรายการวันอาทิตย์/วันหยุดบริษัทที่คัดกรองออกแบบ Real-time พร้อมอัปเดต KPI และ Health Gauge ทันที

---

## [1.3.0] - 2026-11-06 (Batch Fingerprint Importer & Direct Ingestion)

### Added
- **Batch Fingerprint Time Importer (ระบบนำเข้าเวลาสแกนลายนิ้วมือหลายไฟล์พร้อมกัน):**
  - รองรับการนำเข้าไฟล์จากเครื่องสแกนนิ้ว (.csv, .xlsx, .xls, .txt) โดยสามารถเลือกพร้อมกันได้หลายไฟล์ (Multi-File Selection) เช่น งวด 7 วันเลือก 7 ไฟล์ได้ทันที
  - ดึงข้อมูลเวลาสแกนดิบ (Time) กรอกลงในช่อง E (scan_col) ของชีทรายวันที่ตรงกัน (ตรงวัน) และแถวพนักงานที่ตรงกัน (ตรงเลข AC-No / ชื่อ) อัตโนมัติ
  - รองรับการบันทึกทับไฟล์เดิมทันที (Direct Overwrite) โดยไม่สร้างไฟล์สำรอง เพื่อความสะดวกในการนำไฟล์ไปประมวลผลต่อ
- **Bento Grid Fingerprint Dialog (สถาปัตยกรรม Bento Grid):**
  - ออกแบบหน้าต่างนำเข้าตามแนวคิด Bento Grid: แสดงการ์ดไฟล์เป้าหมาย, การ์ด Drag & Drop หลายไฟล์, แถบ Bento KPI Cards 4 ช่อง (จำนวนไฟล์, จำนวนวัน, พนักงาน, เวลาสแกน), และตารางพรีวิวการจับคู่รายวัน
  - ตัวหนังสือขนาดใหญ่ระดับ Senior-Friendly (หัวเรื่อง 28px Bold, ตัวเลข KPI 36px Bold, เนื้อหา 18px)
- **Header Command Bar Integration:**
  - เพิ่มปุ่มนำทาง `📥 สแกนนิ้ว` ใน Command Bar ด้านบน จัดระยะห่างและกำหนดความกว้างเฉพาะเพื่อป้องกันการล้นกรอบและไม่ทับซ้อนกับปุ่มอื่นในทุกขนาดหน้าจอ

---

## [1.2.9] - 2026-11-05 (Universal Edition — Senior-Friendly Typography & Anti-Clipping Architecture)

### Added
- **Senior-Friendly DB Airy Std Rounded Boosted Baseline (100% Boost):**
  - Scaled base font hierarchy across the entire application: Title (`35px`), Section Headings (`22px`), Body/Buttons (`20px`), Primary CTA (`24px`), Console Log (`18px`).
  - High-DPI legibility enhancement ensuring effortless readability on modern 1080p, 2K, and 4K displays.
- **Native Dual-Weight Vector Font Pairing:**
  - Configured `DB Airy Std Rounded Bd` for true vector bolding and `DB Airy Std Rounded Med` for regular text.
  - Completely resolved Windows GDI synthetic bolding corruption on Thai combining characters (e.g., `แ` and upper tone marks no longer render as black squares).
- **Workflow Stepper 2-Row Vertical Stack:**
  - Redesigned 6 workflow step cards into a 2-row vertical stack (`height=54px`) where step titles and subtitles have full horizontal width.
  - Completely resolved horizontal subtitle truncation (`✓ พร้อมใช้งาน`, `✓ กำหนดแล้ว` fully visible).
- **Proportional Component Expansion & Anti-Clipping:**
  - Expanded Header height to `68px`, Segmented buttons to `220px` / `210px`, and Navigation pills to `38px`.
  - Expanded Source File entry boxes to `44px` height, browse buttons to `110x44px`, and chips to `54px` height with `เปลี่ยนไฟล์` (`95x36px`) and `ล้าง` (`54x36px`).
  - Action Center buttons expanded: Pre-Check Preview (`240x52px`) and Start Processing (`260x52px`).
- **Dynamic Tag Fonts for Activity Log:**
  - Activity log tags (`tag_success`, `tag_skip`, `tag_warn`, `tag_info`, `tag_normal`) now bind directly to dynamic named CTkFonts, retaining scalable sizes across theme switches and font zooms.

### Fixed
- Fixed developer name typo in all locations to คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK).
- Fixed Windows GDI algorithmic bolding issue by utilizing native bold font (`DB Airy Std Rounded Bd`).

## [1.2.8] - 2026-11-05 (Universal Edition — Microsoft Fluent Premium Adaptive Redesign)

### Added
- **Microsoft Fluent 2 Adaptive Design System:**
  - Full dual-theme engine supporting **🖥️ System (Auto-detect via `darkdetect`)**, **☀️ Light Mode**, and **🌙 Dark Mode**.
  - Centralized design tokens:
    - Light: Background `#F3F5F9`, Surface `#FFFFFF`, Subtle Surface `#E8EDF5`, Primary Text `#1D2939`, Accent `#2563EB`, Success `#16865C`.
    - Dark: Background `#171A21`, Surface `#222731`, Subtle Surface `#2D3542`, Primary Text `#F1F5F9`, Accent `#3B82F6`, Success `#34D399`.
  - Windows 11 Native DWM Titlebar auto-synchronization for both Light and Dark modes (`DwmSetWindowAttribute`).
  - Persistent theme preference saved in `settings.json`.
- **Embedded Dynamic Font Engine:**
  - Bundled premium fonts in `assets/fonts/`: **`Prompt` (Cadson Demak modern loopless Thai)**, **`SF Pro Display`**, and **`IBM Plex Sans Thai`**.
  - Dynamically registers fonts into Windows memory via Windows GDI `AddFontResourceExW(FR_PRIVATE)` without requiring admin rights or installation.
- **Enhanced Developer Activity Console:**
  - Segmented category filter tabs: `ทั้งหมด`, `✓ สำเร็จ`, `ℹ️ ข้อมูล`, `⚠️ เตือน/ผิดพลาด`.
  - Copy to clipboard (`📋 คัดลอก`) and clear log (`🧹 ล้าง`).
  - Timestamped entries with monospace alignment.
- **3-Column Grid Smart File Cards:**
  - Fixed status badge (Col 0), Smart Middle Ellipsis filename with full-path tooltip (Col 1), and pinned action buttons ("เปลี่ยน...", "ล้าง") docked strictly to the right (`sticky="e"`).
- **Verified Zero-Dependency Build:**
  - PyInstaller build bundling fonts and Microsoft Visual C++ Runtime & UCRT DLLs into standalone `LeaveAutomation.exe` (~130 MB).

### Fixed
- Replaced legacy `Tahoma` font across all windows and modal dialogs with modern `Prompt` / `SF Pro Display`.
- Replaced hardcoded `#0f172a` headers in all 6 modal dialogs with adaptive Fluent surface tokens.
- Fixed button clipping and disappearing issues on file cards when filenames wrap or window resizes.
- Auto-Fix holiday/Sunday 15:00 checkout logic for afternoon scans.

---

## [1.2.7] - 2026-10-26
- Added multi-scaling font zoom controls (100%, 115%, 125%).
- Introduced Smart Pre-Check simulation engine before final save.
- Added automatic column detection for Buddhist Era (2569) sheets.

---

## [1.2.0] - 2026-10-21
- Added automatic backup system (`_backup`, `_updated`).
- Integrated CNTIWEB leave approval parser.
- Added Drag & Drop file upload capabilities.
