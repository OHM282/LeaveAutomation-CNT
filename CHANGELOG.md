# บันทึกประวัติการเปลี่ยนแปลง (Changelog)
## โครงการ: CNT STAFF TIME AUTOMATION
### บริษัท คริสเตียนีและนีลเส็น (ไทย) จำกัด (มหาชน) — Christiani & Nielsen (Thai) PCL.
### ผู้พัฒนาหลัก: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK) | ติดต่อ: 063-960-4230

All notable changes to this project will be documented in this file.
The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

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
