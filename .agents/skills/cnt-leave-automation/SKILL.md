---
name: cnt-leave-automation
description: >-
  Project-specific governance, business rules, Excel OOXML safety protocol,
  module architecture, and release runbook for CNT STAFF TIME AUTOMATION
  (OHM282/LeaveAutomation-CNT). Activate whenever modifying leave/attendance
  calculation rules, STAFF TIME Excel sheets, CNTIWEB sync, PyInstaller builds,
  or releasing new versions.
---

# CNT STAFF TIME AUTOMATION — Project Skill (`OHM282/LeaveAutomation-CNT`)

**Owner / Developer:** คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK) | Tel: `063-960-4230`  
**Repo:** `D:\WRT\LEAVE AUTOMATION` (`https://github.com/OHM282/LeaveAutomation-CNT`)  
**Google Drive Mirror Folder:** `1EmeLDa8UQrkTeTBcy9X4FwE6IvhcSwq8`

---

## 1. Architecture & Module Map

- **`time_rules.py`** — Pure business logic (zero Tkinter/UI, zero disk writes):
  - Constants: `AFTER_MIDNIGHT_CHECKOUT_CUTOFF = 4.0`, `COMPANY_HOLIDAYS_2026`, `COMPANY_HOLIDAYS_2027`
  - Time & scan rules: `to_decimal_hours`, `calculate_checkout_time`, `calculate_holiday_checkout_time`, `calculate_checkin_time_ceiling`, `check_fingerprint_scans`, `calculate_net_work_hours`, `merge_scan_times`
  - Leave & holiday rules: `clean_leave_text`, `get_leave_code`, `is_unpaid_leave`, `is_partial_unpaid_leave_text`, `parse_leave_duration`, `is_partial_leave_afternoon`, `evaluate_half_day_leave_requirement`, `is_company_holiday`
- **`excel_engine.py`** — Excel I/O, Safe OOXML preservation, Backup, Formula upgrade, Fingerprint injection:
  - Safe workbook I/O: `read_excel_safely`, `detect_daily_sheet_columns`, `resolve_workbook_columns`, `map_workbook_sheets`
  - Formula helpers: `_adapt_overnight_row_formulas`, `build_lunch_aware_total_formula`, `is_legacy_flat_lunch_formula`, `upgrade_legacy_total_formulas_in_workbook`
  - OOXML safety: `_sanitize_excel_text`, `_normalize_ooxml_target`, `extract_workbook_drawings`, `_insert_sheet_drawing_tag`, `restore_workbook_drawings`, `verify_excel_package_integrity`, `create_timestamped_backup`
  - Fingerprint import: `read_fingerprint_file`, `parse_multiple_fingerprint_files`, `inject_fingerprint_scans_to_workbook`, `_collect_cross_day_overnight_transfers`, `_carry_after_midnight_import_records`
- **`leave_processor.py`** — Shared evaluation, processing, and anomaly detection:
  - Parsers: `parse_approval_records`, `parse_attendance_records`
  - Core engine: `evaluate_all_records`, `simulate_all_changes`, `process_all_files`, `get_project_analytics`, `get_employee_details`
  - Anomaly engine: `analyze_attendance_anomalies`, `populate_unrecorded_sheet_in_workbook`, `fill_unrecorded_sheet`
- **`period_engine.py`** — Pure-Python replacement for Excel VBA `SetupNewPeriod` & `ToggleMissingDataHighlight` (`inspect_workbook_workflow_status`, `setup_new_period_in_workbook`, `toggle_audit_highlight_in_workbook` — zero `MsgBox` hang, zero BE/CE locale bug, full Safe Staging + `Backup_STAFF_TIME\`)
- **`guided_wizard.py`** — 6-Stage Senior Game-like Guided Wizard (`GuidedWizardFrame` — `[ 🧭 โหมดง่าย | ⚙️ โหมดเต็ม ]` toggle persisted in `settings.json`, Smart Auto-Detect & Skip)
- **`cntiweb_sync.py` / `cntiweb_dialog.py`** — CNTIWEB online sync (`HR_Leaved/list_cashier` & `HR_work_time/repost2`)
- **`auto_updater.py`** — Dual-channel auto-updater (GitHub Releases + Google Drive with automatic fallback)
- **`fluent_ui.py`** — Microsoft Fluent 2 / Apple Soft Light design tokens, `SmartFileCard`, `ActivityHistoryDialog`, `GameSplashScreen`
- **`app.py`** — Desktop UI shell + 8 Dialogs + **100% backward-compatible re-exports** of `time_rules`, `excel_engine`, `leave_processor`

---

## 2. Core Business Rules (Protected — Never Alter Without User Approval)

### A. Two Daily Sheet Column Layouts (Auto-Detected)
- **Old Layout:** `A`=AC-No, `B`=Name, `E`=Time, `G`=Leave Type, `J`=Time-In, `K`=Time-Out, `L`=Check-in, `M`=Check-Out, `P`=Hours, `Q`=Total/Leave Code
- **New Layout:** `A`=AC-No, `B`=Name, `E`=Time, `F`=Leave Type, `I`=Time-In, `J`=Time-Out, `K`=Check-in, `L`=Check-Out, `O`=Hours, `P`=Total/Leave Code

### B. Time Rounding & Special Workdays
- **Morning check-in (`Time-In`):** Ceiling to 30m, floor at `07:30` (`07:33 -> 08:00`).
- **Normal checkout slip (`calculate_checkout_time`):** Floor to 30m, minimum `16:30` (except overnight `00:00–04:00` and unpaid partial leave midday slips).
- **Holiday / Sunday afternoon scan (`12:00–16:00`):** Embed floored 30m checkout so Excel doesn't show `"ไม่ได้แสกน"`.
- **Overnight checkout (`00:00–04:00` of D+1):**
  - Carried from sheet `D+1` back onto sheet `D` (`_collect_cross_day_overnight_transfers` / `_carry_after_midnight_import_records`).
  - Embed floored 30m time into `Check-Out` and adapt formulas via `_adapt_overnight_row_formulas` (`MOD(L2-K2,1)` & `MIN(L2+IF(L2<K2,1,0), TIME(13,0,0))`).

### C. Leave & Attendance Rules
- **CNTIWEB Statuses:** Include both `Complete`/`Approved` AND `Waiting Approve` (`st=1` + `st=2`); exclude `Cancel`/`Reject`/`Disapprove`/`ยกเลิก`/`ไม่อนุมัติ`.
- **Leave Codes (Full-Day Only):** `ลาพักร้อน -> พ`, `ลาป่วย -> ป`, `ลากิจ / ลาไม่รับค่าจ้าง / อื่นๆ -> อ`, `วันหยุดบริษัทไม่มีสแกน -> น`.
- **Sunday & Company Holidays:** Multi-day or single-day leave on Sunday/Company Holiday is NOT counted as leave (company holiday with no scan gets `'น'`; with scan keeps Excel formula).
- **Paid Partial Leave:**
  - Afternoon (`is_partial_leave_afternoon == True`): embed `Check-Out = 16:30`, leave `Check-in` untouched (self-heal bogus hardcoded `Check-in`).
  - Morning (`False`, e.g., case `5403` 2h morning leave scanning `09:29`): embed `Check-in = 07:30`, leave `Check-Out` untouched (self-heal bogus hardcoded `16:30`).
- **Unpaid Partial Leave (`v1.5.2+` — e.g., case `6013`):**
  - **NEVER** embed `07:30` or `16:30` automatically — unpaid leave must yield **0 paid hours** in every case.
  - Self-heal previously hardcoded `16:30` / `07:30` back to the column's original formula when no supporting scan/slip exists.
  - Still flagged in `analyze_attendance_anomalies` as `ลืมสแกนออก` / `ลืมสแกนเข้า` `(รอใบแจ้งฯ)` until both punches or `มีใบแจ้งฯ` exist.
  - Attendance slips combined with unpaid partial leave use actual rounded time (`12:00` floor for midday checkout, `calculate_checkin_time_ceiling` for late/afternoon check-in) and merge `leave_type_col` (`<leave> / มีใบแจ้งฯ`) without overwriting leave text.
- **Half-Day Incomplete Hours (`incomplete_hours`):**
  - Flag normal workdays with `< 8.0` net hours (excluding `12:00–13:00` lunch) ONLY when missing half-day (`Check-in >= 12:00` or `Check-Out <= 14:00` / `< 16:00` with `'ไม่ได้แสกน'`). Do **NOT** chase ordinary morning late arrivals who stay until `>= 16:00`.
- **Legacy `Total` Formula Auto-Upgrade (`v1.5.3+`):**
  - Upgrade flat `=IF(O2=0, 0, O2-1)` / `=+P2-1` formulas on daily sheets AND sheet `DEMO` to lunch-overlap-aware formula (`12:00–13:00`, overnight-safe) so midday checkouts like `08:00–12:00` yield `4.00` instead of `3.00`. Never overwrite leave codes (`พ/ป/อ/น`) or manual numeric entries.

---

## 3. Excel `.xlsm` Safety Protocol (Zero-Corruption Rules)

1. **NEVER modify real user files in `D:\WRT\Downloads\CHROME\`** — always copy to a temporary directory before testing.
2. **Default save mode:** Overwrite original filename + create timestamped backup in `Backup_STAFF_TIME\` (keeps filename consistent for senior users).
3. **Every `.xlsm`/`.xlsx` save MUST go through Safe Staging:**
   - Capture `extract_workbook_drawings(path)` BEFORE `openpyxl` writes.
   - Sanitize strings via `_sanitize_excel_text`.
   - Save to `.staging_tmp` -> run `restore_workbook_drawings` (normalizes `/xl/drawings/...` vs `../drawings/...`, injects `xmlns:r` on `<drawing>`/`<legacyDrawing>`).
   - Run `verify_excel_package_integrity(tmp_path)` (ZIP CRC, XML parse, `r:id` resolution).
   - Atomic `os.replace` ONLY after verification passes.

---

## 4. UI / UX Rules (Senior-Friendly Single-Font Standard)

- Follow `AGENTS.md` Rule 3–6: Apple Soft Light / Fluent 2 tokens (`#F3F5F9` / `#FFFFFF` / `#007AFF`), **single comfortable font size** (`DB Airy Std Rounded`, **no font zoom button**), minimum button height `>= 38px`, readable dialog fonts (`>= 15pt`), pinned bottom action bars (`side="bottom"` packed BEFORE scrollable middle content) with Win32 `MonitorFromWindow` adaptive sizing for 125%–200% DPI & multi-monitor setups.

---

## 5. Verification & Release Runbook

1. **Fast Verification (run after every change):**
   ```powershell
   Set-Location 'D:\WRT\LEAVE AUTOMATION'
   python -m py_compile time_rules.py excel_engine.py leave_processor.py app.py cntiweb_sync.py cntiweb_dialog.py fluent_ui.py auto_updater.py test_rules.py
   python test_rules.py
   python -m unittest discover -s tests -v
   ```
2. **Build & Release via `release.ps1`:**
   - Dry-run build + ZIP + SHA256 check (no git push/release):
     ```powershell
     .\release.ps1 -Version "1.5.3" -DryRun
     ```
   - Full release (tests -> PyInstaller build -> ZIP -> `version.json` -> git commit/push -> GitHub Release `OHM282/LeaveAutomation-CNT`):
     ```powershell
     .\release.ps1 -Version "1.5.3"
     ```
   - Never commit `settings.json`. Keep `upx=False` and VC++ Runtime DLLs in `LeaveAutomation.spec`.
