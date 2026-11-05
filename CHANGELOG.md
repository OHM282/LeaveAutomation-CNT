# บันทึกประวัติการเปลี่ยนแปลง (Changelog)
## โครงการ: CNT STAFF TIME AUTOMATION
### บริษัท คริสเตียนีและนีลเส็น (ไทย) จำกัด (มหาชน) — Christiani & Nielsen (Thai) PCL.
### ผู้พัฒนาหลัก: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK) | ติดต่อ: 063-960-4230

All notable changes to this project will be documented in this file.
The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

---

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
