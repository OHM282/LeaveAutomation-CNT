# บันทึกประวัติการเปลี่ยนแปลง (Changelog)
## โครงการ: CNT STAFF TIME AUTOMATION
### บริษัท คริสเตียนีและนีลเส็น (ไทย) จำกัด (มหาชน) — Christiani & Nielsen (Thai) PCL.
### ผู้พัฒนาหลัก: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK) | ติดต่อ: 063-960-4230

All notable changes to this project will be documented in this file.
The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

---

## [1.2.8] - 2026-11-05 (Universal Edition — Apple Liquid Glass Soft Light)

### Added
- **Apple Liquid Glass Hybrid Design Language:**
  - Soft neutral light canvas (`#F5F6FA`) replacing harsh dark navy/pure black surfaces.
  - Light Frosted Glass Header (`#FFFFFF` + Subdivider `#E5E7EB`) with high-contrast typography and borderless Christiani & Nielsen logo.
  - Floating Elevated Content Cards (`#FFFFFF`) with 1px hairline border (`#D8DCE3`).
  - Graphite Developer Activity Console (`#1D1D1F`) with soft gray text (`#E5E5EA`) and semantic log status tags (`[SUCCESS]`, `[INFO]`, `[WARN]`, `[ERROR]`).
  - Windows 11 Light DWM Titlebar synchronization (`#FFFFFF`).
- **Resilient File Hub 3-Column Grid:**
  - Column 0: Fixed status badge.
  - Column 1: Filename with Smart Middle Ellipsis truncation (`format_display_filename`).
  - Column 2: Pinned action buttons ("เปลี่ยน...", "ล้าง") strictly docked to the right (`sticky="e"`), permanently resolving the button clipping / disappearing bug.
- **Developer & Support Branding:**
  - Explicitly added developer contact information: **063-960-4230 (คุณวีรวัช ธำรงดุลภาค / WERAWAT THAMRONGDULLAPARK)** across footer, terminal startup banner, and user manual dialog.
- **Project Engineering Intelligence System:**
  - Created `AGENTS.md`, `ARCHITECTURE.md`, `DESIGN_SYSTEM.md`, `REGRESSION_TESTS.md`, and `CHANGELOG.md`.
  - Installed 6 dedicated workspace skills: `apple-liquid-glass-desktop-ui`, `tkinter-desktop-engineering`, `legacy-python-safe-refactor`, `excel-regression-testing`, `windows-pyinstaller-release`, and `desktop-visual-qa`.

### Changed
- **Typography & Font Scaling Resilience:**
  - Enforced Thai font fallback: `Noto Sans Thai` > `IBM Plex Sans Thai` > `Tahoma` > `Segoe UI`.
  - Expanded font scaling segmented control width to 220px to prevent digit truncation (`.00%` -> `100%`).
  - Compacted column configuration toggle button text (`⚙️ [+] กำหนดตำแหน่งคอลัมน์ (A–Q, แถว 2)`) to avoid overflow at 125% zoom.
  - Modernized `ModernToolTip` to Graphite `#1D1D1F` with `#3A3A3C` hairline border and `#F5F6FA` text.

### Fixed
- **Missing Action Button Bug:** Action buttons ("เปลี่ยน...", "ล้าง") clipping or disappearing on long filenames or window resize.
- **Holiday/Sunday 15:00 Shift Checkout:** Automatic 15:00 checkout for afternoon scans (12:00–16:00) on Sunday or days marked "น", preventing unfair 4-hour deductions.
- **Missing DLL Error on Client PCs:** Bundled complete set of Microsoft Visual C++ Runtime and UCRT DLLs into PyInstaller build.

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
