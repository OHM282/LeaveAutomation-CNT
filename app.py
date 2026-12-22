"""
Christiani & Nielsen (Thai) Public Company Limited
CNT STAFF TIME AUTOMATION SUITE (Universal 2026 Edition)
=========================================================
ระบบบันทึกเวลาทำงานและประมวลผลการลาอัตโนมัติ สำหรับทุกหน่วยงานและโครงการของ CNT
ออกแบบตามหลัก Modern Enterprise UI 2026 & Senior-Friendly Typography

Features:
1. 🏖️ บันทึกการลาที่ได้รับการอนุมัติอัตโนมัติ (Leave Automation)
2. ⏰ บันทึกใบแจ้งการมาทำงาน (Attendance Notification / ลืมสแกนนิ้ว) พร้อมกฎปัดเศษลงช่วงละ 30 นาที
3. ⚙️ ระบบตั้งค่าคอลัมน์เป้าหมายในไฟล์ STAFF TIME แบบยืดหยุ่น (Custom Columns)
4. 🛡️ ระบบกันพลาด 5 ชั้น (Safeguards: สแกนครบ, Double-Check ชื่อ-รหัส, ตรวจข้อมูลขัดแย้ง, สแกนเดี่ยวซ้ำซ้อน, Audit Report)
5. 🔍 ตรวจสอบและแสดงรายการแก้ไขทั้งหมดก่อนบันทึกจริง (Pre-Check Preview All Changes)
6. 👤 ระบบตรวจสอบรายคน (Employee Quick Inspector)
7. 📈 สถิติภาพรวมโครงการ (STAFF TIME Project Analytics)
8. 📖 คู่มือการใช้งานแบบละเอียดฝังในโปรแกรม (Interactive User Manual)
9. 💾 บันทึกและจดจำการตั้งค่าและไฟล์ล่าสุดอัตโนมัติ (Auto-save Settings)
10. 🕒 ไอคอนนาฬิกาประจำโปรแกรม ไร้ไอคอนขนนก
11. 🔍 ฟอนต์ Tahoma ตัวใหญ่คมชัด อ่านสบายตาทั่วทั้งโปรแกรม
"""

import os
import sys
import io
import re
import json
import math
import csv
import zipfile
import shutil
import subprocess
import threading
import urllib.request
import urllib.error
from datetime import datetime, timedelta, time, date
import tkinter as tk
from tkinter import filedialog, messagebox
import tkinter.font as tkfont

# เปิด High-DPI ให้ตัวหนังสือคมชัด ไม่เบลอบนจอความละเอียดสูง
try:
    import ctypes
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

# ตั้งค่า AppUserModelID เพื่อให้ Windows Taskbar แสดงไอคอนนาฬิกา
try:
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("cnt.stafftime.automation.ohm282")
except Exception:
    pass

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from PIL import Image, ImageDraw, ImageTk
import customtkinter as ctk
from cntiweb_sync import is_excluded_leave_status, is_waiting_leave_status
from cntiweb_dialog import CNTIWEBSyncDialog
from auto_updater import (
    DEFAULT_GDRIVE_SOURCE,
    DEFAULT_GITHUB_REPO,
    verify_exe_integrity,
    verify_zip_integrity,
    extract_exe_from_zip,
    build_powershell_updater_script,
    execute_powershell_updater,
    parse_version_tuple,
    is_newer_version,
    check_gdrive_update,
    check_github_update,
    check_dual_source_update,
    download_gdrive_file_with_progress,
    download_update_file_with_progress,
    parse_gdrive_source,
    parse_github_repo
)
from fluent_ui import (
    FluentDesignTokens,
    ActivityHistoryDialog,
    SmartFileCard,
    OverwriteConfirmationDialog,
    GameSplashScreen
)
from period_engine import (
    SHIFT_OPTIONS,
    GRACE_OPTIONS,
    parse_flexible_date,
    inspect_workbook_workflow_status,
    setup_new_period_in_workbook,
    toggle_audit_highlight_in_workbook,
)
from guided_wizard import GuidedWizardFrame

# ข้อมูลเวอร์ชันและการอัปเดต (Auto-Update Configuration - GitHub + Google Drive)
APP_VERSION = "1.6.0"

# -------------------------------------------------------------
# ตัวช่วยจัดการไอคอนนาฬิกา & พาธไฟล์ (Clock Icon & Path Helpers)
# -------------------------------------------------------------

def get_resource_path(relative_name):
    """ดึง Path ของไฟล์ Resource รองรับทั้งขณะ Dev และใน PyInstaller .exe"""
    if hasattr(sys, '_MEIPASS'):
        return os.path.join(sys._MEIPASS, relative_name)
    return os.path.join(os.path.abspath(os.path.dirname(__file__)), relative_name)


def load_embedded_fonts():
    """ลงทะเบียนฟอนต์ที่ฝังมากับโปรแกรม (Prompt, SF Pro Display, IBM Plex Sans Thai) เข้าสู่หน่วยความจำของ Windows ชั่วคราว"""
    try:
        import ctypes
        from ctypes import wintypes
        AddFontResourceExW = ctypes.windll.gdi32.AddFontResourceExW
        AddFontResourceExW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, ctypes.c_void_p]
        AddFontResourceExW.restype = ctypes.c_int
        FR_PRIVATE = 0x10

        fonts_dir = get_resource_path(os.path.join("assets", "fonts"))
        if os.path.exists(fonts_dir):
            for fname in os.listdir(fonts_dir):
                if fname.lower().endswith((".ttf", ".otf")):
                    fpath = os.path.join(fonts_dir, fname)
                    AddFontResourceExW(fpath, FR_PRIVATE, 0)
    except Exception:
        pass


def get_best_ui_font():
    """ค้นหาและเลือกฟอนต์ที่ดีที่สุดที่พร้อมใช้งาน: DB Airy Std Rounded Med > DB Airy Std Rounded > DB Airy Std Med > DB Airy Std > Prompt > SF Pro Display > IBM Plex Sans Thai > Leelawadee UI > Segoe UI > Tahoma"""
    try:
        import tkinter as tk
        r = tk.Tk()
        r.withdraw()
        fams = set(r.tk.call("font", "families"))
        r.destroy()
    except Exception:
        fams = set()

    for c in [
        "DB Airy Std Rounded Med",
        "DB Airy Std Rounded",
        "DB Airy Std Med",
        "DB Airy Std",
        "Prompt",
        "SF Pro Display",
        "IBM Plex Sans Thai",
        "Leelawadee UI",
        "Segoe UI",
        "Tahoma"
    ]:
        if c in fams:
            return c
    return "Tahoma"


def get_best_ui_font_bold():
    """ค้นหาและเลือกฟอนต์ตัวหนา (True Vector Bold) เพื่อป้องกัน GDI Synthetic Bolding ทับซ้อนตัวอักษรไทย: DB Airy Std Rounded Bd > DB Airy Std Bd > Prompt > SF Pro Display > IBM Plex Sans Thai > Leelawadee UI > Segoe UI > Tahoma"""
    try:
        import tkinter as tk
        r = tk.Tk()
        r.withdraw()
        fams = set(r.tk.call("font", "families"))
        r.destroy()
    except Exception:
        fams = set()

    for c in [
        "DB Airy Std Rounded Bd",
        "DB Airy Std Bd",
        "DB Airy Caps Rounded Bd",
        "Prompt",
        "SF Pro Display",
        "IBM Plex Sans Thai",
        "Leelawadee UI",
        "Segoe UI",
        "Tahoma"
    ]:
        if c in fams:
            return c
    return get_best_ui_font()


# โหลดฟอนต์พรีเมียมเข้าระบบและเลือกลำดับฟอนต์ที่ดีที่สุด
load_embedded_fonts()
DEFAULT_UI_FONT = get_best_ui_font()
DEFAULT_UI_FONT_BOLD = get_best_ui_font_bold()

# -------------------------------------------------------------
# Advanced Thai Typography Shaper (OpenType GSUB -> WinThai / MacThai PUA Adapter)
# แก้ปัญหา GDI ExtTextOutW ใน Tkinter ไม่รัน OpenType GSUB ทำให้วรรณยุกต์ซ้อนสระบน (เช่น เพื่อ) ชนกัน
# ฟอนต์ DB Airy Std Rounded มี PUA U+F700 - U+F71A ครบทุกตัว ทำให้แสดงผลสวยงาม 100% โดยไม่ต้องแก้ฟอนต์
# -------------------------------------------------------------
UPPER_VOWELS = {0x0E31, 0x0E34, 0x0E35, 0x0E36, 0x0E37, 0x0E47, 0x0E4D}
TONE_LEVEL2 = {0x0E48: 0xF713, 0x0E49: 0xF714, 0x0E4A: 0xF715, 0x0E4B: 0xF716, 0x0E4C: 0xF717}
TALL_CONSONANTS = {0x0E1B, 0x0E1D, 0x0E1F, 0x0E2C}
VOWELS_LEFT = {0x0E31: 0xF710, 0x0E34: 0xF701, 0x0E35: 0xF702, 0x0E36: 0xF703, 0x0E37: 0xF704, 0x0E47: 0xF711, 0x0E4D: 0xF712}
TONES_LEFT_LV1 = {0x0E48: 0xF705, 0x0E49: 0xF706, 0x0E4A: 0xF707, 0x0E4B: 0xF708, 0x0E4C: 0xF709}
LOWER_VOWELS = {0x0E38: 0xF718, 0x0E39: 0xF719, 0x0E3A: 0xF71A}
TAIL_CUT_CONSONANTS = {0x0E0D: 0xF70F, 0x0E10: 0xF700}
DEEP_CONSONANTS = {0x0E0E, 0x0E0F}

def shape_thai_text(text):
    """แปลงรหัสอักขระไทยที่มีสระบนซ้อนวรรณยุกต์ หรือพยัญชนะหางยาว ให้เป็น PUA เพื่อให้ GDI เรนเดอร์ถูกต้อง 100%"""
    if not text or not isinstance(text, str):
        return text
    chars = list(text)
    out = []
    i = 0
    n = len(chars)
    while i < n:
        c = chars[i]
        code = ord(c)
        # 0. แก้บั๊กตาราง kerning ของฟอนต์ DB Airy Std Rounded Bd สำหรับคู่ ข + ึ (กว้างผิดปกติ 266px -> ใช้ PUA U+F703 กว้าง 11px ปกติ)
        if code == 0x0E02 and i + 1 < n and ord(chars[i+1]) == 0x0E36:
            out.append(c)
            out.append(chr(0xF703))
            if i + 2 < n and ord(chars[i+2]) in TONE_LEVEL2:
                out.append(chr(TONE_LEVEL2[ord(chars[i+2])]))
                i += 3
                continue
            i += 2
            continue

        # 1. พยัญชนะหางยาว (ป ฝ ฟ ฬ) + สระบน หรือ วรรณยุกต์
        if code in TALL_CONSONANTS and i + 1 < n:
            next_code = ord(chars[i+1])
            if next_code in UPPER_VOWELS:
                vowel_char = chr(VOWELS_LEFT.get(next_code, next_code))
                out.append(c)
                if i + 2 < n and ord(chars[i+2]) in TONE_LEVEL2:
                    tone_char = chr(TONE_LEVEL2[ord(chars[i+2])])
                    out.append(vowel_char)
                    out.append(tone_char)
                    i += 3
                    continue
                else:
                    out.append(vowel_char)
                    i += 2
                    continue
            elif next_code in TONES_LEFT_LV1:
                out.append(c)
                out.append(chr(TONES_LEFT_LV1[next_code]))
                i += 2
                continue

        # 2. สระบนทั่วไป (ั ิ ี ึ ื ็ ํ) + วรรณยุกต์ (่ ้ ๊ ๋ ์) -> ยกวรรณยุกต์ขึ้นเป็นชั้น 2
        if code in UPPER_VOWELS and i + 1 < n:
            next_code = ord(chars[i+1])
            if next_code in TONE_LEVEL2:
                out.append(c)
                out.append(chr(TONE_LEVEL2[next_code]))
                i += 2
                continue

        # 3. พยัญชนะตัดเชิง (ญ ฐ) + สระล่าง (ุ ู ฺ)
        if code in TAIL_CUT_CONSONANTS and i + 1 < n:
            next_code = ord(chars[i+1])
            if next_code in LOWER_VOWELS:
                out.append(chr(TAIL_CUT_CONSONANTS[code]))
                out.append(chr(LOWER_VOWELS[next_code]))
                i += 2
                continue

        # 4. พยัญชนะหางล่างยาว (ฎ ฏ) + สระล่าง
        if code in DEEP_CONSONANTS and i + 1 < n:
            next_code = ord(chars[i+1])
            if next_code in LOWER_VOWELS:
                out.append(c)
                out.append(chr(LOWER_VOWELS[next_code]))
                i += 2
                continue

        out.append(c)
        i += 1
    return "".join(out)

def install_thai_shaper():
    """แพตช์ CustomTkinter และ Tkinter ทั่วทั้งระบบให้อักขระภาษาไทยถูกคำนวณผ่าน Shaper อัตโนมัติ"""
    targets = [
        ctk.CTkLabel,
        ctk.CTkButton,
        ctk.CTkCheckBox,
        ctk.CTkRadioButton,
        ctk.CTkSwitch,
        ctk.CTkOptionMenu,
        ctk.CTkComboBox,
        tk.Label,
        tk.Button
    ]
    for cls in targets:
        orig_init = cls.__init__
        def make_init(orig_fn):
            def new_init(self, *args, **kwargs):
                if "text" in kwargs and isinstance(kwargs["text"], str):
                    kwargs["text"] = shape_thai_text(kwargs["text"])
                orig_fn(self, *args, **kwargs)
            return new_init
        cls.__init__ = make_init(orig_init)

        if hasattr(cls, "configure"):
            orig_conf = cls.configure
            def make_conf(orig_fn):
                def new_conf(self, *args, **kwargs):
                    if "text" in kwargs and isinstance(kwargs["text"], str):
                        kwargs["text"] = shape_thai_text(kwargs["text"])
                    return orig_fn(self, *args, **kwargs)
                return new_conf
            cls.configure = make_conf(orig_conf)
            if hasattr(cls, "config"):
                cls.config = cls.configure

    # แพตช์ Tkinter Widget Dictionary setter (w["text"] = ...)
    orig_setitem = tk.Widget.__setitem__
    def new_setitem(self, key, value):
        if key == "text" and isinstance(value, str):
            value = shape_thai_text(value)
        return orig_setitem(self, key, value)
    tk.Widget.__setitem__ = new_setitem

install_thai_shaper()


# -------------------------------------------------------------
# Microsoft Fluent 2 Design Tokens (Adaptive Dual-Mode)
# -------------------------------------------------------------
FLUENT_LIGHT = {
    "bg": "#F3F5F9",
    "surface": "#FFFFFF",
    "subtle_surface": "#E8EDF5",
    "primary_text": "#1D2939",
    "secondary_text": "#667085",
    "border": "#E2E7EF",
    "accent": "#2563EB",
    "accent_hover": "#1D4ED8",
    "success": "#16865C",
    "success_hover": "#116746",
    "warning": "#A96808",
    "error": "#C93636",
    "console_bg": "#1E222B",
    "console_text": "#E5E7EB",
}

FLUENT_DARK = {
    "bg": "#171A21",
    "surface": "#222731",
    "subtle_surface": "#2D3542",
    "primary_text": "#F1F5F9",
    "secondary_text": "#AAB4C3",
    "border": "#384252",
    "accent": "#3B82F6",
    "accent_hover": "#2563EB",
    "success": "#34D399",
    "success_hover": "#10B981",
    "warning": "#FBBF24",
    "error": "#F87171",
    "console_bg": "#12141A",
    "console_text": "#E2E8F0",
}

# Semantic Dual-Tuple Tokens สำหรับ CustomTkinter (Light, Dark)
COLOR_APP_BG = (FLUENT_LIGHT["bg"], FLUENT_DARK["bg"])
COLOR_SURFACE = (FLUENT_LIGHT["surface"], FLUENT_DARK["surface"])
COLOR_SUBTLE_SURFACE = (FLUENT_LIGHT["subtle_surface"], FLUENT_DARK["subtle_surface"])
COLOR_TEXT_PRIMARY = (FLUENT_LIGHT["primary_text"], FLUENT_DARK["primary_text"])
COLOR_TEXT_SECONDARY = (FLUENT_LIGHT["secondary_text"], FLUENT_DARK["secondary_text"])
COLOR_BORDER = (FLUENT_LIGHT["border"], FLUENT_DARK["border"])
COLOR_ACCENT = (FLUENT_LIGHT["accent"], FLUENT_DARK["accent"])
COLOR_ACCENT_HOVER = (FLUENT_LIGHT["accent_hover"], FLUENT_DARK["accent_hover"])
COLOR_SUCCESS = (FLUENT_LIGHT["success"], FLUENT_DARK["success"])
COLOR_SUCCESS_HOVER = (FLUENT_LIGHT["success_hover"], FLUENT_DARK["success_hover"])
COLOR_WARNING = (FLUENT_LIGHT["warning"], FLUENT_DARK["warning"])
COLOR_ERROR = (FLUENT_LIGHT["error"], FLUENT_DARK["error"])
COLOR_CONSOLE_BG = (FLUENT_LIGHT["console_bg"], FLUENT_DARK["console_bg"])
COLOR_CONSOLE_TEXT = (FLUENT_LIGHT["console_text"], FLUENT_DARK["console_text"])

# ตั้งค่าธีม CustomTkinter เบื้องต้น (ค่าเริ่มต้น: โหมดสว่าง สะอาดตาสำหรับผู้ใหญ่)
ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


def _get_monitor_work_area(window, parent=None):
    """
    ดึงขอบเขตพื้นที่ใช้งานจริงของจอภาพปัจจุบันในหน่วย physical pixels (ไม่รวม Taskbar และรองรับหลายจอ/พิกัดติดลบ)
    พร้อมค่า window_scaling (DPI scale เช่น 1.0, 1.25, 1.5, 1.75, 2.0) ที่ CustomTkinter นำไปคูณกับ geometry/minsize
    คืนค่า (work_left, work_top, work_w_phys, work_h_phys, win_scale)
    """
    ref_win = parent if (parent is not None and parent.winfo_exists()) else window
    try:
        ref_win.update_idletasks()
    except Exception:
        pass

    win_scale = 1.0
    try:
        ws_val = float(ctk.ScalingTracker.get_window_dpi_scaling(ref_win))
        if 0.5 <= ws_val <= 4.0:
            win_scale = ws_val
    except Exception:
        try:
            ws_val = float(ref_win.winfo_fpixels('1i')) / 96.0
            if 0.5 <= ws_val <= 4.0:
                win_scale = ws_val
        except Exception:
            win_scale = 1.0

    # รวมตัวคูณจาก CTk.set_window_scaling หากมีการปรับเพิ่มเติม
    try:
        ctk_extra = float(getattr(window, "_get_window_scaling", lambda: win_scale)())
        if 0.5 <= ctk_extra <= 4.0:
            win_scale = max(win_scale, ctk_extra)
    except Exception:
        pass

    if sys.platform == "win32":
        try:
            import ctypes
            from ctypes import wintypes

            class RECT(ctypes.Structure):
                _fields_ = [("left", wintypes.LONG), ("top", wintypes.LONG),
                            ("right", wintypes.LONG), ("bottom", wintypes.LONG)]

            class MONITORINFO(ctypes.Structure):
                _fields_ = [("cbSize", wintypes.DWORD),
                            ("rcMonitor", RECT),
                            ("rcWork", RECT),
                            ("dwFlags", wintypes.DWORD)]

            user32 = ctypes.windll.user32
            hwnd = user32.GetAncestor(ref_win.winfo_id(), 2) or ref_win.winfo_id()
            hmon = user32.MonitorFromWindow(hwnd, 2)  # MONITOR_DEFAULTTONEAREST
            if hmon:
                mi = MONITORINFO()
                mi.cbSize = ctypes.sizeof(MONITORINFO)
                if user32.GetMonitorInfoW(hmon, ctypes.byref(mi)):
                    rc = mi.rcWork
                    wl = int(rc.left)
                    wt = int(rc.top)
                    ww_phys = max(320, int(rc.right - rc.left))
                    wh_phys = max(240, int(rc.bottom - rc.top))
                    return (wl, wt, ww_phys, wh_phys, win_scale)
        except Exception:
            pass

    sw = max(640, window.winfo_screenwidth())
    sh = max(480, window.winfo_screenheight())
    return (0, 0, sw, max(400, sh - 56), win_scale)


def set_adaptive_minsize(window, min_w, min_h, parent=None):
    """
    ตั้งค่า minsize ที่ปรับลดอัตโนมัติตามพื้นที่ใช้งานจริงและ DPI Scaling (100%–200%)
    เพื่อไม่ให้ minsize บังคับหน้าต่างให้สูง/กว้างเกินหน้าจอโน้ตบุ๊กที่ตั้งค่าขยาย 150%–175%
    """
    wl, wt, ww_phys, wh_phys, win_scale = _get_monitor_work_area(window, parent=parent)
    safe_max_w = max(360, int((ww_phys - 40) / win_scale))
    safe_max_h = max(300, int((wh_phys - 64) / win_scale))
    adj_w = min(int(min_w), safe_max_w)
    adj_h = min(int(min_h), safe_max_h)
    window.minsize(adj_w, adj_h)
    return adj_w, adj_h


def center_window(window, width, height, parent=None):
    """
    จัดตำแหน่งหน้าต่างให้อยู่กึ่งกลางหน้าจอที่ใช้งานอยู่ (รองรับโน้ตบุ๊กต่อจอนอก, พิกัดติดลบ, DPI 100%-200%)
    คำนวณหารด้วย win_scale ก่อนส่งให้ CustomTkinter geometry() ป้องกันหน้าต่างขยายล้นขอบจอเมื่อ Windows ตั้ง Scale 150%-175%
    """
    window.update_idletasks()
    wl, wt, ww_phys, wh_phys, win_scale = _get_monitor_work_area(window, parent=parent)

    max_w_log = max(420, int((ww_phys - 36) / win_scale))
    max_h_log = max(340, int((wh_phys - 64) / win_scale))
    width_log = min(int(width), max_w_log)
    height_log = min(int(height), max_h_log)

    phys_w = int(round(width_log * win_scale))
    phys_h = int(round(height_log * win_scale))

    if parent and parent.winfo_exists():
        parent.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() - phys_w) // 2
        y = parent.winfo_y() + (parent.winfo_height() - phys_h) // 2
    else:
        x = wl + (ww_phys - phys_w) // 2
        y = wt + (wh_phys - phys_h) // 2

    # บังคับให้อยู่ภายในขอบเขตพื้นที่ทำงานของจอปัจจุบันเสมอ (รองรับจอซ้าย/บนที่มีพิกัดติดลบ)
    x = max(wl + 10, min(x, wl + ww_phys - phys_w - 10))
    y = max(wt + 10, min(y, wt + wh_phys - phys_h - 16))

    if x < 0 or y < 0:
        # ใช้ tk.Wm.geometry โดยตรงเมื่อพิกัดจอนอกติดลบ (หลีกเลี่ยง CTk ใส่ '+-' ซ้อน)
        import tkinter as _tk
        _tk.Wm.geometry(window, f"{phys_w}x{phys_h}{x:+d}{y:+d}")
    else:
        window.geometry(f"{width_log}x{height_log}+{x}+{y}")


def bring_dialog_to_front(win, parent=None):
    """ดันหน้าต่างโมดอลขึ้นมาอยู่ด้านหน้าสุดอย่างเสถียรบน Windows / CustomTkinter (หลัง iconbitmap 200ms hook)"""
    if not win:
        return
    try:
        if parent is not None and parent.winfo_exists():
            win.transient(parent)
    except Exception:
        pass

    def _raise(release_topmost=False):
        try:
            if not win.winfo_exists():
                return
            if win.state() == "iconic":
                win.deiconify()
            if not release_topmost:
                win.attributes("-topmost", True)
                win.lift()
                win.focus_force()
            else:
                win.lift()
                win.attributes("-topmost", False)
                win.lift()
                win.focus_force()
        except Exception:
            pass

    _raise(False)
    try:
        win.after(60, lambda: _raise(False))
        win.after(260, lambda: _raise(False))
        win.after(420, lambda: _raise(True))
    except Exception:
        pass


def apply_windows_titlebar_theme(window, theme_mode="system", hex_color=None, text_color=None):
    """ปรับแต่งสี Title Bar ของ Windows 11 ให้เป็นสไตล์ Microsoft Fluent 2 รองรับ Adaptive System, Light, Dark ด้วย Windows DWM API"""
    try:
        import ctypes
        import darkdetect
        window.update_idletasks()
        hwnd = ctypes.windll.user32.GetAncestor(window.winfo_id(), 2)
        if not hwnd:
            hwnd = window.winfo_id()

        is_dark = False
        mode_str = str(theme_mode).strip().lower()
        if mode_str == "dark":
            is_dark = True
        elif mode_str == "light":
            is_dark = False
        else:
            try:
                is_dark = (darkdetect.theme() == "Dark")
            except Exception:
                is_dark = False

        # DWMWA_USE_IMMERSIVE_DARK_MODE = 20 (0 = Light, 1 = Dark)
        dark_mode_val = ctypes.c_int(1 if is_dark else 0)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(dark_mode_val), ctypes.sizeof(dark_mode_val))

        # DWMWA_CAPTION_COLOR = 35 (Windows 11 Build 22000+)
        caption_hex = hex_color or (FLUENT_DARK["surface"] if is_dark else FLUENT_LIGHT["surface"])
        r = int(caption_hex[1:3], 16)
        g = int(caption_hex[3:5], 16)
        b = int(caption_hex[5:7], 16)
        color_bgr = (b << 16) | (g << 8) | r
        c_color = ctypes.c_int(color_bgr)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 35, ctypes.byref(c_color), ctypes.sizeof(c_color))

        # DWMWA_TEXT_COLOR = 36
        txt_hex = text_color or (FLUENT_DARK["primary_text"] if is_dark else FLUENT_LIGHT["primary_text"])
        tr = int(txt_hex[1:3], 16)
        tg = int(txt_hex[3:5], 16)
        tb = int(txt_hex[5:7], 16)
        t_bgr = (tb << 16) | (tg << 8) | tr
        c_text = ctypes.c_int(t_bgr)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 36, ctypes.byref(c_text), ctypes.sizeof(c_text))
    except Exception:
        pass


def format_file_size(size_bytes):
    """แปลงขนาดไฟล์เป็นหน่วยที่มนุษย์อ่านง่าย (B, KB, MB)"""
    try:
        size_bytes = float(size_bytes)
        if size_bytes < 1024:
            return f"{int(size_bytes)} B"
        elif size_bytes < 1024 * 1024:
            return f"{size_bytes / 1024:.1f} KB"
        else:
            return f"{size_bytes / (1024 * 1024):.1f} MB"
    except Exception:
        return ""


def format_display_filename(filename, max_len=24):
    """ตัดทอนชื่อไฟล์ที่ยาวเกินไปให้อยู่ในกรอบด้วย Middle Ellipsis เช่น 6-311026_..._updated_2.xlsx ป้องกันปุ่มล้างหายและข้อความล้นกรอบ"""
    if not filename or len(filename) <= max_len:
        return filename
    name, ext = os.path.splitext(filename)
    chars_for_name = max_len - len(ext) - 3
    if chars_for_name <= 4:
        return filename[:max(4, max_len - 3)] + "..."
    head_len = max(2, chars_for_name // 2 + 1)
    tail_len = max(2, chars_for_name - head_len)
    return f"{name[:head_len]}...{name[-tail_len:]}{ext}"



# -------------------------------------------------------------
# Win32 Native 64-bit Drag & Drop Subsystem (UIPI Bypass & Unicode)
# -------------------------------------------------------------
import ctypes
from ctypes import wintypes

_NATIVE_DND_HOOK_REFS = []

def hook_native_drop(widget, callback):
    """
    ลงทะเบียน Win32 Drag & Drop แบบ Native 64-bit รองรับ Unicode / ภาษาไทย 100%
    แก้ปัญหา windnd access violation บน Python 3.14 ได้อย่างเด็ดขาด
    """
    if not widget:
        return False
    try:
        hwnd = widget.winfo_id() if hasattr(widget, 'winfo_id') else widget
    except Exception:
        return False

    try:
        user32 = ctypes.windll.user32
        shell32 = ctypes.windll.shell32
        GWL_WNDPROC = -4
        WM_DROPFILES = 0x0233

        # UIPI Message Filter Bypass
        for msg_id in (0x0233, 0x004A, 0x0049):
            try:
                user32.ChangeWindowMessageFilter(msg_id, 1)
            except Exception:
                pass

        user32.GetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int]
        user32.GetWindowLongPtrW.restype = ctypes.c_void_p

        WNDPROC = ctypes.WINFUNCTYPE(wintypes.LPARAM, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)

        user32.SetWindowLongPtrW.argtypes = [wintypes.HWND, ctypes.c_int, WNDPROC]
        user32.SetWindowLongPtrW.restype = ctypes.c_void_p

        user32.CallWindowProcW.argtypes = [ctypes.c_void_p, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        user32.CallWindowProcW.restype = wintypes.LPARAM

        shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
        shell32.DragQueryFileW.argtypes = [wintypes.WPARAM, wintypes.UINT, wintypes.LPWSTR, wintypes.UINT]
        shell32.DragQueryFileW.restype = wintypes.UINT
        shell32.DragFinish.argtypes = [wintypes.WPARAM]

        old_proc = user32.GetWindowLongPtrW(hwnd, GWL_WNDPROC)
        if not old_proc:
            return False

        def _wndproc(h, msg, wp, lp):
            if msg == WM_DROPFILES:
                try:
                    count = shell32.DragQueryFileW(wp, 0xFFFFFFFF, None, 0)
                    file_list = []
                    buf = ctypes.create_unicode_buffer(1024)
                    for i in range(count):
                        shell32.DragQueryFileW(wp, i, buf, 1024)
                        file_list.append(buf.value)
                    shell32.DragFinish(wp)
                    if file_list and callback:
                        callback(file_list)
                except Exception as e:
                    print("Error handling drop files:", e)
                return 0
            return user32.CallWindowProcW(old_proc, h, msg, wp, lp)

        c_proc = WNDPROC(_wndproc)
        _NATIVE_DND_HOOK_REFS.append(c_proc)
        user32.SetWindowLongPtrW(hwnd, GWL_WNDPROC, c_proc)
        shell32.DragAcceptFiles(hwnd, True)
        return True
    except Exception as e:
        print("hook_native_drop error:", e)
        return False

# -------------------------------------------------------------
# ระบบคำแนะนำแบบลอยเมื่อเมาส์ชี้ (Modern Tooltip - UI/UX Pro Max)
# -------------------------------------------------------------

class ModernToolTip:
    """กล่องคำแนะนำแบบลอยเมื่อนำเมาส์ไปชี้ (Hover Tooltip - UI/UX Pro Max)"""
    def __init__(self, widget, text, delay=350):
        self.widget = widget
        self.text = text
        self.delay = delay
        self.tipwindow = None
        self.id = None

        # รองรับทั้งวิดเจ็ตมาตรฐานและ CustomTkinter (เช่น CTkSegmentedButton, CTkEntry, CTkTextbox)
        targets = []
        if hasattr(widget, '_canvas'):
            targets.append(widget._canvas)
        if hasattr(widget, '_entry'):
            targets.append(widget._entry)
        if hasattr(widget, '_textbox'):
            targets.append(widget._textbox)
        if hasattr(widget, '_buttons_dict'):
            targets.extend(widget._buttons_dict.values())
        targets.append(widget)

        for t in targets:
            try:
                t.bind("<Enter>", self._on_enter, add="+")
                t.bind("<Leave>", self._on_leave, add="+")
                t.bind("<ButtonPress>", self._on_leave, add="+")
            except Exception:
                pass

    def _on_enter(self, event=None):
        self._schedule()

    def _on_leave(self, event=None):
        self._unschedule()
        self._hide()

    def _schedule(self):
        self._unschedule()
        self.id = self.widget.after(self.delay, self._show)

    def _unschedule(self):
        tid = self.id
        self.id = None
        if tid:
            try:
                self.widget.after_cancel(tid)
            except Exception:
                pass

    def _show(self):
        if not self.widget.winfo_exists():
            return
        x = self.widget.winfo_rootx() + 10
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        self.tipwindow = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        try:
            tw.attributes("-topmost", True)
        except Exception:
            pass
        is_dark = False
        try:
            import darkdetect
            mode = ctk.get_appearance_mode().lower()
            if mode == "dark":
                is_dark = True
            elif mode == "light":
                is_dark = False
            else:
                is_dark = (darkdetect.theme() == "Dark")
        except Exception:
            pass

        bg_col = "#222731" if is_dark else "#FFFFFF"
        fg_col = "#F1F5F9" if is_dark else "#1D2939"
        border_col = "#384252" if is_dark else "#E2E7EF"

        frm = tk.Frame(tw, bg=bg_col, padx=10, pady=6, relief="flat", highlightthickness=1, highlightbackground=border_col)
        frm.pack()
        lbl = tk.Label(frm, text=self.text, justify='left', bg=bg_col, fg=fg_col, font=(DEFAULT_UI_FONT, 10, "normal"))
        lbl.pack()

    def _hide(self):
        tw = self.tipwindow
        self.tipwindow = None
        if tw:
            try:
                tw.destroy()
            except Exception:
                pass


def add_tooltip(widget, text):
    """ฟังก์ชันผู้ช่วยผูก Tooltip เข้ากับ Widget"""
    if widget and text:
        return ModernToolTip(widget, text)
    return None


def ensure_clock_icon():
    """สร้างไฟล์ clock.ico หากยังไม่มี เพื่อใช้เป็นไอคอนประจำโปรแกรม"""
    icon_path = get_resource_path("clock.ico")
    if os.path.exists(icon_path):
        return icon_path
        
    try:
        target_path = os.path.join(os.path.abspath(os.path.dirname(__file__)), "clock.ico")
        size = 512
        img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)
        
        # Outer slate ring & blue border
        margin = 24
        draw.ellipse([margin, margin, size - margin, size - margin], fill="#1e293b", outline="#2563eb", width=20)
        
        # Dial
        inner_m = margin + 26
        draw.ellipse([inner_m, inner_m, size - inner_m, size - inner_m], fill="#ffffff", outline="#e2e8f0", width=8)
        
        center = size // 2
        radius = (size - 2 * inner_m) // 2
        
        # Ticks
        for h in range(12):
            ang = math.radians(h * 30 - 90)
            is_maj = (h % 3 == 0)
            t_len = 32 if is_maj else 18
            t_w = 10 if is_maj else 5
            col = "#1e293b" if is_maj else "#94a3b8"
            x1 = center + int((radius - 16) * math.cos(ang))
            y1 = center + int((radius - 16) * math.sin(ang))
            x2 = center + int((radius - 16 - t_len) * math.cos(ang))
            y2 = center + int((radius - 16 - t_len) * math.sin(ang))
            draw.line([x1, y1, x2, y2], fill=col, width=t_w)
            
        # Hands (7:30)
        h_ang = math.radians(225 - 90)
        h_len = radius * 0.52
        draw.line([center, center, center + int(h_len * math.cos(h_ang)), center + int(h_len * math.sin(h_ang))], fill="#1e293b", width=16)
        
        m_ang = math.radians(180 - 90)
        m_len = radius * 0.72
        draw.line([center, center, center + int(m_len * math.cos(m_ang)), center + int(m_len * math.sin(m_ang))], fill="#f59e0b", width=12)
        
        # Center gold pin
        draw.ellipse([center - 18, center - 18, center + 18, center + 18], fill="#f59e0b", outline="#b45309", width=4)
        draw.ellipse([center - 8, center - 8, center + 8, center + 8], fill="#ffffff")
        
        sizes = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
        img.save(target_path, format="ICO", sizes=sizes)
        return target_path
    except Exception:
        return None


CNT_LOGO_B64 = "iVBORw0KGgoAAAANSUhEUgAAAGsAAABOCAYAAAAn3uiJAAAJYklEQVR4nO1d3XHbOBCGM3kPOzilgjAVnFxBZDZg+cHPsSqwVYHsZz2IaUBWKhBTQXgVHK+C41WQm+XumiAIgKAEUSSjneFoSJEAiA/7A2B3eSWGSNF6IoSYCiE+CSFCOgLLExkdP4QQaXFs7+F8UHQlhkLRGgC5FULMhBAA1rEEoH0TQuyGAlz/wYrWcyHEV+KeU1EihFiK7T389paueg7SoycuGgVoVz0VdyvSSeeinRBi0Tfx2C+wovUTcZMrJWQ0sAGRVToYgQ+IOz/RAHAVpzkBFoueUD/AitbQoa+O3LQjwyAR2/v8wLrASPlCv00UE2jt6xodWDj6Xxt0Uy6EeBFCPHvtNJwCACeDfmyyHK/PDdhVD4DaN8yRnknp5ydsx4T05KzPgF31GCjonDuxvU8dOjqUdNGf0r+gz1i3pY0dHa1BDG8sXH5WwM4DFnbwTwtQdj0RHTxBTgm4F6OlhzptY+GyswHWPVjYGXuLVXZntMCiYuQ/ejLrExoQes6N1huLLoNVjxvRMb3rukLSDe2AAk6M1gDw3uP8a2rVldv7uwJMPc1omjFizorWM7L82gD1QAD7JjD9rxvvsnPY50ad6pHed1WRpAt0tDQAZesolaDTQA/9JV0DYyMwcPJSuBBwWLQWhnZA+z6L0YGFuiYwjPCnA4HaOU2Qy4nwLYm/pOX630KxOJnCgvO39zC9GIkYROvvb80/0MEfax3dDFRM3Nh+7Q4tSdFafOFzYMG6vcOAOcu03lc3z6P1ygJURrotUe63GSxVQHUg4Qo/cF2VZJ0Gz0XrpeZdgGtBrz4NHywUQbrOT2p6Ck1zePE285vQYiEChzYbEThXc7EynwlUdW532wVYXZjups5ftjBA0gMnolMaAH4I69cZJjC1cDWEeg1WXbzg0k+iAXVyghWDlfBJKA10bYFV/AGDhUpZB8CLhqtg614l6JSbI5V3eIJRHxsmyrYF6d5z1sxicqtcpXvRwyy+Oq08d2R1sJU0HTJY8gq4vK6WO4jKzOP8JbDozvaEAyh1fN/BgKUbad8dRaXbCoM7PdJ8zxcl4+EsnnzWKT1QVPogn8YG75XJFA6Vs/Q6oj4pdRWVbSk3GAG+Rr9payUcIlhTR9ExcRy1bcm0vdHGe8pMZsMnGNN+lkqmuZWP+VBimCj7MuV17ZyMBazqaDSb076cKxcWY8MHB+RjBusf5Vwv3315wm4L/RgbOtSfKd8R9UEMnpoWBg746tmUHx1Yf1TOTBuAPi2qrXHxNfBmbIwULNeR7Nei2hYrITpjYH6kKX8a4+gMYOWOIGQdrQQsDNcfPYOVDxEs3QjTibdu1ti2hciNDQOj/faGWVRnQwQrc3zJH4a5UNChsREeUNZpLdlOwcJG5w4izrQG6N+03hqNjUNIx/3JkA0MXeO/OG43fD0Jd20LY8PH6Nfp1XTIYLmKuJeT70FVCVyjDyfzto6PNc2zgWUScXNHvwZYFpqeyNjYHVGC3gVhe3+KbZ2OwLKJOHfT+rVjY8NOpXevSicFqqtJ8YuT6xZylw5YDBGKPAOGA8nkS2Ejk78IuHEPHqydUcTpdYnJtP7pfWMPfezdjQ2zF1bWRe6M04OF5rKJu540q+QmcTghDns4o7GxMnphjSgwIaDAhMApxgn9122gpOSm1l5PAHceElNlji0DrvooRhVMZ05Iove4dQv5yUjMfreKIbQov1B5QesgOPtgAyfUkxsX54h8hJAZnd6JKSxUvX9u8X/XEQCQK6LzOJdsewx0p7HFXW+RmPQDbFXUQUEL8bqFERDSygIfE8t9rqvtppAiTBfUIXULFoqeZUvAEgoFffbcmofGCbddFNdjv0aaB+PV4typF4nV9D3w7DHzLnt6oeZcUvBcp1x1TrCacmGkpLgzh2RZU0fgoKyEjBGzQYBzuY2lbebBNOJ0QE2AuaeQiwqO47RAgVIGRvG7iKzmFHq/YTogd8C6ya4ZFbpr5dCOY2PFBp/CzjXXYOIdtDLwu6nus4m+foHlvmqhToS/HbgSwRNk1yRdi67yXAwHrHJJZ9PC0stJj8ip6lQCcD40RPUfnkLvtwWrFIuPZ3RvzinFXeeJtIYHVtXC23SchTr2GMf8G4HlfyJs46TYmjCyJ9R/sI6bCB83Qe4ZDQcs/UoDexmxD586KeZ870LK/570nYMudKELXehCF7rQhS50oQtd6EJdTorLxdOQll9g+2En7ffgZyDkc/zlzbqMclzs6L49Zetc0Eo63BvQffAsX9P5i99S/bGSsPjubTKL1yZ0LadzQfXtK88zYTvA9RkD6uqOpfxFvBd6dz7nNOG3RYJjfQJlaDe0bVpbAC6XyyaGvtV9NHT19g5SO9i7aS+tck8pcoNdueSlHflc3nLgBu2lMkLp21j8cnPFq1UtP6i4kOEgeqBrc+k5KG8mtVnOuV53QcMO43r580sqcd0bqpfP+ct2/K66/O5cr84lQP4IDfZHGd+lW6TmeldqO94RwiFxzzW5fbnvxsIz+FysWa/jcyjvjo4fxYjBZzjygutW944YoNzAiW45BMuQWe5429a8S36M9O298bD5iYSSN9UNueKV9VfLWSjtWKmpwvllU+nFML126VcHAQH6pqDYAZpqOhs/4IydPpfEoCuB2OLQnFUhysqFV7jO2yh2wpEMHcS/ti36jDj2P8s9EL35Szq3pSOPqbxXqrsaVVMtZykxSkZ99o/dybPu/Ij7PHqOAzCmb8mHZULnkgVdh61x9LdwibUqxXAmZaa5le7IqE0uH93k3ecd/UL40L+Ge3nk60J71Lr5sC0Mf1M4igeuXN9S078c7Pcog5VWOgLFInCSrChB2T1pY2aRdZc6tqUy9tJ93BgX3wcZmJA6BJI7ys9yMHcT+CGttt9IHGkS9czJ9s+/Q3+UR9bwUTcwTp4kqVKWXS1HblMts8A7EisxuS//olHIG3JuhA1JNZkyOVb4lcqekbxv8mv4QPfiZ5NQny3ov7mGc5toR20DbmKw4Xze8D52MVge5cCWr2Nbue5fkpEjf55DLmevtONZvve99Nmh75JMj8kk5gSL3HD5fKGMvhtJeV9TQHQmovVnaZeXPZOY1PLRiRLLgPaUI3ZbmLv8X1lG9TpQPZABOAqBYbGKHVg1DLhubgu/D3/qiTtNfW8grk/lVnQuLevGd8ZrcplM8A5sM3A7QL8W7fgfBq7SKQwAdzYAAAAASUVORK5CYII="

def ensure_cnt_logo():
    """ตรวจสอบหรือสร้างไฟล์ภาพ cnt_logo.png และ cnt_logo_white.png (สำหรับธีมมืด)"""
    logo_path = get_resource_path("cnt_logo.png")
    base_dir = os.path.abspath(os.path.dirname(__file__))
    if not os.path.exists(logo_path):
        try:
            target_path = os.path.join(base_dir, "cnt_logo.png")
            import base64
            with open(target_path, "wb") as f:
                f.write(base64.b64decode(CNT_LOGO_B64))
            logo_path = target_path
        except Exception:
            return None, None

    # สร้างหรือตรวจสอบโลโก้สีขาวสำหรับธีมมืด (Dark Mode Pure White Glow)
    white_path = os.path.join(os.path.dirname(logo_path), "cnt_logo_white.png")
    if not os.path.exists(white_path):
        try:
            from PIL import Image
            im = Image.open(logo_path).convert('RGBA')
            r, g, b, a = im.split()
            white_im = Image.merge('RGBA', (
                Image.new('L', im.size, 255),
                Image.new('L', im.size, 255),
                Image.new('L', im.size, 255),
                a
            ))
            white_im.save(white_path)
        except Exception:
            white_path = logo_path
    return logo_path, white_path


# -------------------------------------------------------------
# Re-exported Business Rules, Excel Engine & Leave Processor
# (Modularized from app.py — 100% backward-compatible imports)
# -------------------------------------------------------------
from time_rules import (
    get_default_column_config,
    extract_emp_id,
    to_decimal_hours,
    AFTER_MIDNIGHT_CHECKOUT_CUTOFF,
    is_after_midnight_checkout,
    normalize_workday_decimal,
    _extract_scan_tokens,
    split_leading_after_midnight_scans,
    _has_daytime_scan_token,
    _has_after_midnight_scan_token,
    calculate_checkout_time,
    calculate_holiday_checkout_time,
    calculate_checkin_time_ceiling,
    check_fingerprint_scans,
    is_valid_time,
    format_time_val,
    calculate_net_work_hours,
    _resolve_time_component,
    is_partial_leave_afternoon,
    evaluate_half_day_leave_requirement,
    clean_thai_name,
    check_name_similarity,
    convert_year_to_ce,
    clean_leave_text,
    get_leave_code,
    is_unpaid_leave,
    is_partial_unpaid_leave_text,
    parse_leave_duration,
    COMPANY_HOLIDAYS_2026,
    COMPANY_HOLIDAYS_2027,
    is_company_holiday,
    parse_date_to_date_obj,
    normalize_emp_id,
    merge_scan_times,
)
from excel_engine import (
    get_settings_file_path,
    load_app_settings,
    save_app_settings,
    set_cell_time,
    read_excel_safely,
    detect_daily_sheet_columns,
    resolve_workbook_columns,
    _find_existing_col_formula_pattern,
    get_formula_pattern_for_col,
    _is_cell_matching_time,
    _adapt_overnight_row_formulas,
    build_lunch_aware_total_formula,
    is_legacy_flat_lunch_formula,
    upgrade_legacy_total_formulas_in_workbook,
    map_workbook_sheets,
    _build_workbook_day_scan_index,
    _collect_cross_day_overnight_transfers,
    _carry_after_midnight_import_records,
    create_audit_report,
    read_fingerprint_file,
    parse_multiple_fingerprint_files,
    _copy_fingerprint_formula_row,
    _XML_ILLEGAL_CHARS_RE,
    _sanitize_excel_text,
    _normalize_ooxml_target,
    create_timestamped_backup,
    verify_excel_package_integrity,
    extract_workbook_drawings,
    _insert_sheet_drawing_tag,
    restore_workbook_drawings,
    sanitize_summary_sheet_headers,
    inject_fingerprint_scans_to_workbook,
)
from leave_processor import (
    parse_approval_records,
    parse_attendance_records,
    evaluate_all_records,
    simulate_all_changes,
    get_project_analytics,
    get_employee_details,
    process_all_files,
    _resolve_anomaly_skip_flags,
    analyze_attendance_anomalies,
    populate_unrecorded_sheet_in_workbook,
    fill_unrecorded_sheet,
)


# หน้าต่างโมดอล: คู่มือการใช้งานระบบ (User Manual Dialog)
# ออกแบบให้อ่านง่าย ชัดเจน ตัวหนังสือใหญ่ สบายตาสำหรับผู้ใหญ่ (Senior-Friendly)
# -------------------------------------------------------------

class ManualDialog(ctk.CTkToplevel):
    def __init__(self, parent, icon_path=None):
        super().__init__(parent)
        self.parent = parent
        self.title("คู่มือการใช้งานระบบ CNT STAFF TIME AUTOMATION - BY WERAWAT THAMRONGDULLAPARK")
        center_window(self, 1180, 860, parent)
        set_adaptive_minsize(self, 860, 560, parent)
        self.font_family = DEFAULT_UI_FONT
        self.font_family_bold = DEFAULT_UI_FONT_BOLD

        if icon_path and os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self.setup_ui()
        apply_windows_titlebar_theme(self, getattr(parent, 'theme_mode', 'light'))
        bring_dialog_to_front(self, self.parent)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

    def setup_ui(self):
        header = ctk.CTkFrame(self, fg_color=COLOR_SURFACE, border_width=1, border_color=COLOR_BORDER, corner_radius=0, height=96)
        header.pack(fill="x")
        
        lbl_t = ctk.CTkLabel(
            header,
            text="📖 คู่มือการใช้งานระบบ CNT STAFF TIME AUTOMATION (Universal Edition)",
            font=ctk.CTkFont(family=self.font_family_bold, size=28),
            text_color=COLOR_TEXT_PRIMARY
        )
        lbl_t.pack(pady=(14, 3))

        lbl_sub = ctk.CTkLabel(
            header,
            text="ขั้นตอนการทำงาน • กฎคำนวณเวลาเข้า-ออก • ระบบกันพลาด 5 ชั้น • การตั้งค่าตำแหน่งคอลัมน์\nพัฒนาโดย: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK) | บมจ.คริสเตียนีและนีลเส็น (ไทย) | 📞 แจ้งปัญหา: 063-960-4230",
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color=COLOR_TEXT_SECONDARY
        )
        lbl_sub.pack(pady=(0, 14))

        tabview = ctk.CTkTabview(self, corner_radius=14)
        tabview.pack(fill="both", expand=True, padx=20, pady=(10, 8))

        try:
            tabview._segmented_button.configure(
                font=ctk.CTkFont(family=self.font_family_bold, size=18),
                height=46
            )
        except Exception:
            pass

        tabs = [
            ("✨ ฟังก์ชันใหม่ v1.4.5", self._build_tab_v14_features),
            ("ขั้นตอนใช้งาน 3 ขั้นตอน", self._build_tab_steps),
            ("กฎเวลาและรหัสวันลา", self._build_tab_rules),
            ("ระบบกันพลาด 5 ชั้น", self._build_tab_safeguards),
            ("ตำแหน่งคอลัมน์มาตรฐาน", self._build_tab_columns),
            ("คำถามที่พบบ่อย (FAQ)", self._build_tab_faq)
        ]

        for tab_name, builder in tabs:
            tabview.add(tab_name)
            tab_frame = tabview.tab(tab_name)
            builder(tab_frame)

        btn_close = ctk.CTkButton(
            self,
            text="ปิดหน้าต่างคู่มือ",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            fg_color="#334155",
            hover_color="#1e293b",
            height=48,
            width=160,
            corner_radius=10,
            command=self.destroy
        )
        btn_close.pack(pady=(6, 14))

    def _create_card(self, parent, badge_text, badge_color, title_text):
        """สร้าง Bento Card ข้อมูลมาตรฐาน ตัวหนังสือใหญ่ อ่านง่าย สบายตา (Senior-Friendly Bento)"""
        card = ctk.CTkFrame(parent, fg_color="#ffffff", corner_radius=14, border_width=1.5, border_color="#cbd5e1")
        card.pack(fill="x", pady=10, padx=8)

        hdr = ctk.CTkFrame(card, fg_color="transparent")
        hdr.pack(fill="x", padx=20, pady=(16, 8))

        badge = ctk.CTkLabel(
            hdr,
            text=f"  {badge_text}  ",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            fg_color=badge_color,
            text_color="#ffffff",
            corner_radius=8,
            height=38
        )
        badge.pack(side="left", padx=(0, 12))

        title = ctk.CTkLabel(
            hdr,
            text=title_text,
            font=ctk.CTkFont(family=self.font_family_bold, size=24),
            text_color="#0f172a",
            wraplength=920,
            justify="left"
        )
        title.pack(side="left")

        return card

    def _build_tab_v14_features(self, parent):
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=4, pady=4)

        # การ์ดล่าสุด v1.5.1 - v1.5.3
        c_new = self._create_card(scroll, "ใหม่ล่าสุด v1.5.3", "#2563eb", "✨ อัปเกรดสำคัญ v1.5.1–v1.5.3 (ลาไม่รับค่าจ้าง, สูตร Total/DEMO, สำรองไฟล์ & อัปเดต 2 ทาง)")
        desc_new = (
            "• กฎลาโดยไม่ได้รับค่าจ้างแบบไม่เต็มวัน (เช้า/บ่าย):\n"
            "  โปรแกรมจะไม่ฝังเวลาเข้า 07:30 หรือออก 16:30 ให้อัตโนมัติ (ต้องไม่ได้ชั่วโมงในช่วงที่ลาไม่รับค่าจ้างทุกเคส)\n"
            "  หากยังไม่มีใบแจ้งฯ ระบบตรวจความผิดปกติจะยังติดตาม 'ลืมสแกนออก/เข้า (รอใบแจ้งฯ)' ให้เสมอ และเมื่อมีใบแจ้งออกเที่ยง (เช่น 12:00) จะลง 12:00 ตามจริง\n\n"
            "• อัปเกรดสูตรช่อง Total และชีต DEMO อัตโนมัติ:\n"
            "  หากไฟล์ STAFF TIME รุ่นเก่ายังใช้สูตรลบพักเที่ยง 1 ชม. คงที่ (=IF(O2=0,0,O2-1) หรือ =+P2-1) โปรแกรมจะอัปเกรดเป็นสูตรหักพักเที่ยงตามช่วงเวลาจริง (12:00–13:00 น.)\n"
            "  ให้ทั้งชีตรายวันและชีต DEMO อัตโนมัติ ทำให้เคสออกเที่ยง (เช่น 08:00–12:00) คำนวณได้ 4.00 ชม. ถูกต้องทุกไฟล์\n\n"
            "• บันทึกไฟล์จริงชื่อเดิม + สำรองแยกโฟลเดอร์ Backup_STAFF_TIME\\ อัตโนมัติ:\n"
            "  ค่าเริ่มต้นบันทึกเป็นไฟล์ชื่อเดิมทันที (ไม่สร้างไฟล์ _updated_ ให้สับสน) พร้อมสร้างสำเนาต้นฉบับระบุวัน-เวลาในโฟลเดอร์ Backup_STAFF_TIME\\\n"
            "  และตรวจสอบความสมบูรณ์แพ็กเกจ OOXML + คงปุ่มมาโคร/รูปภาพครบ 100% ทุกครั้งก่อนเขียนทับ\n\n"
            "• รองรับเลิกงานหลังเที่ยงคืนถึง 04:00 น. + ระบบอัปเดตอัตโนมัติ 2 ช่องทาง (GitHub + Google Drive)"
        )
        lbl_new = ctk.CTkLabel(c_new, text=desc_new, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left", wraplength=1040)
        lbl_new.pack(anchor="w", padx=22, pady=(0, 18))

        # การ์ดใหม่ v1.4.3: กฎการลาคร่อมวันหยุดบริษัท/วันอาทิตย์ และปฏิทินวันหยุด 2026-2027
        c0 = self._create_card(scroll, "ฟังก์ชันใหม่ v1.4.5", "#ef4444", "📅 กฎการลาคร่อมวันหยุดบริษัทและวันอาทิตย์ (Holiday & Sunday Skip Engine)")
        desc0 = (
            "• ข้ามวันหยุดบริษัทและวันอาทิตย์อัตโนมัติ:\n"
            "  หากพนักงานยื่นลาติดต่อกันมากกว่า 1 วัน (เช่น ลาพักร้อน/ลาป่วย/ลาไม่รับค่าจ้าง/ลาคลอด 5-90 วัน)\n"
            "  แล้วช่วงวันลาคร่อมวันอาทิตย์หรือวันหยุดตามประเพณีของบริษัท โปรแกรมจะ 'ไม่นับเป็นการลา'\n"
            "  โดยถือว่าเป็นวันหยุดประจำสัปดาห์ หรือวันหยุดนักขัตฤกษ์ตามระเบียบ\n\n"
            "• วันหยุดนักขัตฤกษ์ถือเป็นวันหยุดตามปกติ:\n"
            "  พนักงานที่ไม่มีสแกนทำงาน จะบันทึกรหัส 'น' ในช่อง Q และช่อง G จะเว้นว่าง\n"
            "  (ไม่ถูกทับด้วยข้อความวันลาหรือรหัสวันลาใด ๆ ทั้งสิ้น)\n\n"
            "• รองรับการลาต่อเนื่องระยะยาว (เช่น ลาคลอด / ลาไม่รับค่าจ้าง 90 วัน):\n"
            "  ประมวลผลช่วงวันลาได้อย่างแม่นยำ ทุกวันอาทิตย์และวันหยุดนักขัตฤกษ์ที่ตกอยู่ในช่วง 90 วัน\n"
            "  จะถูกยกเว้นจากการเป็นวันลา 100%\n\n"
            "• รวมประกาศวันหยุดประจำปี 2026 และ 2027 ครบถ้วน 100%:\n"
            "  บรรจุวันหยุดตามประกาศทางการ บมจ.คริสเตียนีและนีลเส็น (ไทย)\n"
            "  ปี 2569 (HR/A019/2025) 15 วัน และปี 2570 (HR/A031/2026) 15 วัน รวม 30 วัน\n\n"
            "• การันตีความปลอดภัย: บันทึกรายงานผลอย่างละเอียดใน Audit Report ให้ตรวจสอบได้ทุกขั้นตอน"
        )
        lbl0 = ctk.CTkLabel(c0, text=desc0, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left", wraplength=1040)
        lbl0.pack(anchor="w", padx=22, pady=(0, 18))

        # การ์ด 1: ซิงค์คลาวด์ CNTIWEB 1-Click
        c1 = self._create_card(scroll, "ฟังก์ชันใหม่ 1", "#0284c7", "☁️ ระบบซิงค์ข้อมูลคลาวด์ CNTIWEB อัตโนมัติ (1-Click Universal Sync)")
        desc1 = (
            "• บอกลาการดาวน์โหลดไฟล์เอง: ไม่ต้องเปิดเบราว์เซอร์ไปกด Export ไฟล์วันลาหรือใบแจ้งเวลาเองอีกต่อไป\n"
            "• ตรวจจับโครงการและงวดอัตโนมัติ: โปรแกรมอ่านชื่อโครงการ (เช่น BU20-Pineapple Data Center 11856) และช่วงวันที่จากไฟล์ Excel อัตโนมัติ\n"
            "• แปลงรหัสค้นหาอัตโนมัติ: แปลงรหัสโครงการ 5 หลักเป็น 4 หลัก (เช่น 11856 ➔ 1856) ตรงตามมาตรฐานเว็บ CNTIWEB โดยผู้ใช้ไม่ต้องพิมพ์เอง\n"
            "• ซิงค์ 2 รายการพร้อมกันในคลิกเดียว: ทั้ง 'วันลาอนุมัติ (Online Leave)' และ 'ใบแจ้งเวลาทำงาน/ลืมสแกน (Attendance Confirmation)'\n"
            "• ปลอดภัยสูงสุด: เข้ารหัสบันทึกรหัสผ่านไว้เฉพาะในเครื่อง ไม่ต้องกรอกซ้ำ และตรวจสอบสถานะเครือข่ายก่อนเชื่อมต่อเสมอ"
        )
        lbl1 = ctk.CTkLabel(c1, text=desc1, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left", wraplength=1040)
        lbl1.pack(anchor="w", padx=22, pady=(0, 18))

        # การ์ด 2: นำเข้าเวลาสแกนนิ้ว Batch
        c2 = self._create_card(scroll, "ฟังก์ชันใหม่ 2", "#0d9488", "👆 ระบบนำเข้าเวลาสแกนลายนิ้วมือหลายไฟล์พร้อมกัน (Batch Fingerprint Importer)")
        desc2 = (
            "• นำเข้าเวลาสแกนนิ้วพร้อมกันทั้งงวด: ลากไฟล์เวลาสแกนนิ้ว (.xls, .xlsx, .csv, .txt) วางได้พร้อมกันหลายไฟล์ (เช่น งวด 7-21 วัน ลาก 7-21 ไฟล์พร้อมกันได้ทันที)\n"
            "• จับคู่ชีทรายวันอัตโนมัติ: โปรแกรมจะตรวจจับวันที่จากชื่อไฟล์และข้อมูลด้านใน แล้วจับคู่กับชีทรายวัน (เช่น 01.11.26, 02.11.26 ...) ให้อัตโนมัติ\n"
            "• กรอกรหัส AC-No และเวลาเข้า-ออกลงคอลัมน์ A-E ของชีทวันนั้นๆ ทันที\n"
            "• เชื่อมโยงสูตรอัตโนมัติ: สูตรในชีทรายวันจะคำนวณชั่วโมง (ช่อง G-P) และดึงเข้าสู่ชีท Hours และชีทสรุปงวด WK.3-4-5 ให้ครบถ้วน 100% ไม่ต้องกรอกซ้ำ"
        )
        lbl2 = ctk.CTkLabel(c2, text=desc2, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left", wraplength=1040)
        lbl2.pack(anchor="w", padx=22, pady=(0, 18))

        # การ์ด 3: โครงสร้าง Excel & VBA ใหม่
        c3 = self._create_card(scroll, "ฟังก์ชันใหม่ 3", "#d97706", "⚡ รองรับชีต Hours, โครงสร้าง 21 วัน, Grace Period 5 นาที และ Work Policy")
        desc3 = (
            "• รองรับชีท 'Hours' แบบใหม่: ออกแบบมาเพื่อโครงสร้างไฟล์ STAFF TIME.xlsm 21 วัน ทำงานร่วมกับสูตรคำนวณเวลา =VALUE(RIGHT($B4,4)) ได้อย่างสมบูรณ์แบบ\n"
            "• สอดคล้องกับ VBA Grace Period 5 นาที: โปรแกรมคำนึงถึงสูตรปัดเศษ -TIME(0,5,0) ในคอลัมน์ I ของ Excel ทำให้การประมวลผลและการตรวจสอบตรงกับ VBA 100%\n"
            "• ตรวจจับ Work Policy จากชีท Hours (คอลัมน์ AD): พนักงานประเภทพิเศษ เช่น WFH (Work From Home), HO (Head Office), Student จะได้รับการยกเว้นจากการแจ้งเตือนขาดงานผิดปกติโดยอัตโนมัติ"
        )
        lbl3 = ctk.CTkLabel(c3, text=desc3, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left", wraplength=1040)
        lbl3.pack(anchor="w", padx=22, pady=(0, 18))

        # การ์ด 4: Enterprise Safety & Keep VBA
        c4 = self._create_card(scroll, "ฟังก์ชันใหม่ 4", "#059669", "🛡️ ระบบความปลอดภัยระดับองค์กร (keep_vba & Auto-Backup .bak)")
        desc4 = (
            "• ป้องกันไฟล์เสียหาย 100%: ระบบบันทึกไฟล์โดยคงสภาพโครงสร้างมาโคร VBA (keep_vba=True) ของไฟล์ .xlsm ไว้อย่างครบถ้วน\n"
            "• ระบบกู้คืนปุ่มกดและรูปทรงอัตโนมัติ (Drawing & Shapes Engine): ป้องกัน openpyxl ลบปุ่มมาโคร 'SETUP NEW PERIOD', 'AUDIT MISSING DATA' และ 'USER MANUAL' ทำให้ปุ่มอยู่ครบ 100% ไม่หายอีกต่อไป\n"
            "• แก้ปัญหาการแสดงผลช่องประจำเดือน (Cell C5 Fix): ปรับฟอร์แมตช่อง C5 ไม่ให้แสดงผลเพี้ยนเป็น B1Nov\n"
            "• สำรองข้อมูลอัตโนมัติ: ก่อนบันทึกทับไฟล์จริง โปรแกรมจะสร้างไฟล์สำรองนามสกุล .bak ไว้อัตโนมัติเสมอในโฟลเดอร์เดียวกัน\n"
            "• ป้องกันการบันทึกทับขณะเปิดไฟล์: หากไฟล์กำลังถูกเปิดอยู่ใน Microsoft Excel ระบบจะแจ้งเตือนให้ปิดไฟล์ก่อนอย่างปลอดภัย"
        )
        lbl4 = ctk.CTkLabel(c4, text=desc4, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left", wraplength=1040)
        lbl4.pack(anchor="w", padx=22, pady=(0, 18))

    def _build_tab_steps(self, parent):
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=4, pady=4)

        # ขั้นตอนที่ 1
        c1 = self._create_card(scroll, "ขั้นตอนที่ 1", "#1d4ed8", "เลือก 'ไฟล์ STAFF TIME (.xlsx)' ประจำงวด")
        desc1 = (
            "• คลิกปุ่ม 'เลือกไฟล์ STAFF TIME...' หรือลากไฟล์มาวาง (Drag & Drop) ลงในกรอบที่ 1 ได้ทันที\n"
            "• เลือกไฟล์หลักของโครงการประจำงวด เช่น 'STAFF TIME-11.2026.xlsx'\n"
            "• ระบบจะตรวจสอบโครงสร้างและค้นหาชีทรายวันทั้งหมดให้อัตโนมัติ (เช่น ชีท 11.10.26 ถึง 31.10.26)"
        )
        lbl1 = ctk.CTkLabel(c1, text=desc1, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left", wraplength=1040)
        lbl1.pack(anchor="w", padx=22, pady=(0, 18))

        # ขั้นตอนที่ 2
        c2 = self._create_card(scroll, "ขั้นตอนที่ 2", "#4f46e5", "เลือกไฟล์ข้อมูลนำเข้า (วันลา หรือ ใบแจ้งเวลา)")
        desc2 = (
            "• ช่อง 2.1 (การลาที่ได้รับการอนุมัติ): เลือกไฟล์ 'อนุมัติ.xlsx' ที่ Export มาจากระบบ CNTIWEB\n"
            "• ช่อง 2.2 (ใบแจ้งการมาทำงาน): เลือกไฟล์ 'ใบแจ้งการมาทำงาน.xlsx' ที่ Export จากระบบ CNTIWEB\n"
            "• 💡 สะดวกยิ่งขึ้น: ลากไฟล์มาวาง (Drag & Drop) ได้ทั้งสองช่อง หรือลากทั้งสองไฟล์พร้อมกันได้ทันที\n"
            "• สามารถเลือกทำพร้อมกันทั้ง 2 ไฟล์ หรือทำทีละไฟล์ก็ได้ตามต้องการ"
        )
        lbl2 = ctk.CTkLabel(c2, text=desc2, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left", wraplength=1040)
        lbl2.pack(anchor="w", padx=22, pady=(0, 18))

        # ขั้นตอนที่ 3
        c3 = self._create_card(scroll, "ขั้นตอนที่ 3", "#059669", "ตรวจสอบรายการแก้ไข หรือ เริ่มประมวลผลทันที")
        desc3 = (
            "• ปุ่ม '🔍 ตรวจสอบรายการแก้ไขก่อนบันทึกจริง': แนะนำให้คลิกก่อน เพื่อเปิดดูทุกจุดที่โปรแกรมจะทำการบันทึก มีตัวกรองแยกประเภทและช่องค้นหา\n"
            "• ปุ่ม '⚡ เริ่มประมวลผลและบันทึกข้อมูล': บันทึกข้อมูลและสร้างไฟล์ใหม่ทันที พร้อมออกรายงานผล Audit Report .xlsx ให้ครบถ้วน\n"
            "• ปุ่ม '📊 วิเคราะห์เวลาทำงานผิดปกติ': ตรวจจับพนักงานที่ลืมสแกนนิ้ว สแกนรอบเดียว หรือยื่นใบแจ้งเวลาซ้ำ พร้อมส่งออก Excel สรุปผลได้ทันที"
        )
        lbl3 = ctk.CTkLabel(c3, text=desc3, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left", wraplength=1040)
        lbl3.pack(anchor="w", padx=22, pady=(0, 18))

    def _build_tab_rules(self, parent):
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=4, pady=4)

        # กฎเวลาเข้า-ออก
        c1 = self._create_card(scroll, "กฎเวลาเข้า-ออก", "#d97706", "⏰ กฎเวลาการเข้า-ออกงาน (Attendance Rules)")
        desc1 = (
            "1. เข้างานช่วงเช้า (Check-in ลงช่อง L):\n"
            "   • หากมีใบแจ้งเวลาในช่วง 04:01 - 11:30 น. ➔ บันทึกเวลาเข้างานมาตรฐานเป็น 07:30 อัตโนมัติ\n\n"
            "2. เลิกงานช่วงเย็น/ดึกข้ามเที่ยงคืน (Check-out ลงช่อง M):\n"
            "   • รองรับเวลาเลิกงานตั้งแต่ 16:30 น. และหลังเที่ยงคืนจนถึง 04:00 น. ของวันถัดไป โดยปัดเศษนาทีลงช่วงละ 30 นาที (:00 หรือ :30) เสมอ\n"
            "     - 16:55  ➔  ปัดลงเป็น  16:30\n"
            "     - 17:00  ➔  คงเดิมที่   17:00\n"
            "     - 17:10  ➔  ปัดลงเป็น  17:00\n"
            "     - 17:33  ➔  ปัดลงเป็น  17:30\n"
            "     - 18:05  ➔  ปัดลงเป็น  18:00\n"
            "     - 18:31  ➔  ปัดลงเป็น  18:30\n"
            "     - 01:45  ➔  ปัดลงเป็น  01:30 (เลิกดึกหลังเที่ยงคืน)\n\n"
            "3. เติมหมายเหตุอัตโนมัติ:\n"
            "   • ระบบจะเติมคำว่า 'มีใบแจ้งฯ' ลงในช่องประเภทลา (ช่อง G) ให้โดยอัตโนมัติ เพื่อให้ผู้ดูแลตรวจสอบได้ง่าย"
        )
        lbl1 = ctk.CTkLabel(c1, text=desc1, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left", wraplength=1040)
        lbl1.pack(anchor="w", padx=22, pady=(0, 18))

        # กฎรหัสย่อวันลา
        c2 = self._create_card(scroll, "กฎรหัสวันลา", "#7c3aed", "📋 กฎรหัสย่อวันลา (ช่อง Q) และการตัดคำภาษาไทย")
        desc2 = (
            "1. การตัดคำภาษาไทย:\n"
            "   • ระบบจะตัดข้อความภาษาอังกฤษออก เหลือเพียงชื่อภาษาไทยที่กระชับ เช่น 'ลาป่วย - Sick Leave' ➔ เหลือเพียง 'ลาป่วย'\n\n"
            "2. รหัสตัวย่อลงช่อง Q:\n"
            "   • พ  =  ลาพักร้อน (Annual Leave)\n"
            "   • ป  =  ลาป่วย (Sick Leave)\n"
            "   • อ  =  ลากิจ, ลาไม่ได้รับค่าจ้าง, หรือการลาประเภทอื่นๆ ทั้งหมด\n\n"
            "3. กรณีการลาไม่เต็มวัน (ระบุชั่วโมง):\n"
            "   • ลาได้รับค่าจ้าง (ลาป่วย/ลาพักร้อน/ลากิจ): ระบุชั่วโมงชัดเจน เช่น 'ลาป่วย 3.5 ชม.' และปรับเวลาเข้า 07:30 (ลาเช้า) หรือออก 16:30 (ลาบ่าย) อัตโนมัติ\n"
            "   • ลาโดยไม่ได้รับค่าจ้าง (ไม่เต็มวัน): บันทึกเฉพาะข้อความวันลา ห้ามฝัง 07:30 หรือ 16:30 (เพื่อไม่ให้ได้ชั่วโมงทำงานช่วงที่ลา) และรอสแกนจริงหรือใบแจ้งฯ"
        )
        lbl2 = ctk.CTkLabel(c2, text=desc2, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left", wraplength=1040)
        lbl2.pack(anchor="w", padx=22, pady=(0, 18))

        # กฎวันหยุดบริษัทและการลาคร่อมวันหยุด
        c3 = self._create_card(scroll, "กฎการลาคร่อมวันหยุด", "#059669", "🏖️ กฎการลาคร่อมวันหยุดบริษัทและวันอาทิตย์ (Weekend & Holiday Leave Policy)")
        desc3 = (
            "1. กรณีลาคร่อมวันอาทิตย์หรือวันหยุดบริษัท (Multi-Day Consecutive Leave):\n"
            "   • หากพนักงานยื่นลาติดต่อกันมากกว่า 1 วัน (เช่น ลาพักร้อน, ลาป่วย, ลาไม่รับค่าจ้าง, ลาคลอด 5-90 วัน) แล้วช่วงวันลาไปตรงกับวันอาทิตย์หรือวันหยุดบริษัท ระบบจะ 'ไม่นับเป็นการลา'\n"
            "   • วันอาทิตย์: ถือเป็นวันหยุดประจำสัปดาห์ ไม่นำวันลามาบันทึก\n"
            "   • วันหยุดบริษัท/วันหยุดนักขัตฤกษ์: ถือเป็นวันหยุดตามปกติ บันทึกรหัส 'น' (กรณีไม่มีสแกน) หรือปล่อยตามสูตรคำนวณ (กรณีมีสแกนทำงาน) และช่องวันลา (ช่อง G) จะว่างเปล่า\n\n"
            "2. รองรับการลาต่อเนื่องระยะยาว (เช่น ลาคลอด / ลาไม่รับค่าจ้าง 90-98 วัน):\n"
            "   • ทุกวันอาทิตย์และวันหยุดนักขัตฤกษ์ที่ตกอยู่ในช่วง 90 วัน จะได้รับการยกเว้นจากการเป็นวันลาอย่างสมบูรณ์แบบ\n\n"
            "3. บรรจุปฏิทินวันหยุดบริษัท 2569 (2026) และ 2570 (2027) รวม 30 วัน:\n"
            "   • ตรวจสอบวันหยุดตามประกาศฝ่ายทรัพยากรบุคคลของ CNT อัตโนมัติแม่นยำ 100%"
        )
        lbl3 = ctk.CTkLabel(c3, text=desc3, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left", wraplength=1040)
        lbl3.pack(anchor="w", padx=22, pady=(0, 18))

    def _build_tab_safeguards(self, parent):
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=4, pady=4)

        safeguards = [
            ("ชั้นที่ 1", "#059669", "🛡️ ชั้นที่ 1: ตรวจสอบสแกนนิ้วดิบ (Biometric Scan Protection)",
             "ระบบตรวจช่องสแกนนิ้วดิบ (ช่อง E) หากพบว่าพนักงานมีการสแกนนิ้วครบทั้งเช้า (ตั้งแต่ 04:00 น.) และเลิกงาน (เย็น) แล้ว ระบบจะ 'ข้าม' ข้อมูลวันลาหรือใบแจ้งเวลาในวันนั้นทันที เพื่อป้องกันกรณีพนักงานจำวันผิด กรอกลาผิดวัน หรือแจ้งเวลาซ้ำซ้อน"),
            ("ชั้นที่ 2", "#059669", "🛡️ ชั้นที่ 2: ดับเบิลเช็คชื่อพนักงาน (Double-Check Name Similarity)",
             "ระบบเปรียบเทียบชื่อพนักงานในไฟล์นำเข้ากับชื่อที่ปรากฏในชีท STAFF TIME หากรหัสพนักงานตรงกันแต่ชื่อไม่ตรง (เช่น มีการคีย์รหัสผิดในไฟล์หลัก) ระบบจะข้ามเพื่อความปลอดภัย พร้อมแจ้งเตือนใน Log และ Audit Report ทันที"),
            ("ชั้นที่ 3", "#059669", "🛡️ ชั้นที่ 3: ตรวจจับข้อมูลขัดแย้ง (Conflict Detection)",
             "หากพนักงานคนเดียวกันในวันเดียวกัน มีทั้ง 'วันลาเต็มวัน' และ 'ใบแจ้งการมาทำงาน' ชนกัน ระบบจะยึด 'วันลาที่ได้รับการอนุมัติ' เป็นหลัก และข้ามใบแจ้งเวลา พร้อมแจ้งเตือนในรายงาน"),
            ("ชั้นที่ 4", "#059669", "🛡️ ชั้นที่ 4: ตรวจจับสแกนเดี่ยวซ้ำซ้อน (Redundant Single Scan)",
             "หากพนักงานมีสแกนเช้าจริงอยู่แล้ว แต่ไปยื่นใบแจ้งเวลาเข้างาน ระบบจะข้ามให้ เพราะมีเวลาสแกนจริงอยู่แล้ว เช่นเดียวกันหากมีสแกนเย็น >= 16:30 อยู่แล้ว จะข้ามใบแจ้งเวลาเลิกงาน"),
            ("ชั้นที่ 5", "#059669", "🛡️ ชั้นที่ 5: รายงานผลการตรวจสอบ Audit & Discrepancy Report (.xlsx)",
             "ทุกครั้งที่ประมวลผลเสร็จสิ้น ระบบจะสร้างไฟล์ 'Audit_Report_วันที่.xlsx' บันทึกรายละเอียดครบ 100% ทุกบรรทัด ทั้งรายการที่อัปเดตสำเร็จ และรายการที่ติดเงื่อนไขพร้อมระบุเหตุผลอย่างชัดเจน")
        ]

        for badge, color, title, desc in safeguards:
            c = self._create_card(scroll, badge, color, title)
            lbl = ctk.CTkLabel(c, text=desc, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left")
            lbl.pack(anchor="w", padx=22, pady=(0, 18))

    def _build_tab_columns(self, parent):
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=4, pady=4)

        c = self._create_card(scroll, "ตั้งค่าคอลัมน์", "#0284c7", "📌 ตำแหน่งคอลัมน์มาตรฐาน (รองรับปรับเปลี่ยนได้ทุกโครงการ)")
        desc = (
            "โปรแกรมรองรับการปรับแต่งตำแหน่งคอลัมน์เป้าหมายใน 'ข้อ 3. ตั้งค่าตำแหน่งคอลัมน์' บนหน้าต่างหลัก\n"
            "เผื่อกรณีโครงการอื่นของ CNT ใช้เทมเพลตที่คอลัมน์แตกต่างกัน โดยระบบจะจดจำค่าไว้ถาวรตลอดไป:\n\n"
            "• คอลัมน์ A (รหัสพนักงาน) : รหัสพนักงานประจำแถวนั้น\n"
            "• คอลัมน์ B (ชื่อพนักงาน) : ใช้ทำ Double-Check ตรวจสอบความถูกต้องของชื่อตัวกับไฟล์นำเข้า\n"
            "• คอลัมน์ E (สแกนดิบ) : เวลาสแกนนิ้วดิบ (Time) เช่น '07:28 17:02'\n"
            "• คอลัมน์ G (ประเภทลา) : ลงชื่อวันลาภาษาไทย หรือเติมข้อความ 'มีใบแจ้งฯ'\n"
            "• คอลัมน์ L (เวลาเข้า) : เวลาเข้างาน Check-in (ลง 07:30)\n"
            "• คอลัมน์ M (เวลาออก) : เวลาเลิกงาน Check-out (ลงเวลาปัดเศษลง 30 นาที)\n"
            "• คอลัมน์ Q (รหัสย่อ) : ลงรหัสตัวย่อ พ / ป / อ\n"
            "• เริ่มแถวที่ 2 : แถวแรกที่เริ่มมีข้อมูลพนักงาน (ข้ามหัวตารางแถวที่ 1)\n\n"
            "💡 หากต้องการกลับไปใช้ค่าเริ่มต้น สามารถคลิกปุ่ม 'คืนค่ามาตรฐาน' บนหน้าต่างหลักได้ตลอดเวลา"
        )
        lbl = ctk.CTkLabel(c, text=desc, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left")
        lbl.pack(anchor="w", padx=22, pady=(0, 18))

    def _build_tab_faq(self, parent):
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=4, pady=4)

        faqs = [
            ("คำถามที่ 1", "#0284c7", "Q: ทำไมข้อมูลของพนักงานบางคนถึงไม่ถูกนำไปกรอกลงในชีท?",
             "ตอบ: มีสาเหตุที่เป็นไปได้ตามระบบกันพลาด ดังนี้ครับ:\n"
             "1. พนักงานมีสแกนนิ้วครบทั้งเช้าและเย็นแล้ว (ระบบป้องกันการยื่นลาผิดวัน)\n"
             "2. มีข้อมูลเดิมหรือเวลาเดิมตรงกับเป้าหมายอยู่แล้วในช่องนั้น (ระบบข้ามเพื่อไม่เขียนทับซ้ำ)\n"
             "3. ชื่อพนักงานในชีท STAFF TIME ไม่ตรงกับไฟล์นำเข้า (ระบบข้ามเพื่อป้องกันคีย์รหัสผิด)\n"
             "4. วันที่ในไฟล์นำเข้าไม่ได้อยู่ในช่วงงวดของไฟล์ STAFF TIME\n\n"
             "💡 ท่านสามารถกดปุ่ม 'ตรวจสอบรายการแก้ไข' หรือเปิดไฟล์ 'Audit Report' เพื่อดูเหตุผลรายคนได้ทันที"),

            ("คำถามที่ 2", "#0284c7", "Q: ไฟล์ผลลัพธ์ถูกบันทึกไว้ที่ไหน และไฟล์ต้นฉบับจะเสียหายหรือไม่?",
             "ตอบ: ปลอดภัย 100% ครับ!\n"
             "• โหมดมาตรฐานจะบันทึกผลลงไฟล์ชื่อเดิมเพื่อให้เปิดใช้งานต่อได้ทันทีโดยไม่งงชื่อไฟล์ พร้อมสร้างสำเนาไฟล์ต้นฉบับระบุวัน-เวลาแยกเก็บไว้ในโฟลเดอร์ 'Backup_STAFF_TIME\\' อัตโนมัติทุกครั้ง\n"
             "• ผ่านระบบ Safe Staging ตรวจสอบโครงสร้างไฟล์ Excel และกู้คืนปุ่มมาโคร/รูปภาพครบ 100% ก่อนบันทึกจริงเสมอ"),

            ("คำถามที่ 3", "#0284c7", "Q: หากต้องการดูข้อมูลของพนักงานรายคนแบบเจาะลึกทำอย่างไร?",
             "ตอบ: คลิกปุ่ม 'ตรวจสอบรายคน' บนแถบด้านบนของหน้าต่างหลัก แล้วพิมพ์รหัสหรือชื่อพนักงานเพื่อค้นหาประวัติการทำงานได้ทันที"),

            ("คำถามที่ 4", "#0284c7", "Q: ต้องการส่งโปรแกรมให้เพื่อนร่วมงานที่โครงการอื่นใช้งาน ต้องทำอย่างไร?",
             "ตอบ: สามารถส่งไฟล์ 'LeaveAutomation.exe' หรือ 'LeaveAutomation.zip' ให้เพื่อนร่วมงานได้ทันที\n"
             "โปรแกรมเป็นแบบ Standalone สามารถเปิดใช้งานได้ทันทีโดยไม่ต้องติดตั้ง Python หรือโปรแกรมเสริมใดๆ ทั้งสิ้น"),

            ("คำถามที่ 5", "#0284c7", "Q: นำเข้าไฟล์สแกนนิ้วหลายไฟล์แล้ว ทำไมชั่วโมงในหน้าแรก (WK.3-4-5) ถึงขึ้นอัตโนมัติ?",
             "ตอบ: โปรแกรมจะบันทึกรหัส AC-No และเวลาสแกนเข้าสู่ชีทรายวันของวันที่นั้นๆ (เช่น 01.11.26, 02.11.26)\n"
             "โดยสูตร Excel ประจำชีทจะคำนวณชั่วโมง (คอลัมน์ G ถึง P) และส่งต่อไปยังชีท Hours แล้วส่งต่อไปยังชีทสรุปงวด WK.3-4-5 ให้เอง 100% โดยที่ผู้ใช้ไม่ต้องกรอกอะไรซ้ำซ้อนเลยครับ"),

            ("คำถามที่ 6", "#0284c7", "Q: ระบบซิงค์ข้อมูลจาก CNTIWEB ดึงข้อมูลอะไรมาบ้าง และปลอดภัยหรือไม่?",
             "ตอบ: ดึงเฉพาะข้อมูล 2 ส่วนที่ได้รับอนุมัติแล้วเท่านั้น คือ 1) ข้อมูลวันลาอนุมัติ (Online Leave) และ 2) ใบแจ้งเวลาทำงาน/ลืมสแกน (Attendance Confirmation)\n"
             "รหัสผ่านจะถูกเข้ารหัสบันทึกไว้เฉพาะในเครื่องของท่านเท่านั้น ไม่มีการส่งออกภายนอก มั่นใจในความปลอดภัยระดับองค์กรได้ 100%")
        ,
            ("คำถามที่ 7", "#0284c7", "Q: ถ้าพนักงานยื่นลาช่วงยาว แล้วมีวันอาทิตย์หรือวันหยุดนักขัตฤกษ์คั่นกลาง โปรแกรมจะลงวันลาอย่างไร?",
             "ตอบ: โปรแกรมจะข้ามวันอาทิตย์และวันหยุดบริษัทโดยอัตโนมัติทุกประเภทการลา ไม่นำวันลาไปบันทึกในวันหยุดเหล่านั้น (โดยวันหยุดนักขัตฤกษ์ที่ไม่มีสแกนจะลงรหัส 'น' ตามปกติ และถ้ามีสแกนทำงานจะปล่อยคำนวณตามสูตร Excel ครับ)")
        ]

        for badge, color, q, a in faqs:
            c = self._create_card(scroll, badge, color, q)
            lbl = ctk.CTkLabel(c, text=a, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#1e293b", justify="left")
            lbl.pack(anchor="w", padx=22, pady=(0, 18))


# -------------------------------------------------------------
# หน้าต่างโมดอล: แสดงรายการที่จะแก้ไขทั้งหมด (Preview All Changes)
# รองรับ Pagination ทรงประสิทธิภาพ ป้องกันกระตุกกรณีไฟล์ใหญ่
# -------------------------------------------------------------

class PreviewDialog(ctk.CTkToplevel):
    def __init__(self, parent, summary, preview_items, on_proceed_callback=None, icon_path=None):
        super().__init__(parent)
        self.parent = parent
        self.summary = summary
        self.all_items = preview_items
        self.filtered_items = preview_items
        self.on_proceed_callback = on_proceed_callback
        self.current_filter = "all"
        self.font_family = DEFAULT_UI_FONT
        self.font_family_bold = DEFAULT_UI_FONT_BOLD

        # ตัวแปรแบ่งหน้าเพื่อความลื่นไหล (โหลดทันที ไม่กระตุก)
        self.display_limit = 25
        self.page_size = 25

        self.title("ตรวจสอบรายการแก้ไขทั้งหมดในไฟล์ STAFF TIME (Pre-Check Preview)")
        center_window(self, 1200, 860, parent)
        set_adaptive_minsize(self, 860, 560, parent)

        if icon_path and os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self.setup_ui()
        apply_windows_titlebar_theme(self, getattr(parent, 'theme_mode', 'light'))
        bring_dialog_to_front(self, self.parent)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

    def setup_ui(self):
        header = ctk.CTkFrame(self, fg_color=COLOR_SURFACE, border_width=1, border_color=COLOR_BORDER, corner_radius=0, height=96)
        header.pack(fill="x")

        lbl_t = ctk.CTkLabel(
            header,
            text="📋 รายการที่จะแก้ไขทั้งหมดในไฟล์ STAFF TIME (Pre-Check Preview)",
            font=ctk.CTkFont(family=self.font_family_bold, size=28),
            text_color=COLOR_TEXT_PRIMARY
        )
        lbl_t.pack(pady=(14, 2))

        lbl_sub = ctk.CTkLabel(
            header,
            text=f"งวดวันที่: {self.summary.get('date_range', '-')} | ตรวจสอบทุกจุดก่อนบันทึกลงไฟล์จริง ปลอดภัย 100%",
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color=COLOR_TEXT_SECONDARY
        )
        lbl_sub.pack(pady=(0, 14))

        # KPI Summary Bar (Bento Grid)
        kpi_frame = ctk.CTkFrame(self, fg_color="transparent")
        kpi_frame.pack(fill="x", padx=18, pady=(12, 8))
        for col_i in range(5):
            kpi_frame.grid_columnconfigure(col_i, weight=1)

        kpis = [
            ("รายการทั้งหมด", str(self.summary.get('total_items', 0)), "#0f172a", "#f1f5f9"),
            ("จะอัปเดต", str(self.summary.get('updates_count', 0)), "#15803d", "#dcfce7"),
            ("ข้าม (ติดเงื่อนไข)", str(self.summary.get('skips_count', 0)), "#b45309", "#fef3c7"),
            ("ข้อมูลขัดแย้ง", str(self.summary.get('conflict_count', 0)), "#b91c1c", "#fee2e2"),
            ("จำนวนชีทรายวัน", f"{self.summary.get('sheets_count', 0)} ชีท", "#0369a1", "#e0f2fe")
        ]

        for idx, (label, val, fg_txt, bg_pill) in enumerate(kpis):
            card = ctk.CTkFrame(kpi_frame, fg_color=bg_pill, corner_radius=14, border_width=1.5, border_color="#cbd5e1")
            card.grid(row=0, column=idx, padx=6, pady=4, sticky="nsew")
            lbl_v = ctk.CTkLabel(card, text=val, font=ctk.CTkFont(family=self.font_family_bold, size=36), text_color=fg_txt)
            lbl_v.pack(pady=(10, 2))
            lbl_l = ctk.CTkLabel(card, text=label, font=ctk.CTkFont(family=self.font_family_bold, size=18), text_color="#334155")
            lbl_l.pack(pady=(0, 10))

        # Filter & Search Controls
        filter_bar = ctk.CTkFrame(self, fg_color="transparent")
        filter_bar.pack(fill="x", padx=18, pady=(6, 8))
        filter_bar.grid_columnconfigure(0, weight=1)

        self.search_entry = ctk.CTkEntry(
            filter_bar,
            placeholder_text="🔍 ค้นหารหัสพนักงาน, ชื่อพนักงาน, หรือชีทวันที่...",
            font=ctk.CTkFont(family=self.font_family, size=18),
            height=46,
            corner_radius=8
        )
        self.search_entry.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        self.search_entry.bind("<KeyRelease>", lambda e: self.apply_filters())

        self.btn_f_all = ctk.CTkButton(
            filter_bar, text=f"ทั้งหมด ({len(self.all_items)})", font=ctk.CTkFont(family=self.font_family_bold, size=16),
            fg_color="#1d4ed8", width=110, height=44, corner_radius=8,
            command=lambda: self.set_filter("all")
        )
        self.btn_f_all.grid(row=0, column=1, padx=3)

        self.btn_f_upd = ctk.CTkButton(
            filter_bar, text=f"✅ จะอัปเดต ({self.summary.get('updates_count', 0)})", font=ctk.CTkFont(family=self.font_family_bold, size=16),
            fg_color="#e2e8f0", text_color="#15803d", hover_color="#bbf7d0", width=135, height=44, corner_radius=8,
            command=lambda: self.set_filter("update")
        )
        self.btn_f_upd.grid(row=0, column=2, padx=3)

        self.btn_f_skip = ctk.CTkButton(
            filter_bar, text=f"⚠️ ข้าม ({self.summary.get('skips_count', 0)})", font=ctk.CTkFont(family=self.font_family_bold, size=16),
            fg_color="#e2e8f0", text_color="#b45309", hover_color="#fde68a", width=120, height=44, corner_radius=8,
            command=lambda: self.set_filter("skips")
        )
        self.btn_f_skip.grid(row=0, column=3, padx=3)

        self.btn_f_conf = ctk.CTkButton(
            filter_bar, text=f"⚡ ขัดแย้ง ({self.summary.get('conflict_count', 0)})", font=ctk.CTkFont(family=self.font_family_bold, size=16),
            fg_color="#e2e8f0", text_color="#b91c1c", hover_color="#fecaca", width=130, height=44, corner_radius=8,
            command=lambda: self.set_filter("conflict")
        )
        self.btn_f_conf.grid(row=0, column=4, padx=(3, 0))

        self.lbl_counter = ctk.CTkLabel(
            self,
            text=f"แสดง {min(self.display_limit, len(self.all_items))} จากทั้งหมด {len(self.all_items)} รายการ",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            text_color="#475569"
        )
        self.lbl_counter.pack(anchor="w", padx=20, pady=(0, 6))

        # Scrollable Container
        self.scroll_items = ctk.CTkScrollableFrame(self, fg_color="#f1f5f9", corner_radius=12)
        self.scroll_items.pack(fill="both", expand=True, padx=18, pady=(0, 10))
        self.scroll_items.grid_columnconfigure(0, weight=1)

        # Bottom Action Bar
        bottom_frame = ctk.CTkFrame(self, fg_color="transparent")
        bottom_frame.pack(fill="x", padx=18, pady=(0, 12))
        bottom_frame.grid_columnconfigure(0, weight=1)

        btn_cancel = ctk.CTkButton(
            bottom_frame,
            text="✕ ปิดหน้าต่างตรวจสอบ",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            fg_color="#334155",
            hover_color="#1e293b",
            height=48,
            width=210,
            corner_radius=10,
            command=self.destroy
        )
        btn_cancel.grid(row=0, column=1, padx=(0, 10))

        if self.on_proceed_callback:
            btn_proceed = ctk.CTkButton(
                bottom_frame,
                text="⚡ ยืนยันและเริ่มประมวลผลบันทึกไฟล์ทันที",
                font=ctk.CTkFont(family=self.font_family_bold, size=20),
                fg_color="#f59e0b",
                hover_color="#d97706",
                height=48,
                corner_radius=10,
                command=self._proceed
            )
            btn_proceed.grid(row=0, column=2)
            add_tooltip(btn_proceed, "ดำเนินการประมวลผลและบันทึกข้อมูลลงไฟล์ Excel ทันที")

        add_tooltip(btn_cancel, "ปิดหน้าต่างตรวจสอบ Pre-Check")
        add_tooltip(self.btn_f_all, "แสดงรายการแก้ไขทั้งหมด")
        add_tooltip(self.btn_f_upd, "กรองเฉพาะรายการที่จะอัปเดตลงตาราง")
        add_tooltip(self.btn_f_skip, "กรองเฉพาะรายการที่ระบบข้าม (เนื่องจากมีข้อมูลอยู่แล้วหรือตรงกัน)")
        add_tooltip(self.btn_f_conf, "กรองเฉพาะรายการที่มีข้อมูลขัดแย้ง")

        self.render_items()

    def set_filter(self, filter_name):
        self.current_filter = filter_name
        self.display_limit = self.page_size
        btns = [
            ("all", self.btn_f_all, "#1d4ed8", "#ffffff"),
            ("update", self.btn_f_upd, "#15803d", "#ffffff"),
            ("skips", self.btn_f_skip, "#b45309", "#ffffff"),
            ("conflict", self.btn_f_conf, "#b91c1c", "#ffffff")
        ]
        for f_key, btn, active_bg, active_fg in btns:
            if f_key == filter_name:
                btn.configure(fg_color=active_bg, text_color=active_fg)
            else:
                btn.configure(fg_color="#e2e8f0", text_color="#334155")
        self.apply_filters()

    def apply_filters(self):
        query = self.search_entry.get().strip().lower()
        items = self.all_items

        if self.current_filter == "update":
            items = [x for x in items if x['status_type'] == 'update']
        elif self.current_filter == "skips":
            items = [x for x in items if x['status_type'] != 'update']
        elif self.current_filter == "conflict":
            items = [x for x in items if x['status_type'] == 'conflict']

        if query:
            filtered = []
            for item in items:
                text_corpus = f"{item['sheet']} {item['emp_id']} {item['input_name']} {item['sheet_name']} {item['action']} {item['status']}".lower()
                if query in text_corpus:
                    filtered.append(item)
            items = filtered

        self.filtered_items = items
        self.update_counter()
        self.render_items()

    def update_counter(self):
        showing = min(self.display_limit, len(self.filtered_items))
        self.lbl_counter.configure(text=f"แสดง {showing} จากที่กรองพบ {len(self.filtered_items)} รายการ (ทั้งหมด {len(self.all_items)})")

    def _load_more(self):
        self.display_limit += self.page_size
        self.update_counter()
        self.render_items()

    def _load_all(self):
        self.display_limit = len(self.filtered_items)
        self.update_counter()
        self.render_items()

    def render_items(self):
        for widget in self.scroll_items.winfo_children():
            widget.destroy()

        if not self.filtered_items:
            empty_card = ctk.CTkFrame(self.scroll_items, fg_color="#ffffff", corner_radius=12, border_width=1.5, border_color="#cbd5e1")
            empty_card.pack(fill="x", pady=20, padx=6)
            empty_lbl = ctk.CTkLabel(
                empty_card,
                text="ไม่พบรายการที่ตรงกับเงื่อนไขการค้นหา",
                font=ctk.CTkFont(family=self.font_family_bold, size=20),
                text_color="#94a3b8"
            )
            empty_lbl.pack(pady=30)
            return

        items_to_render = self.filtered_items[:self.display_limit]

        for idx, item in enumerate(items_to_render, 1):
            st = item['status_type']
            if st == 'update':
                card_bg = "#ffffff"
                border_col = "#86efac"
                badge_bg = "#dcfce7"
                badge_fg = "#15803d"
            elif st == 'conflict' or st == 'mismatch':
                card_bg = "#ffffff"
                border_col = "#fca5a5"
                badge_bg = "#fee2e2"
                badge_fg = "#b91c1c"
            else:
                card_bg = "#ffffff"
                border_col = "#cbd5e1"
                badge_bg = "#fef3c7"
                badge_fg = "#b45309"

            card = ctk.CTkFrame(self.scroll_items, fg_color=card_bg, corner_radius=12, border_width=1.5, border_color=border_col)
            card.pack(fill="x", pady=6, padx=4)
            card.grid_columnconfigure(1, weight=1)

            top_line = ctk.CTkFrame(card, fg_color="transparent")
            top_line.pack(fill="x", padx=16, pady=(12, 6))
            top_line.grid_columnconfigure(0, weight=1)

            emp_disp = f"รหัส {item['emp_id']} : {item['input_name']}"
            if item['sheet_name'] and item['sheet_name'] != '-':
                emp_disp += f" (ในชีท: {item['sheet_name']})"

            lbl_emp = ctk.CTkLabel(
                top_line,
                text=f"[{idx:03d}] ชีท {item['sheet']}  |  {emp_disp}  |  ประเภท: {item['type']}",
                font=ctk.CTkFont(family=self.font_family_bold, size=20),
                text_color="#0f172a"
            )
            lbl_emp.grid(row=0, column=0, sticky="w")

            badge = ctk.CTkLabel(
                top_line,
                text=f"  {item['status']}  ",
                font=ctk.CTkFont(family=self.font_family_bold, size=16),
                text_color=badge_fg,
                fg_color=badge_bg,
                corner_radius=8,
                height=32
            )
            badge.grid(row=0, column=1, sticky="e")

            mid_line = ctk.CTkFrame(card, fg_color="transparent")
            mid_line.pack(fill="x", padx=16, pady=(0, 6))
            
            action_text = f"• การดำเนินการ: {item['action']}"
            lbl_action = ctk.CTkLabel(
                mid_line,
                text=action_text,
                font=ctk.CTkFont(family=self.font_family_bold if st == 'update' else self.font_family, size=18),
                text_color="#15803d" if st == 'update' else "#334155"
            )
            lbl_action.pack(anchor="w")

            bot_line = ctk.CTkFrame(card, fg_color="transparent")
            bot_line.pack(fill="x", padx=16, pady=(0, 12))
            
            sub_info = f"• ช่องเป้าหมาย: [{item.get('target_cells', '-')}]  |  สแกนจริงในชีท (ช่อง E): {item.get('scans', '-')}"
            if item.get('detail'):
                sub_info += f"  |  รายละเอียด: {item['detail']}"

            lbl_sub = ctk.CTkLabel(
                bot_line,
                text=sub_info,
                font=ctk.CTkFont(family=self.font_family, size=18),
                text_color="#475569"
            )
            lbl_sub.pack(anchor="w")

        # ปุ่มโหลดเพิ่มเติมหากรายการเกิน limit
        if len(self.filtered_items) > self.display_limit:
            more_frame = ctk.CTkFrame(self.scroll_items, fg_color="transparent")
            more_frame.pack(fill="x", pady=12)
            more_frame.grid_columnconfigure(0, weight=1)
            more_frame.grid_columnconfigure(1, weight=1)

            btn_more = ctk.CTkButton(
                more_frame,
                text=f"➕ แสดงเพิ่มอีก {self.page_size} รายการ (กำลังแสดง {self.display_limit} จาก {len(self.filtered_items)})",
                font=ctk.CTkFont(family=self.font_family_bold, size=17),
                fg_color="#e0f2fe",
                text_color="#0369a1",
                hover_color="#bae6fd",
                height=46,
                corner_radius=8,
                command=self._load_more
            )
            btn_more.grid(row=0, column=0, padx=6, sticky="ew")

            btn_all = ctk.CTkButton(
                more_frame,
                text=f"⚡ แสดงทั้งหมด ({len(self.filtered_items)} รายการ)",
                font=ctk.CTkFont(family=self.font_family_bold, size=17),
                fg_color="#f1f5f9",
                text_color="#475569",
                hover_color="#e2e8f0",
                height=46,
                corner_radius=8,
                command=self._load_all
            )
            btn_all.grid(row=0, column=1, padx=6, sticky="ew")

    def _proceed(self):
        self.destroy()
        if self.on_proceed_callback:
            self.on_proceed_callback()


# -------------------------------------------------------------
# หน้าต่างโมดอล: ตรวจสอบรายคน (Employee Quick Inspector Dialog)
# -------------------------------------------------------------

class InspectorDialog(ctk.CTkToplevel):
    def __init__(self, parent, main_file, appr_file, att_file, col_config=None, icon_path=None):
        super().__init__(parent)
        self.parent = parent
        self.main_file = main_file
        self.appr_file = appr_file
        self.att_file = att_file
        self.col_config = col_config
        self.font_family = DEFAULT_UI_FONT
        self.font_family_bold = DEFAULT_UI_FONT_BOLD

        self.title("ระบบตรวจสอบข้อมูลรายบุคคล (Employee Quick Inspector)")
        center_window(self, 1160, 840, parent)
        set_adaptive_minsize(self, 860, 560, parent)

        if icon_path and os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self.setup_ui()
        apply_windows_titlebar_theme(self, getattr(parent, 'theme_mode', 'light'))
        bring_dialog_to_front(self, self.parent)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

    def setup_ui(self):
        header = ctk.CTkFrame(self, fg_color=COLOR_SURFACE, border_width=1, border_color=COLOR_BORDER, corner_radius=0, height=96)
        header.pack(fill="x")

        lbl_t = ctk.CTkLabel(
            header,
            text="🔍 ระบบตรวจสอบข้อมูลรายบุคคล (Employee Quick Inspector)",
            font=ctk.CTkFont(family=self.font_family_bold, size=28),
            text_color=COLOR_TEXT_PRIMARY
        )
        lbl_t.pack(pady=(14, 2))

        lbl_sub = ctk.CTkLabel(
            header,
            text="ตรวจสอบประวัติรายวันในไฟล์ STAFF TIME, วันลาที่ได้รับอนุมัติ และใบแจ้งเวลาทำงานของพนักงานรายบุคคล",
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color=COLOR_TEXT_SECONDARY
        )
        lbl_sub.pack(pady=(0, 14))

        search_card = ctk.CTkFrame(self, fg_color="#ffffff", corner_radius=12, border_width=1.5, border_color="#cbd5e1")
        search_card.pack(fill="x", padx=18, pady=(12, 8))
        search_card.grid_columnconfigure(0, weight=1)

        self.txt_query = ctk.CTkEntry(
            search_card,
            placeholder_text="พิมพ์รหัสพนักงาน หรือ ชื่อพนักงาน (เช่น 5539 หรือ นริศร)...",
            font=ctk.CTkFont(family=self.font_family, size=18),
            height=48,
            corner_radius=8
        )
        self.txt_query.grid(row=0, column=0, padx=(16, 12), pady=12, sticky="ew")
        self.txt_query.bind("<Return>", lambda e: self.do_search())

        btn_search = ctk.CTkButton(
            search_card,
            text="🔍 ค้นหาข้อมูล",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            fg_color="#1d4ed8",
            hover_color="#1557b0",
            width=135,
            height=48,
            corner_radius=8,
            command=self.do_search
        )
        btn_search.grid(row=0, column=1, padx=(0, 8), pady=12)

        btn_clear = ctk.CTkButton(
            search_card,
            text="✕ ล้าง",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            fg_color="#e2e8f0",
            hover_color="#cbd5e1",
            text_color="#334155",
            width=90,
            height=48,
            corner_radius=8,
            command=self.clear_search
        )
        btn_clear.grid(row=0, column=2, padx=(0, 16), pady=12)

        self.results_container = ctk.CTkFrame(self, fg_color="transparent")
        self.results_container.pack(fill="both", expand=True, padx=18, pady=(0, 8))

        # Bottom Bar with Close Button
        bot_bar = ctk.CTkFrame(self, fg_color="transparent")
        bot_bar.pack(fill="x", padx=18, pady=(0, 12))

        btn_close = ctk.CTkButton(
            bot_bar,
            text="ปิดหน้าต่าง",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            fg_color="#334155",
            hover_color="#1e293b",
            height=48,
            width=140,
            corner_radius=10,
            command=self.destroy
        )
        btn_close.pack(side="right")

        add_tooltip(btn_search, "ค้นหาประวัติการทำงานของพนักงาน")
        add_tooltip(btn_clear, "ล้างคำค้นหาและกลับสู่หน้าจอเริ่มต้น")
        add_tooltip(btn_close, "ปิดหน้าต่างตรวจสอบรายบุคคล")

        self.show_initial_state()

    def show_initial_state(self):
        for w in self.results_container.winfo_children():
            w.destroy()

        hint_card = ctk.CTkFrame(self.results_container, fg_color="#ffffff", corner_radius=12, border_width=1.5, border_color="#cbd5e1")
        hint_card.pack(fill="both", expand=True)

        lbl_hint = ctk.CTkLabel(
            hint_card,
            text="กรุณาพิมพ์รหัสพนักงาน หรือ ชื่อพนักงานในช่องค้นหาด้านบน แล้วกดปุ่ม 'ค้นหาข้อมูล'\n\nระบบจะรวบรวมประวัติการสแกนนิ้ว, วันลาที่อนุมัติ และใบแจ้งเวลาทั้งหมดของพนักงานท่านนั้นมาแสดงทันที",
            font=ctk.CTkFont(family=self.font_family, size=20),
            text_color="#64748b",
            justify="center"
        )
        lbl_hint.pack(expand=True, pady=40)

    def clear_search(self):
        self.txt_query.delete(0, 'end')
        self.show_initial_state()

    def do_search(self):
        query = self.txt_query.get().strip()
        if not query:
            return

        if not self.main_file or not os.path.exists(self.main_file):
            messagebox.showerror("แจ้งเตือน", "กรุณาเลือกไฟล์ STAFF TIME (.xlsx) ให้ถูกต้องก่อนค้นหา")
            return

        for w in self.results_container.winfo_children():
            w.destroy()

        lbl_loading = ctk.CTkLabel(
            self.results_container,
            text=f"⏳ กำลังค้นหาข้อมูลของ '{query}' ในไฟล์ STAFF TIME...",
            font=ctk.CTkFont(family=self.font_family_bold, size=22),
            text_color="#1d4ed8"
        )
        lbl_loading.pack(pady=40)
        self.update_idletasks()

        info = get_employee_details(query, self.main_file, self.appr_file, self.att_file, self.col_config)

        for w in self.results_container.winfo_children():
            w.destroy()

        if not info:
            not_found_card = ctk.CTkFrame(self.results_container, fg_color="#ffffff", corner_radius=12, border_width=1.5, border_color="#fca5a5")
            not_found_card.pack(fill="both", expand=True)
            lbl_nf = ctk.CTkLabel(
                not_found_card,
                text=f"❌ ไม่พบข้อมูลพนักงานที่ตรงกับคำค้นหา: '{query}'\nกรุณาตรวจสอบรหัสหรือชื่อพนักงานอีกครั้ง",
                font=ctk.CTkFont(family=self.font_family_bold, size=22),
                text_color="#b91c1c"
            )
            lbl_nf.pack(expand=True, pady=40)
            return

        profile_card = ctk.CTkFrame(self.results_container, fg_color="#ffffff", corner_radius=14, border_width=1.5, border_color="#3b82f6")
        profile_card.pack(fill="x", pady=(0, 8))

        top_p = ctk.CTkFrame(profile_card, fg_color="#eff6ff", corner_radius=10)
        top_p.pack(fill="x", padx=12, pady=(10, 8))

        lbl_name = ctk.CTkLabel(
            top_p,
            text=f"👤 รหัสพนักงาน: {info['emp_id']}   |   ชื่อ-นามสกุล: {info['emp_name']}",
            font=ctk.CTkFont(family=self.font_family_bold, size=24),
            text_color="#1e40af"
        )
        lbl_name.pack(anchor="w", padx=16, pady=10)

        # Bento Mini Chips Grid
        chips_frame = ctk.CTkFrame(profile_card, fg_color="transparent")
        chips_frame.pack(fill="x", padx=12, pady=(0, 10))
        for ci in range(5):
            chips_frame.grid_columnconfigure(ci, weight=1)

        chips_data = [
            (f"📅 ในงวด {info['total_days_in_period']} วัน", "#0f172a", "#f1f5f9"),
            (f"⏱️ มีสแกน {info['days_with_scans']} วัน", "#0369a1", "#e0f2fe"),
            (f"🏖️ วันลาบันทึกแล้ว {info['days_with_leaves']} วัน", "#b45309", "#fef3c7"),
            (f"📋 วันลาอนุมัติ {info['approved_leaves_count']} รายการ", "#7c3aed", "#f3e8ff"),
            (f"⏰ ใบแจ้งเวลา {info['attendance_notifications_count']} ฉบับ", "#15803d", "#dcfce7"),
        ]
        for c_idx, (c_text, c_fg, c_bg) in enumerate(chips_data):
            chip = ctk.CTkLabel(
                chips_frame,
                text=c_text,
                font=ctk.CTkFont(family=self.font_family_bold, size=16),
                text_color=c_fg,
                fg_color=c_bg,
                corner_radius=8,
                height=36
            )
            chip.grid(row=0, column=c_idx, padx=4, pady=2, sticky="ew")

        tabview = ctk.CTkTabview(self.results_container, corner_radius=12)
        tabview.pack(fill="both", expand=True)
        try:
            tabview._segmented_button.configure(font=ctk.CTkFont(family=self.font_family_bold, size=18), height=44)
        except Exception:
            pass

        tabview.add("ตารางรายวันใน STAFF TIME")
        tabview.add(f"การลาที่ได้รับอนุมัติ ({info['approved_leaves_count']})")
        tabview.add(f"ใบแจ้งการมาทำงาน ({info['attendance_notifications_count']})")

        # 1. Daily Tab
        t1 = tabview.tab("ตารางรายวันใน STAFF TIME")
        s1 = ctk.CTkScrollableFrame(t1, fg_color="transparent")
        s1.pack(fill="both", expand=True)

        for d in info['daily_records']:
            row_card = ctk.CTkFrame(s1, fg_color="#ffffff", corner_radius=10, border_width=1, border_color="#cbd5e1")
            row_card.pack(fill="x", pady=4, padx=2)
            row_card.grid_columnconfigure(0, weight=1)

            d_str = d['date'].strftime('%d/%m/%Y')
            status_text = []
            if d['has_in'] and d['has_out']:
                status_text.append("✅ สแกนครบ")
            elif d['has_in']:
                status_text.append("⚠️ สแกนเฉพาะเข้า")
            elif d['has_out']:
                status_text.append("⚠️ สแกนเฉพาะออก")
            else:
                status_text.append("❌ ไม่มีสแกน")

            if d['leave'] != '-':
                status_text.append(f"วันลา: {d['leave']}")

            top_t = f"{d_str} (ชีท {d['sheet']})  |  {' '.join(status_text)}"
            lbl_top = ctk.CTkLabel(row_card, text=top_t, font=ctk.CTkFont(family=self.font_family_bold, size=20), text_color="#0f172a")
            lbl_top.pack(anchor="w", padx=14, pady=(8, 4))

            det_t = f"สแกนจริง (E): {d['scans']}   |   เข้า (L): {d['in_time']}   |   ออก (M): {d['out_time']}   |   รหัสย่อ (Q): {d['code']}"
            lbl_det = ctk.CTkLabel(row_card, text=det_t, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#475569")
            lbl_det.pack(anchor="w", padx=14, pady=(0, 8))

        # 2. Approved Leaves Tab
        t2 = tabview.tab(f"การลาที่ได้รับอนุมัติ ({info['approved_leaves_count']})")
        s2 = ctk.CTkScrollableFrame(t2, fg_color="transparent")
        s2.pack(fill="both", expand=True)

        if not info['approved_leaves']:
            lbl_no = ctk.CTkLabel(s2, text="ไม่พบข้อมูลวันลาในไฟล์การลาที่ได้รับการอนุมัติ", font=ctk.CTkFont(family=self.font_family, size=18), text_color="#94a3b8")
            lbl_no.pack(pady=20)
        else:
            for idx, l in enumerate(info['approved_leaves'], 1):
                c = ctk.CTkFrame(s2, fg_color="#ffffff", corner_radius=10, border_width=1, border_color="#cbd5e1")
                c.pack(fill="x", pady=4, padx=2)
                d_str = l['date'].strftime('%d/%m/%Y')
                lbl_l1 = ctk.CTkLabel(c, text=f"[{idx}] วันที่: {d_str}   |   ประเภท: {l['leave_type_raw']}", font=ctk.CTkFont(family=self.font_family_bold, size=20), text_color="#b45309")
                lbl_l1.pack(anchor="w", padx=14, pady=(8, 4))
                hrs_display = f"{l['hours']:g} ชม." if l.get('hours') is not None else ""
                lbl_l2 = ctk.CTkLabel(c, text=f"จำนวน: {'ลาไม่เต็มวัน ' + hrs_display if l['is_partial'] else 'ลาเต็มวัน'}   |   ชื่อที่ระบุ: {l['emp_raw']}", font=ctk.CTkFont(family=self.font_family, size=18), text_color="#475569")
                lbl_l2.pack(anchor="w", padx=14, pady=(0, 8))

        # 3. Attendance Notifications Tab
        t3 = tabview.tab(f"ใบแจ้งการมาทำงาน ({info['attendance_notifications_count']})")
        s3 = ctk.CTkScrollableFrame(t3, fg_color="transparent")
        s3.pack(fill="both", expand=True)

        if not info['attendance_records']:
            lbl_no = ctk.CTkLabel(s3, text="ไม่พบข้อมูลในใบแจ้งการมาทำงาน", font=ctk.CTkFont(family=self.font_family, size=18), text_color="#94a3b8")
            lbl_no.pack(pady=20)
        else:
            for idx, a in enumerate(info['attendance_records'], 1):
                c = ctk.CTkFrame(s3, fg_color="#ffffff", corner_radius=10, border_width=1, border_color="#cbd5e1")
                c.pack(fill="x", pady=4, padx=2)
                d_str = a['date'].strftime('%d/%m/%Y')
                t_lbl = f"{a['target_time'].hour}:{a['target_time'].minute:02d}"
                side_lbl = "ช่วงเช้า (Check-in 07:30)" if a['target_col'] == 'L' else "ช่วงเย็น (Check-out ปัดเศษ 30 นาที)"
                lbl_a1 = ctk.CTkLabel(c, text=f"[{idx}] วันที่: {d_str}   |   {side_lbl}", font=ctk.CTkFont(family=self.font_family_bold, size=20), text_color="#15803d")
                lbl_a1.pack(anchor="w", padx=14, pady=(8, 4))
                lbl_a2 = ctk.CTkLabel(c, text=f"เวลาที่แจ้งมา: {a['orig_time']}   ➔   ปรับเป็น: {t_lbl} ลงช่อง {a['target_col']}", font=ctk.CTkFont(family=self.font_family, size=18), text_color="#475569")
                lbl_a2.pack(anchor="w", padx=14, pady=(0, 8))


# -------------------------------------------------------------
# หน้าต่างโมดอล: สถิติภาพรวมโครงการ (STAFF TIME Analytics Dialog)
# -------------------------------------------------------------

class AnalyticsDialog(ctk.CTkToplevel):
    def __init__(self, parent, main_file, appr_file, att_file, col_config=None, icon_path=None):
        super().__init__(parent)
        self.parent = parent
        self.main_file = main_file
        self.appr_file = appr_file
        self.att_file = att_file
        self.col_config = col_config
        self.font_family = DEFAULT_UI_FONT
        self.font_family_bold = DEFAULT_UI_FONT_BOLD

        self.title("สถิติภาพรวมเวลาทำงานและวันลา (STAFF TIME Analytics)")
        center_window(self, 1140, 840, parent)
        set_adaptive_minsize(self, 860, 560, parent)

        if icon_path and os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self.setup_ui()
        apply_windows_titlebar_theme(self, getattr(parent, 'theme_mode', 'light'))
        bring_dialog_to_front(self, self.parent)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

    def setup_ui(self):
        header = ctk.CTkFrame(self, fg_color=COLOR_SURFACE, border_width=1, border_color=COLOR_BORDER, corner_radius=0, height=96)
        header.pack(fill="x")

        lbl_t = ctk.CTkLabel(
            header,
            text="📊 สถิติภาพรวมเวลาทำงานและวันลา (STAFF TIME Analytics)",
            font=ctk.CTkFont(family=self.font_family_bold, size=28),
            text_color=COLOR_TEXT_PRIMARY
        )
        lbl_t.pack(pady=(14, 2))

        lbl_sub = ctk.CTkLabel(
            header,
            text="สรุปสถิติภาพรวมการลงเวลาทำงาน วันลาที่อนุมัติ และใบแจ้งเวลาประจำงวดของหน่วยงาน",
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color=COLOR_TEXT_SECONDARY
        )
        lbl_sub.pack(pady=(0, 14))

        scroll = ctk.CTkScrollableFrame(self, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=20, pady=12)

        lbl_load = ctk.CTkLabel(scroll, text="⏳ กำลังประมวลผลข้อมูลสถิติภาพรวม...", font=ctk.CTkFont(family=self.font_family_bold, size=20), text_color="#1a73e8")
        lbl_load.pack(pady=40)
        self.update_idletasks()

        data = get_project_analytics(self.main_file, self.appr_file, self.att_file, self.col_config)
        lbl_load.destroy()

        sm = data['summary']

        # Bento Grid Section: Modular Summary KPI Cards
        kpi_frame = ctk.CTkFrame(scroll, fg_color="transparent")
        kpi_frame.pack(fill="x", pady=(0, 16))
        for c_i in range(3):
            kpi_frame.grid_columnconfigure(c_i, weight=1)

        kpi_list = [
            ("👥 จำนวนพนักงานทั้งหมด", f"{sm.get('total_employees', 0)} คน", "#1d4ed8", "#eff6ff", 36),
            ("📅 งวดเวลาทำงาน", f"{sm.get('sheets_count', 0)} วัน", "#0f766e", "#f0fdfa", 36),
            ("🗓️ ช่วงวันที่", sm.get('date_range', '-'), "#0369a1", "#f0f9ff", 22),
            ("🏖️ ข้อมูลวันลาทั้งหมด", f"{sm.get('leave_updates', 0) + sm.get('leave_skips', 0)} รายการ", "#b45309", "#fffbeb", 34),
            ("⏰ ข้อมูลใบแจ้งเวลาทั้งหมด", f"{sm.get('attend_updates', 0) + sm.get('attend_skips', 0)} ฉบับ", "#15803d", "#f0fdf4", 34),
            ("🛡️ รายการที่ระบบกันพลาดทำงาน", f"{sm.get('skip_scan_count', 0) + sm.get('conflict_count', 0)} จุด", "#b91c1c", "#fef2f2", 34)
        ]

        for idx, (title, val, fg, bg, font_sz) in enumerate(kpi_list):
            row_idx = idx // 3
            col_idx = idx % 3
            p = ctk.CTkFrame(kpi_frame, fg_color=bg, corner_radius=12, border_width=1.5, border_color="#cbd5e1")
            p.grid(row=row_idx, column=col_idx, padx=8, pady=8, sticky="nsew")
            l1 = ctk.CTkLabel(p, text=title, font=ctk.CTkFont(family=self.font_family_bold, size=18), text_color=fg)
            l1.pack(pady=(12, 4), padx=10)
            l2 = ctk.CTkLabel(p, text=val, font=ctk.CTkFont(family=self.font_family_bold, size=font_sz), text_color=fg)
            l2.pack(pady=(0, 12), padx=10)

        # Section 1: Leave Breakdown Bento Card
        sec1 = ctk.CTkFrame(scroll, fg_color="#ffffff", corner_radius=14, border_width=1.5, border_color="#cbd5e1")
        sec1.pack(fill="x", pady=(0, 16))
        lbl_s1_t = ctk.CTkLabel(sec1, text="🏖️ สถิติแยกตามประเภทการลา (Leave Breakdown)", font=ctk.CTkFont(family=self.font_family_bold, size=22), text_color="#b45309")
        lbl_s1_t.pack(anchor="w", padx=20, pady=(16, 10))

        if data['leave_breakdown']:
            for l_type, cnt in sorted(data['leave_breakdown'].items(), key=lambda x: -x[1]):
                r_box = ctk.CTkFrame(sec1, fg_color="#fffbeb", corner_radius=8)
                r_box.pack(fill="x", padx=18, pady=5)
                r_box.grid_columnconfigure(0, weight=1)
                l_lbl = ctk.CTkLabel(r_box, text=f"• {l_type}", font=ctk.CTkFont(family=self.font_family, size=18), text_color="#92400e")
                l_lbl.grid(row=0, column=0, sticky="w", padx=14, pady=10)
                c_lbl = ctk.CTkLabel(r_box, text=f"{cnt} รายการ", font=ctk.CTkFont(family=self.font_family_bold, size=20), text_color="#b45309")
                c_lbl.grid(row=0, column=1, sticky="e", padx=14, pady=10)
        else:
            lbl_no_l = ctk.CTkLabel(sec1, text="ไม่มีข้อมูลวันลาในงวดนี้", font=ctk.CTkFont(family=self.font_family, size=18), text_color="#94a3b8")
            lbl_no_l.pack(anchor="w", padx=20, pady=(0, 16))

        # Section 2: Attendance Breakdown Bento Card
        sec2 = ctk.CTkFrame(scroll, fg_color="#ffffff", corner_radius=14, border_width=1.5, border_color="#cbd5e1")
        sec2.pack(fill="x", pady=(0, 16))
        lbl_s2_t = ctk.CTkLabel(sec2, text="⏰ สถิติใบแจ้งการมาทำงาน (Attendance Breakdown)", font=ctk.CTkFont(family=self.font_family_bold, size=22), text_color="#15803d")
        lbl_s2_t.pack(anchor="w", padx=20, pady=(16, 10))

        for a_type, cnt in data['attend_breakdown'].items():
            r_box = ctk.CTkFrame(sec2, fg_color="#f0fdf4", corner_radius=8)
            r_box.pack(fill="x", padx=18, pady=5)
            r_box.grid_columnconfigure(0, weight=1)
            l_lbl = ctk.CTkLabel(r_box, text=f"• {a_type}", font=ctk.CTkFont(family=self.font_family, size=18), text_color="#166534")
            l_lbl.grid(row=0, column=0, sticky="w", padx=14, pady=10)
            c_lbl = ctk.CTkLabel(r_box, text=f"{cnt} รายการ", font=ctk.CTkFont(family=self.font_family_bold, size=20), text_color="#15803d")
            c_lbl.grid(row=0, column=1, sticky="e", padx=14, pady=10)

        # Section 3: Safeguards Bento Card
        sec3 = ctk.CTkFrame(scroll, fg_color="#ffffff", corner_radius=14, border_width=1.5, border_color="#cbd5e1")
        sec3.pack(fill="x", pady=(0, 16))
        lbl_s3_t = ctk.CTkLabel(sec3, text="🛡️ การตรวจสอบความถูกต้องและความปลอดภัย (Safeguard Status)", font=ctk.CTkFont(family=self.font_family_bold, size=22), text_color="#1e293b")
        lbl_s3_t.pack(anchor="w", padx=20, pady=(16, 10))

        sg_items = [
            ("• สแกนนิ้วครบแล้ว (ข้ามวันลา/แจ้งเวลา เพื่อกันพลาด)", sm.get('skip_scan_count', 0)),
            ("• ข้อมูลเดิมตรงกันอยู่แล้วในตาราง", sm.get('skip_dup_count', 0)),
            ("• ข้อมูลขัดแย้ง (พบทั้งวันลาและใบแจ้งเวลาในวันเดียวกัน)", sm.get('conflict_count', 0)),
            ("• ไม่พบรหัสพนักงานในชีทของวันนั้น", sm.get('not_found_count', 0))
        ]

        for s_title, s_cnt in sg_items:
            r_box = ctk.CTkFrame(sec3, fg_color="#f8fafc", corner_radius=8)
            r_box.pack(fill="x", padx=18, pady=5)
            r_box.grid_columnconfigure(0, weight=1)
            l_lbl = ctk.CTkLabel(r_box, text=s_title, font=ctk.CTkFont(family=self.font_family, size=18), text_color="#334155")
            l_lbl.grid(row=0, column=0, sticky="w", padx=14, pady=10)
            c_lbl = ctk.CTkLabel(r_box, text=f"{s_cnt} จุด", font=ctk.CTkFont(family=self.font_family_bold, size=20), text_color="#0f172a")
            c_lbl.grid(row=0, column=1, sticky="e", padx=14, pady=10)

        sec3_pad = ctk.CTkFrame(sec3, fg_color="transparent", height=12)
        sec3_pad.pack()

        # Bottom Action Bar
        bot_bar = ctk.CTkFrame(self, fg_color="transparent")
        bot_bar.pack(fill="x", padx=20, pady=(4, 14))
        btn_close = ctk.CTkButton(
            bot_bar,
            text="ปิดหน้าต่างสถิติ",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            fg_color="#334155",
            hover_color="#1e293b",
            height=48,
            width=160,
            corner_radius=10,
            command=self.destroy
        )
        btn_close.pack(side="right")


# -------------------------------------------------------------


class AnomalyDialog(ctk.CTkToplevel):
    """หน้าต่างแสดงผลการวิเคราะห์เวลาทำงานและสแกนผิดปกติอัจฉริยะ (Senior-Friendly Bento Edition)"""
    def __init__(self, parent, main_file, col_config=None, icon_path=None, skip_sunday=True, skip_holiday=True, on_options_changed=None):
        super().__init__(parent)
        self.parent = parent
        self.main_file = main_file
        self.col_config = col_config
        self.skip_sunday = bool(skip_sunday)
        self.skip_holiday = bool(skip_holiday)
        self.on_options_changed = on_options_changed
        self.font_family = DEFAULT_UI_FONT
        self.font_family_bold = DEFAULT_UI_FONT_BOLD

        self.title("ระบบวิเคราะห์เวลาทำงานและสแกนผิดปกติอัจฉริยะ (Smart Attendance Anomaly Analyzer)")
        center_window(self, 1180, 860, parent)
        set_adaptive_minsize(self, 860, 560, parent)

        if icon_path and os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self.active_filter = "all"
        self.search_query = ""
        self.all_raw_anomalies = []
        self.anomalies_data = []
        self.excluded_sunday_count = 0
        self.excluded_holiday_count = 0

        self.setup_ui()
        apply_windows_titlebar_theme(self, getattr(parent, 'theme_mode', 'light'))
        self.load_data()
        bring_dialog_to_front(self, self.parent)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

    def setup_ui(self):
        # 1. Header
        header = ctk.CTkFrame(self, fg_color=COLOR_SURFACE, border_width=1, border_color=COLOR_BORDER, corner_radius=0, height=96)
        header.pack(fill="x")

        lbl_t = ctk.CTkLabel(
            header,
            text="⚠️ ระบบวิเคราะห์เวลาทำงานและสแกนผิดปกติอัจฉริยะ (Smart Anomaly Analyzer)",
            font=ctk.CTkFont(family=self.font_family_bold, size=28),
            text_color=COLOR_TEXT_PRIMARY
        )
        lbl_t.pack(pady=(14, 2))

        lbl_sub = ctk.CTkLabel(
            header,
            text="ตรวจจับสแกนขาเดียว, ทำงานไม่ครบ 8 ชม. (ต้องลาครึ่งวัน), และไม่พบการลงเวลาในวันทำงาน สำหรับทุกโครงการของ CNT",
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color=COLOR_TEXT_SECONDARY
        )
        lbl_sub.pack(pady=(0, 14))

        # 2. Summary Bento KPI Cards
        self.kpi_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.kpi_frame.pack(fill="x", padx=18, pady=(12, 6))
        for i in range(5):
            self.kpi_frame.grid_columnconfigure(i, weight=1)

        self.lbl_kpi_total = self._create_kpi_card(self.kpi_frame, 0, "⚠️ ผิดปกติทั้งหมด", "-", "#b45309", "#fffbeb")
        self.lbl_kpi_punch = self._create_kpi_card(self.kpi_frame, 1, "⏳ ลืมสแกน (ขาเดียว)", "-", "#b91c1c", "#fef2f2")
        self.lbl_kpi_incomplete = self._create_kpi_card(self.kpi_frame, 2, "⏰ ไม่ครบ 8 ชม.", "-", "#6d28d9", "#f5f3ff")
        self.lbl_kpi_absent = self._create_kpi_card(self.kpi_frame, 3, "🚫 ไม่พบสแกน/ไม่ลา", "-", "#c2410c", "#fff7ed")
        self.lbl_kpi_sheets = self._create_kpi_card(self.kpi_frame, 4, "📑 วันที่ตรวจพบ", "-", "#0369a1", "#f0f9ff")

        # 2.5 Visual Attendance Distribution Gauge (UI/UX Pro Max Bento)
        self.gauge_frame = ctk.CTkFrame(self, fg_color="#ffffff", corner_radius=12, border_width=1.5, border_color="#cbd5e1")
        self.gauge_frame.pack(fill="x", padx=18, pady=(4, 8))

        gf_top = ctk.CTkFrame(self.gauge_frame, fg_color="transparent")
        gf_top.pack(fill="x", padx=16, pady=(10, 6))
        lbl_g_title = ctk.CTkLabel(gf_top, text="📊 สัดส่วนความสมบูรณ์ของเวลาทำงาน", font=ctk.CTkFont(family=self.font_family_bold, size=18), text_color="#0f172a")
        lbl_g_title.pack(side="left")
        self.lbl_gauge_pct = ctk.CTkLabel(gf_top, text="กำลังวิเคราะห์ข้อมูล...", font=ctk.CTkFont(family=self.font_family_bold, size=17), text_color="#475569")
        self.lbl_gauge_pct.pack(side="right")

        self.bar_bg = ctk.CTkFrame(self.gauge_frame, fg_color="#e2e8f0", height=18, corner_radius=9)
        self.bar_bg.pack(fill="x", padx=16, pady=(0, 12))
        self.bar_bg.pack_propagate(False)

        # 2.8 Holiday & Sunday Skip Options Strip (ปกติไม่รับใบแจ้งในวันอาทิตย์และวันหยุดบริษัท)
        opt_frame = ctk.CTkFrame(self, fg_color="#ffffff", corner_radius=12, border_width=1.5, border_color="#cbd5e1")
        opt_frame.pack(fill="x", padx=18, pady=(0, 6))

        opt_row = ctk.CTkFrame(opt_frame, fg_color="transparent")
        opt_row.pack(fill="x", padx=16, pady=8)

        lbl_opt_title = ctk.CTkLabel(
            opt_row,
            text="🗓️ ตัวเลือก:",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            text_color="#0f172a"
        )
        lbl_opt_title.pack(side="left", padx=(0, 12))

        self.var_skip_sunday = ctk.BooleanVar(value=self.skip_sunday)
        self.chk_skip_sunday = ctk.CTkCheckBox(
            opt_row,
            text="ไม่นับวันอาทิตย์ (ปกติไม่รับใบแจ้งฯ)",
            variable=self.var_skip_sunday,
            font=ctk.CTkFont(family=self.font_family_bold, size=17),
            text_color="#1e293b",
            fg_color="#1d4ed8",
            hover_color="#1e40af",
            border_color="#64748b",
            checkbox_width=24,
            checkbox_height=24,
            corner_radius=6,
            command=self.on_day_filter_changed
        )
        self.chk_skip_sunday.pack(side="left", padx=(0, 18))

        self.var_skip_holiday = ctk.BooleanVar(value=self.skip_holiday)
        self.chk_skip_holiday = ctk.CTkCheckBox(
            opt_row,
            text="ไม่นับวันหยุดบริษัท (นักขัตฤกษ์)",
            variable=self.var_skip_holiday,
            font=ctk.CTkFont(family=self.font_family_bold, size=17),
            text_color="#1e293b",
            fg_color="#059669",
            hover_color="#047857",
            border_color="#64748b",
            checkbox_width=24,
            checkbox_height=24,
            corner_radius=6,
            command=self.on_day_filter_changed
        )
        self.chk_skip_holiday.pack(side="left", padx=(0, 12))

        self.lbl_excluded_badge = ctk.CTkLabel(
            opt_row,
            text="",
            font=ctk.CTkFont(family=self.font_family_bold, size=16),
            fg_color="#f1f5f9",
            text_color="#475569",
            corner_radius=8,
            height=32,
            padx=12
        )
        self.lbl_excluded_badge.pack(side="right")

        # 3. Filter & Controls Bar (แยกแถวค้นหาลงแถว 2 เพื่อให้ปุ่มกรองและปุ่มทำงานมีพื้นที่เต็มที่)
        ctrl_frame = ctk.CTkFrame(self, fg_color="transparent")
        ctrl_frame.pack(fill="x", padx=18, pady=8)
        ctrl_frame.grid_columnconfigure(0, weight=1)

        filter_box = ctk.CTkFrame(ctrl_frame, fg_color="transparent")
        filter_box.grid(row=0, column=0, sticky="w")

        self.btn_f_all = ctk.CTkButton(
            filter_box, text="ทั้งหมด", width=90, height=44, corner_radius=8,
            font=ctk.CTkFont(family=self.font_family_bold, size=17),
            fg_color="#1d4ed8", hover_color="#1e40af", command=lambda: self.set_filter("all")
        )
        self.btn_f_all.pack(side="left", padx=(0, 4))

        self.btn_f_punch = ctk.CTkButton(
            filter_box, text="ลืมสแกน (ขาเดียว)", width=155, height=44, corner_radius=8,
            font=ctk.CTkFont(family=self.font_family_bold, size=17),
            fg_color="#f1f5f9", hover_color="#e2e8f0", text_color="#334155", command=lambda: self.set_filter("missing_punch")
        )
        self.btn_f_punch.pack(side="left", padx=4)

        self.btn_f_incomplete = ctk.CTkButton(
            filter_box, text="ไม่ครบ 8 ชม.", width=130, height=44, corner_radius=8,
            font=ctk.CTkFont(family=self.font_family_bold, size=17),
            fg_color="#f1f5f9", hover_color="#e2e8f0", text_color="#334155", command=lambda: self.set_filter("incomplete_hours")
        )
        self.btn_f_incomplete.pack(side="left", padx=4)

        self.btn_f_absent = ctk.CTkButton(
            filter_box, text="ไม่พบสแกน/ไม่ลา", width=150, height=44, corner_radius=8,
            font=ctk.CTkFont(family=self.font_family_bold, size=17),
            fg_color="#f1f5f9", hover_color="#e2e8f0", text_color="#334155", command=lambda: self.set_filter("unrecorded_absence")
        )
        self.btn_f_absent.pack(side="left", padx=4)

        # Action Buttons Container (Right side)
        action_box = ctk.CTkFrame(ctrl_frame, fg_color="transparent")
        action_box.grid(row=0, column=1, sticky="e")

        self.btn_fill_sheet = ctk.CTkButton(
            action_box,
            text="📝 กรอกลงชีท \"ไม่มีแจ้งในระบบ\"",
            font=ctk.CTkFont(family=self.font_family_bold, size=17),
            fg_color="#1d4ed8",
            hover_color="#1e40af",
            height=44,
            corner_radius=8,
            command=self.fill_unrecorded_direct
        )
        self.btn_fill_sheet.pack(side="left", padx=(0, 6))

        self.btn_export = ctk.CTkButton(
            action_box,
            text="📥 ส่งออก Excel ฟอร์มบริษัท",
            font=ctk.CTkFont(family=self.font_family_bold, size=17),
            fg_color="#059669",
            hover_color="#047857",
            height=44,
            corner_radius=8,
            command=self.export_to_excel
        )
        self.btn_export.pack(side="left")

        # Search box (Full width on row 1)
        search_box = ctk.CTkFrame(ctrl_frame, fg_color="transparent")
        search_box.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        search_box.grid_columnconfigure(0, weight=1)

        self.txt_search = ctk.CTkEntry(
            search_box,
            placeholder_text="พิมพ์รหัสพนักงาน หรือชื่อพนักงานเพื่อกรอง...",
            font=ctk.CTkFont(family=self.font_family, size=18),
            height=44,
            corner_radius=8
        )
        self.txt_search.grid(row=0, column=0, sticky="ew")
        self.txt_search.bind("<KeyRelease>", lambda e: self.on_search_changed())

        # 4. Bottom Status Bar (pack ด้านล่างก่อน list_scroll เพื่อไม่ให้โดนซ่อนเมื่อย่อหน้าจอ/ซูม 125%)
        bot_bar = ctk.CTkFrame(self, fg_color="transparent")
        bot_bar.pack(side="bottom", fill="x", padx=18, pady=(0, 12))

        self.lbl_status = ctk.CTkLabel(
            bot_bar,
            text="กำลังโหลดข้อมูลการวิเคราะห์...",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            text_color=("#475569", "#CBD5E1")
        )
        self.lbl_status.pack(side="left")

        btn_close = ctk.CTkButton(
            bot_bar,
            text="ปิดหน้าต่าง",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            fg_color="#334155",
            hover_color="#1e293b",
            height=48,
            width=140,
            corner_radius=10,
            command=self.destroy
        )
        btn_close.pack(side="right")

        # 5. Results List Container
        self.list_scroll = ctk.CTkScrollableFrame(self, fg_color="#f1f5f9", corner_radius=12, height=120)
        self.list_scroll.pack(fill="both", expand=True, padx=18, pady=(4, 10))
        self.list_scroll.grid_columnconfigure(0, weight=1)

        # ผูก Tooltip (UI/UX Pro Max)
        add_tooltip(self.chk_skip_sunday, "เมื่อติ๊กเลือก จะไม่นับรายชื่อผู้ลืมสแกนในวันอาทิตย์ (เนื่องจากปกติไม่รับใบแจ้งเวลาวันอาทิตย์)")
        add_tooltip(self.chk_skip_holiday, "เมื่อติ๊กเลือก จะไม่นับรายชื่อผู้ลืมสแกนในวันหยุดบริษัท/นักขัตฤกษ์ (เนื่องจากปกติไม่รับใบแจ้งเวลาวันหยุด)")
        add_tooltip(self.btn_f_all, "แสดงรายการความผิดปกติทั้งหมดที่ตรวจพบ")
        add_tooltip(self.btn_f_punch, "กรองเฉพาะพนักงานที่มีสแกนนิ้วเพียงขาเดียว (ขาดเช้าหรือขาดเย็น)")
        add_tooltip(self.btn_f_incomplete, "กรองเฉพาะพนักงานที่ทำงานไม่ครบ 8 ชม. (ไม่รวมพัก 1 ชม.) และเข้าข่ายต้องลาครึ่งวันโดยไม่มีใบลา")
        add_tooltip(self.btn_f_absent, "กรองเฉพาะพนักงานที่ไม่มีสแกนนิ้วเลย และไม่ได้ลงวันลา")
        add_tooltip(self.btn_fill_sheet, "กรอกรายชื่อผู้ไม่มีการแจ้งออนไลน์ลงในชีท 'ไม่มีแจ้งในระบบ' ของไฟล์ STAFF TIME ทันที")
        add_tooltip(self.btn_export, "ส่งออกรายงานเป็นไฟล์ Excel ใหม่ตามแบบฟอร์มมาตรฐานของบริษัท")
        add_tooltip(btn_close, "ปิดหน้าต่างวิเคราะห์เวลาผิดปกติ")

    def _create_kpi_card(self, parent, col, title, initial_val, text_col, bg_col):
        """สร้าง Bento KPI Card ขนาดใหญ่ ชัดเจน อ่านง่าย สบายตา"""
        card = ctk.CTkFrame(parent, fg_color=bg_col, corner_radius=14, border_width=1.5, border_color="#cbd5e1")
        card.grid(row=0, column=col, padx=6, pady=4, sticky="nsew")
        lbl_v = ctk.CTkLabel(card, text=initial_val, font=ctk.CTkFont(family=self.font_family_bold, size=38), text_color=text_col)
        lbl_v.pack(pady=(10, 2))
        lbl_t = ctk.CTkLabel(card, text=title, font=ctk.CTkFont(family=self.font_family_bold, size=18), text_color="#334155")
        lbl_t.pack(pady=(0, 10))
        return lbl_v

    def load_data(self):
        # โหลดรายการทั้งหมดแบบไม่กรองก่อน เพื่อให้สลับตัวเลือกวันอาทิตย์/วันหยุดได้ทันทีโดยไม่ต้องโหลด Excel ซ้ำ
        res = analyze_attendance_anomalies(self.main_file, self.col_config, skip_sunday=False, skip_holiday=False)
        if not res.get('success'):
            messagebox.showerror("เกิดข้อผิดพลาด", res.get('error', 'ไม่สามารถวิเคราะห์ข้อมูลได้'))
            self.destroy()
            return

        self.all_raw_anomalies = res.get('anomalies', [])
        self.apply_day_filters()

    def on_day_filter_changed(self):
        self.skip_sunday = bool(self.var_skip_sunday.get())
        self.skip_holiday = bool(self.var_skip_holiday.get())
        if self.on_options_changed:
            try:
                self.on_options_changed(self.skip_sunday, self.skip_holiday)
            except Exception:
                pass
        self.apply_day_filters()

    def apply_day_filters(self):
        filtered_by_day = []
        excl_sun = 0
        excl_hol = 0

        for item in self.all_raw_anomalies:
            is_sun = bool(item.get('is_sunday', False))
            is_hol = bool(item.get('is_holiday', False))
            if (self.skip_sunday and is_sun) or (self.skip_holiday and is_hol):
                if self.skip_sunday and is_sun:
                    excl_sun += 1
                elif self.skip_holiday and is_hol:
                    excl_hol += 1
                continue
            filtered_by_day.append(item)

        self.anomalies_data = filtered_by_day
        self.excluded_sunday_count = excl_sun
        self.excluded_holiday_count = excl_hol
        total_excl = excl_sun + excl_hol

        if hasattr(self, 'lbl_excluded_badge'):
            if total_excl > 0:
                self.lbl_excluded_badge.configure(
                    text=f"คัดกรองวันหยุดออกแล้ว: {total_excl:,} รายการ",
                    fg_color="#dbeafe",
                    text_color="#1e40af"
                )
            else:
                has_any_hol_or_sun = any(a.get('is_sunday') or a.get('is_holiday') for a in self.all_raw_anomalies)
                if not self.skip_sunday and not self.skip_holiday and has_any_hol_or_sun:
                    self.lbl_excluded_badge.configure(
                        text="กำลังแสดงรวมวันหยุดด้วย",
                        fg_color="#fef3c7",
                        text_color="#92400e"
                    )
                else:
                    self.lbl_excluded_badge.configure(
                        text="ไม่พบรายการในวันอาทิตย์/วันหยุด",
                        fg_color="#f1f5f9",
                        text_color="#64748b"
                    )

        total = len(self.anomalies_data)
        missing_punch = sum(1 for a in self.anomalies_data if a.get('category') == 'missing_punch')
        incomplete_hrs = sum(1 for a in self.anomalies_data if a.get('category') == 'incomplete_hours')
        unrecorded = sum(1 for a in self.anomalies_data if a.get('category') == 'unrecorded_absence')

        self.lbl_kpi_total.configure(text=f"{total:,} จุด")
        self.lbl_kpi_punch.configure(text=f"{missing_punch:,} คน")
        self.lbl_kpi_incomplete.configure(text=f"{incomplete_hrs:,} จุด")
        self.lbl_kpi_absent.configure(text=f"{unrecorded:,} จุด")

        # อัปเดตแถบสัดส่วนความสมบูรณ์ของเวลาทำงาน (Visual Attendance Distribution Gauge)
        for c in self.bar_bg.winfo_children():
            try:
                c.destroy()
            except Exception:
                pass
        if total > 0:
            pct_punch = (missing_punch / total) * 100
            pct_inc = (incomplete_hrs / total) * 100
            pct_absent = (unrecorded / total) * 100
            self.lbl_gauge_pct.configure(
                text=f"ลืมสแกน: {missing_punch} ({pct_punch:.1f}%)  |  ไม่ครบ 8 ชม.: {incomplete_hrs} ({pct_inc:.1f}%)  |  ไม่พบสแกน: {unrecorded} ({pct_absent:.1f}%)",
                text_color="#0f172a"
            )
            w_punch = missing_punch / total
            w_inc = incomplete_hrs / total
            w_absent = unrecorded / total
            if w_punch > 0:
                f_p = ctk.CTkFrame(self.bar_bg, fg_color="#dc2626", corner_radius=0, height=14)
                f_p.place(relx=0, rely=0, relwidth=w_punch, relheight=1.0)
            if w_inc > 0:
                f_i = ctk.CTkFrame(self.bar_bg, fg_color="#7c3aed", corner_radius=0, height=14)
                f_i.place(relx=w_punch, rely=0, relwidth=w_inc, relheight=1.0)
            if w_absent > 0:
                f_a = ctk.CTkFrame(self.bar_bg, fg_color="#ea580c", corner_radius=0, height=14)
                f_a.place(relx=w_punch + w_inc, rely=0, relwidth=w_absent, relheight=1.0)
        else:
            self.lbl_gauge_pct.configure(
                text="ข้อมูลเวลาทำงานถูกต้องสมบูรณ์ 100% (ไม่พบจุดผิดปกติในวันทำงาน)",
                text_color="#15803d"
            )
            f_ok = ctk.CTkFrame(self.bar_bg, fg_color="#16a34a", corner_radius=7, height=14)
            f_ok.place(relx=0, rely=0, relwidth=1.0, relheight=1.0)

        # Distinct sheets
        distinct_sheets = len(set(a['sheet'] for a in self.anomalies_data))
        self.lbl_kpi_sheets.configure(text=f"{distinct_sheets} ชีท")

        self.render_list()

    def set_filter(self, filter_name):
        self.active_filter = filter_name
        filter_buttons = {
            "all": self.btn_f_all,
            "missing_punch": self.btn_f_punch,
            "incomplete_hours": self.btn_f_incomplete,
            "unrecorded_absence": self.btn_f_absent,
        }
        for key, btn in filter_buttons.items():
            is_active = (filter_name == key)
            btn.configure(
                fg_color="#1d4ed8" if is_active else "#f1f5f9",
                text_color="#ffffff" if is_active else "#334155"
            )
        self.render_list()

    def on_search_changed(self):
        self.search_query = self.txt_search.get().strip().lower()
        self.render_list()

    def render_list(self):
        for child in self.list_scroll.winfo_children():
            child.destroy()

        filtered = []
        for a in self.anomalies_data:
            if self.active_filter != "all" and a['category'] != self.active_filter:
                continue
            if self.search_query:
                q = self.search_query
                match = (q in a['emp_id'].lower() or q in a['emp_name'].lower() or q in a['sheet'].lower())
                if not match:
                    continue
            filtered.append(a)

        self.lbl_status.configure(text=f"แสดง {len(filtered):,} รายการ จากทั้งหมด {len(self.anomalies_data):,} จุดผิดปกติ")

        if not filtered:
            empty_card = ctk.CTkFrame(self.list_scroll, fg_color="#ffffff", corner_radius=12, border_width=1.5, border_color="#cbd5e1")
            empty_card.pack(fill="x", pady=20, padx=6)
            lbl_empty = ctk.CTkLabel(
                empty_card,
                text="ไม่พบข้อมูลความผิดปกติ หรือข้อมูลการลงเวลาถูกต้องครบถ้วนสมบูรณ์ 100%",
                font=ctk.CTkFont(family=self.font_family_bold, size=20),
                text_color="#16a34a"
            )
            lbl_empty.pack(pady=30)
            return

        for idx, item in enumerate(filtered):
            card = ctk.CTkFrame(self.list_scroll, fg_color="#ffffff", corner_radius=12, border_width=1.5, border_color="#cbd5e1")
            card.pack(fill="x", pady=6, padx=6)

            top_row = ctk.CTkFrame(card, fg_color="transparent")
            top_row.pack(fill="x", padx=16, pady=(12, 6))
            top_row.grid_columnconfigure(0, weight=1)

            lbl_emp = ctk.CTkLabel(
                top_row,
                text=f"[{idx+1:03d}] วันที่ {item['date']} (ชีท {item['sheet']})  |  รหัส: {item['emp_id']}  -  {item['emp_name']}",
                font=ctk.CTkFont(family=self.font_family_bold, size=20),
                text_color="#0f172a"
            )
            lbl_emp.grid(row=0, column=0, sticky="w")

            cat_styles = {
                'missing_punch': ("#fef2f2", "#b91c1c"),
                'incomplete_hours': ("#f5f3ff", "#6d28d9"),
                'unrecorded_absence': ("#fff7ed", "#c2410c"),
            }
            badge_bg, badge_fg = cat_styles.get(item.get('category'), ("#fff7ed", "#c2410c"))
            badge_label = item['category_desc']
            if item.get('is_holiday'):
                badge_label += " (วันหยุดบริษัท)"
                badge_bg, badge_fg = "#fef3c7", "#92400e"
            elif item.get('is_sunday'):
                badge_label += " (วันอาทิตย์)"
                badge_bg, badge_fg = "#fef3c7", "#92400e"
            badge = ctk.CTkLabel(
                top_row,
                text=f"  {badge_label}  ",
                font=ctk.CTkFont(family=self.font_family_bold, size=16),
                fg_color=badge_bg,
                text_color=badge_fg,
                corner_radius=8,
                height=32
            )
            badge.grid(row=0, column=1, sticky="e")

            mid_row = ctk.CTkFrame(card, fg_color="transparent")
            mid_row.pack(fill="x", padx=16, pady=(0, 6))
            lbl_detail = ctk.CTkLabel(
                mid_row,
                text=f"• สแกนดิบในชีท: [{item['scan_raw']}]  |  รายละเอียด: {item['detail']}",
                font=ctk.CTkFont(family=self.font_family, size=18),
                text_color="#334155"
            )
            lbl_detail.pack(anchor="w")

            bot_row = ctk.CTkFrame(card, fg_color="transparent")
            bot_row.pack(fill="x", padx=16, pady=(0, 12))
            lbl_act = ctk.CTkLabel(
                bot_row,
                text=f"• ข้อเสนอแนะ: {item['action_needed']}",
                font=ctk.CTkFont(family=self.font_family_bold, size=18),
                text_color="#0369a1"
            )
            lbl_act.pack(anchor="w")

    def fill_unrecorded_direct(self):
        """กรอกข้อมูลลงในชีท 'ไม่มีแจ้งในระบบ' ของไฟล์ STAFF TIME ทันที"""
        if not self.main_file or not os.path.exists(self.main_file):
            messagebox.showerror("ข้อผิดพลาด", "ไม่พบไฟล์รายงาน STAFF TIME สำหรับดำเนินการ", parent=self)
            return

        excl_total = self.excluded_sunday_count + self.excluded_holiday_count
        if not self.anomalies_data:
            if excl_total > 0:
                confirm_clear = messagebox.askyesno(
                    "อัปเดตชีท 'ไม่มีแจ้งในระบบ'",
                    f"ไม่พบรายการผิดปกติในวันทำงานปกติ (คัดกรองวันอาทิตย์/วันหยุดบริษัทออก {excl_total:,} รายการแล้ว)\n\n"
                    f"ต้องการอัปเดตล้างรายการในชีท 'ไม่มีแจ้งในระบบ' ของไฟล์ {os.path.basename(self.main_file)} ให้เป็นปัจจุบันหรือไม่?",
                    parent=self
                )
                if not confirm_clear:
                    return
            else:
                messagebox.showinfo("ไม่มีข้อมูล", "ไม่พบข้อมูลความผิดปกติ หรือข้อมูลการลงเวลาถูกต้องครบถ้วนสมบูรณ์ 100%", parent=self)
                return
        else:
            excl_note = f"\n(คัดกรองวันอาทิตย์และวันหยุดบริษัทออกแล้ว {excl_total:,} รายการ)" if excl_total > 0 else ""
            confirm = messagebox.askyesno(
                "ยืนยันการกรอกข้อมูล",
                f"ระบบจะกรอกรายชื่อผู้ไม่มีการแจ้งออนไลน์ ({len(self.anomalies_data):,} รายการ) ลงในชีท 'ไม่มีแจ้งในระบบ' ของไฟล์:\n{os.path.basename(self.main_file)}{excl_note}\n\n(หาก 1 คนมีหลายวัน ระบบจัดเรียงชื่อให้อยู่ติดกันตามลำดับวันที่อัตโนมัติ)\n\nต้องการดำเนินการต่อหรือไม่?",
                parent=self
            )
            if not confirm:
                return

        try:
            res = fill_unrecorded_sheet(self.main_file, anomalies=self.anomalies_data, col_config=self.col_config)
            if res.get('success'):
                messagebox.showinfo(
                    "ดำเนินการสำเร็จ",
                    f"กรอกข้อมูลลงชีท 'ไม่มีแจ้งในระบบ' เรียบร้อยแล้ว!\n\n• จำนวนที่บันทึก: {len(self.anomalies_data):,} รายการ\n• บันทึกลงไฟล์: {os.path.basename(self.main_file)}\n• พร้อมให้ฝ่ายบุคคล/ผู้เกี่ยวข้องติดตามผลได้ทันที",
                    parent=self
                )
            else:
                messagebox.showerror("เกิดข้อผิดพลาด", res.get('error', 'ไม่สามารถกรอกข้อมูลได้'), parent=self)
        except PermissionError:
            messagebox.showerror(
                "ไฟล์กำลังถูกเปิดใช้งาน (Permission Denied)",
                f"ไฟล์ {os.path.basename(self.main_file)} กำลังถูกเปิดอยู่ในโปรแกรม Excel\n\nกรุณาปิดโปรแกรม Excel ก่อน แล้วลองกดปุ่มนี้ใหม่อีกครั้ง",
                parent=self
            )
        except Exception as e:
            messagebox.showerror("เกิดข้อผิดพลาด", f"ไม่สามารถบันทึกข้อมูลลงไฟล์ได้: {str(e)}", parent=self)

    def export_to_excel(self):
        if not self.anomalies_data:
            messagebox.showinfo("ไม่มีข้อมูล", "ไม่พบข้อมูลความผิดปกติที่จะส่งออก", parent=self)
            return

        default_name = f"รายชื่อที่ไม่มีการแจ้งออนไลน์_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        save_path = filedialog.asksaveasfilename(
            parent=self,
            title="บันทึกรายงานความผิดปกติเป็นไฟล์ Excel (ฟอร์มบริษัท)",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if not save_path:
            return

        try:
            wb = openpyxl.Workbook()
            populate_unrecorded_sheet_in_workbook(
                wb,
                anomalies=self.anomalies_data,
                filename=os.path.basename(self.main_file or ''),
                create_sheet=True
            )
            # ลบ Sheet เริ่มต้นหากมี sheet 'ไม่มีแจ้งในระบบ' อยู่
            if 'Sheet' in wb.sheetnames and len(wb.sheetnames) > 1 and 'ไม่มีแจ้งในระบบ' in wb.sheetnames:
                del wb['Sheet']

            wb.save(save_path)
            wb.close()
            messagebox.showinfo(
                "ส่งออกสำเร็จ",
                f"สร้างไฟล์รายงานความผิดปกติตามแบบฟอร์มบริษัทเรียบร้อยแล้ว:\n{save_path}\n\n• จัดกลุ่มพนักงานที่มีหลายวันเรียงต่อกันตามลำดับวันที่",
                parent=self
            )
        except Exception as e:
            messagebox.showerror("เกิดข้อผิดพลาด", f"ไม่สามารถบันทึกไฟล์ Excel ได้: {str(e)}", parent=self)


# -------------------------------------------------------------
# หน้าต่างโมดอล: ระบบนำเข้าเวลาสแกนนิ้วอัตโนมัติ (Batch Fingerprint Importer Dialog)
# รองรับการเลือกหลายไฟล์พร้อมกัน (Multi-File) และกรอกทับไฟล์ STAFF TIME เดิมทันที
# -------------------------------------------------------------

class FingerprintImportDialog(ctk.CTkToplevel):
    def __init__(self, parent, main_file=None, col_config=None, icon_path=None, on_success_callback=None):
        super().__init__(parent)
        self.parent = parent
        self.main_file = main_file
        self.col_config = col_config
        self.on_success_callback = on_success_callback
        self.font_family = DEFAULT_UI_FONT
        self.font_family_bold = DEFAULT_UI_FONT_BOLD

        self.title(f"ระบบนำเข้าเวลาสแกนลายนิ้วมืออัตโนมัติ (Batch Fingerprint Importer) - v{APP_VERSION}")
        center_window(self, 1100, 800, parent)
        set_adaptive_minsize(self, 700, 440, parent)

        if icon_path and os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self.selected_files = []
        self.all_records = []
        self.files_summary = []
        self.dates_dict = {}

        self.setup_ui()
        apply_windows_titlebar_theme(self, getattr(parent, 'theme_mode', 'light'))

        # รองรับ Drag and Drop หลายไฟล์ (Native 64-bit Engine)
        self._enable_drag_and_drop()

        bring_dialog_to_front(self, self.parent)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

    def _enable_drag_and_drop(self):
        """เปิดใช้งานระบบ Drag and Drop ลากไฟล์มาวางบนหน้าต่างนำเข้าเวลาสแกนนิ้ว (Native 64-bit Recursive Hook)"""
        try:
            self.update_idletasks()
            def _hook_tree(w):
                if not w:
                    return
                hook_native_drop(w, self.on_files_dropped)
                if hasattr(w, '_canvas') and w._canvas:
                    hook_native_drop(w._canvas, self.on_files_dropped)
                try:
                    for ch in w.winfo_children():
                        _hook_tree(ch)
                except Exception:
                    pass

            _hook_tree(self)
        except Exception as e:
            print("FingerprintImportDialog DnD error:", e)

    def setup_ui(self):
        # 1. Header (Microsoft Fluent 2 Banner — ปักหมุดด้านบนเสมอ)
        header = ctk.CTkFrame(self, fg_color=COLOR_SURFACE, border_width=1, border_color=COLOR_BORDER, corner_radius=0)
        header.pack(side="top", fill="x")

        lbl_t = ctk.CTkLabel(
            header,
            text="📥 ระบบนำเข้าเวลาสแกนลายนิ้วมืออัตโนมัติ (Batch Fingerprint Importer)",
            font=ctk.CTkFont(family=self.font_family_bold, size=24),
            text_color=COLOR_TEXT_PRIMARY
        )
        lbl_t.pack(pady=(10, 2), padx=16)

        lbl_sub = ctk.CTkLabel(
            header,
            text="ดึงเวลาจากไฟล์เครื่องสแกน (.csv / .xlsx / .txt) กรอกลงชีทรายวันอัตโนมัติ พร้อมสำรองไฟล์ต้นฉบับ (Backup) ทุกครั้งก่อนบันทึก",
            font=ctk.CTkFont(family=self.font_family, size=16),
            text_color=COLOR_TEXT_SECONDARY,
            wraplength=960
        )
        lbl_sub.pack(pady=(0, 10), padx=16)

        # 2. Bottom Action Bar (ปักหมุดด้านล่างก่อน main_content เสมอ ป้องกันปุ่มหายเมื่อต่อจอนอกหรือจอโน้ตบุ๊กขนาดเล็ก/DPI 125-150%)
        bot_bar = ctk.CTkFrame(self, fg_color=COLOR_SURFACE, border_width=1, border_color=COLOR_BORDER, corner_radius=0)
        bot_bar.pack(side="bottom", fill="x")

        bot_inner = ctk.CTkFrame(bot_bar, fg_color="transparent")
        bot_inner.pack(fill="x", padx=18, pady=(8, 10))

        self.lbl_status_hint = ctk.CTkLabel(
            bot_inner,
            text="กรุณาเลือกไฟล์สแกนนิ้วเพื่อเริ่มต้นการกรอกข้อมูลอัตโนมัติ (ระบบจะสำรองไฟล์ต้นฉบับให้อัตโนมัติทุกครั้ง)",
            font=ctk.CTkFont(family=self.font_family, size=16),
            text_color="#64748b",
            anchor="w",
            justify="left"
        )
        self.lbl_status_hint.pack(fill="x", pady=(0, 6))

        bot_btns = ctk.CTkFrame(bot_inner, fg_color="transparent")
        bot_btns.pack(fill="x")

        btn_close = ctk.CTkButton(
            bot_btns,
            text="✕ ปิดหน้าต่าง",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            fg_color="#334155",
            hover_color="#1e293b",
            height=46,
            width=140,
            corner_radius=10,
            command=self.destroy
        )
        btn_close.pack(side="right")

        self.btn_execute = ctk.CTkButton(
            bot_btns,
            text="🚀 เริ่มกรอกเวลาลงไฟล์ STAFF TIME (สำรอง + บันทึกอัตโนมัติ)",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            fg_color="#059669",
            hover_color="#047857",
            height=46,
            corner_radius=10,
            state="disabled",
            command=self.execute_import
        )
        self.btn_execute.pack(side="right", padx=(0, 12))

        # 3. Main scrollable area (รองรับทุกความละเอียดหน้าจอและทุก DPI Scaling โดยไม่ดันปุ่มด้านล่างหาย)
        main_content = ctk.CTkScrollableFrame(self, fg_color="transparent")
        main_content.pack(side="top", fill="both", expand=True, padx=14, pady=(8, 6))

        # 2. Target File Section (Bento Card 1)
        target_card = ctk.CTkFrame(main_content, fg_color="#ffffff", corner_radius=12, border_width=1.5, border_color="#cbd5e1")
        target_card.pack(fill="x", pady=(0, 10))
        target_card.grid_columnconfigure(1, weight=1)

        lbl_target_title = ctk.CTkLabel(
            target_card,
            text="🎯 แฟ้มหลัก STAFF TIME ปลายทาง:",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            text_color="#0f172a"
        )
        lbl_target_title.grid(row=0, column=0, padx=(16, 8), pady=12, sticky="w")

        self.lbl_target_path = ctk.CTkLabel(
            target_card,
            text=os.path.basename(self.main_file) if self.main_file else "ยังไม่ได้เลือกไฟล์ STAFF TIME (.xlsx)",
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color="#1d4ed8" if self.main_file else "#b91c1c"
        )
        self.lbl_target_path.grid(row=0, column=1, padx=6, pady=12, sticky="w")

        btn_browse_target = ctk.CTkButton(
            target_card,
            text="📂 เปลี่ยนไฟล์หลัก",
            font=ctk.CTkFont(family=self.font_family_bold, size=16),
            fg_color="#e2e8f0",
            hover_color="#cbd5e1",
            text_color="#334155",
            width=140,
            height=40,
            corner_radius=8,
            command=self.browse_target_file
        )
        btn_browse_target.grid(row=0, column=2, padx=(6, 16), pady=12, sticky="e")

        # 3. Source Fingerprint Multi-File Drop Area (Bento Card 2)
        source_card = ctk.CTkFrame(main_content, fg_color="#ffffff", corner_radius=14, border_width=1.5, border_color="#93c5fd")
        source_card.pack(fill="x", pady=(0, 10))
        self.source_card = source_card

        drop_box = ctk.CTkFrame(source_card, fg_color="#eff6ff", corner_radius=12, border_width=2, border_color="#bfdbfe", cursor="hand2")
        drop_box.pack(fill="x", padx=14, pady=12)
        self.drop_box = drop_box

        lbl_drop_ico = ctk.CTkLabel(drop_box, text="📁", font=ctk.CTkFont(size=36), cursor="hand2")
        lbl_drop_ico.pack(pady=(12, 2))

        lbl_drop_inst = ctk.CTkLabel(
            drop_box,
            text="ลากไฟล์สแกนนิ้ว (.csv / .xlsx / .xls / .txt) มาวางที่นี่ หรือคลิกเพื่อเลือกไฟล์",
            font=ctk.CTkFont(family=self.font_family_bold, size=20, weight="bold"),
            text_color="#1e40af",
            cursor="hand2"
        )
        lbl_drop_inst.pack(pady=(0, 4))

        lbl_drop_sub = ctk.CTkLabel(
            drop_box,
            text="• สามารถเลือกหรือลากไฟล์พร้อมกันได้หลายไฟล์ในครั้งเดียว (เช่น งวด 7 วัน เลือกพร้อมกัน 7 ไฟล์ได้ทันที)\n• รองรับไฟล์ที่ส่งออกจากเครื่องสแกนนิ้วทุกยี่ห้อ (AC-No, Name, Date, Time)",
            font=ctk.CTkFont(family=self.font_family, size=16),
            text_color="#475569",
            cursor="hand2"
        )
        lbl_drop_sub.pack(pady=(0, 10))

        # ผูกคลิกทุกส่วนของ Dropzone เพื่อเปิดเบราว์เซอร์เลือกไฟล์
        for _w in (drop_box, lbl_drop_ico, lbl_drop_inst, lbl_drop_sub):
            _w.bind("<Button-1>", lambda e: self.browse_scan_files())

        def _fp_dz_enter(e):
            drop_box.configure(border_color="#2563eb", fg_color="#dbeafe")
        def _fp_dz_leave(e):
            drop_box.configure(border_color="#bfdbfe", fg_color="#eff6ff")
        drop_box.bind("<Enter>", _fp_dz_enter)
        drop_box.bind("<Leave>", _fp_dz_leave)

        btn_row = ctk.CTkFrame(drop_box, fg_color="transparent")
        btn_row.pack(pady=(0, 14))

        btn_select_files = ctk.CTkButton(
            btn_row,
            text="📂 เลือกไฟล์สแกนนิ้ว (เลือกได้หลายไฟล์พร้อมกัน)",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            fg_color="#1d4ed8",
            hover_color="#1e40af",
            height=46,
            corner_radius=8,
            command=self.browse_scan_files
        )
        btn_select_files.pack(side="left", padx=6)

        btn_clear_files = ctk.CTkButton(
            btn_row,
            text="✕ ล้างรายการไฟล์",
            font=ctk.CTkFont(family=self.font_family_bold, size=17),
            fg_color="#e2e8f0",
            hover_color="#cbd5e1",
            text_color="#475569",
            height=46,
            corner_radius=8,
            command=self.clear_scan_files
        )
        btn_clear_files.pack(side="left", padx=6)

        # 4. Bento KPI Summary Bar
        self.kpi_frame = ctk.CTkFrame(main_content, fg_color="transparent")
        self.kpi_frame.pack(fill="x", pady=(0, 8))
        for col_i in range(4):
            self.kpi_frame.grid_columnconfigure(col_i, weight=1)

        self.lbl_kpi_files = self._create_kpi_card(self.kpi_frame, 0, "จำนวนไฟล์ที่เลือก", "0 ไฟล์", "#0f172a", "#f1f5f9")
        self.lbl_kpi_dates = self._create_kpi_card(self.kpi_frame, 1, "จำนวนวันที่ตรวจพบ", "0 วัน", "#0369a1", "#e0f2fe")
        self.lbl_kpi_emps = self._create_kpi_card(self.kpi_frame, 2, "พนักงานทั้งหมด", "0 คน", "#7c3aed", "#f3e8ff")
        self.lbl_kpi_scans = self._create_kpi_card(self.kpi_frame, 3, "เวลาสแกนที่จะกรอก", "0 รายการ", "#15803d", "#dcfce7")

        # 5. Breakdown & Match Preview Container
        lbl_preview_title = ctk.CTkLabel(
            main_content,
            text="📋 รายละเอียดไฟล์และการจับคู่ชีทรายวัน (Sheet Matching Preview):",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            text_color="#334155"
        )
        lbl_preview_title.pack(anchor="w", pady=(4, 4))

        self.scroll_preview = ctk.CTkScrollableFrame(main_content, fg_color="#f8fafc", corner_radius=12, border_width=1, border_color="#cbd5e1", height=220)
        self.scroll_preview.pack(fill="both", expand=True, pady=(0, 6))
        self.scroll_preview.grid_columnconfigure(0, weight=1)

        self.render_empty_state()

        add_tooltip(btn_select_files, "กดเลือกไฟล์สแกนนิ้ว (.csv, .xlsx, .txt) โดยสามารถกด Ctrl หรือ Shift เพื่อเลือกหลายไฟล์พร้อมกัน")
        add_tooltip(self.btn_execute, "สำรองไฟล์ต้นฉบับลงโฟลเดอร์ Backup_STAFF_TIME แล้วบันทึกเวลาสแกนดิบทั้งหมดลงช่อง E ของชีทรายวัน")
        add_tooltip(btn_browse_target, "เลือกแฟ้มหลัก STAFF TIME (.xlsx/.xlsm) ที่ต้องการนำเวลาเข้าไปบันทึก")
        add_tooltip(btn_clear_files, "ล้างรายการไฟล์สแกนนิ้วทั้งหมดที่เลือกไว้")
        add_tooltip(btn_close, "ปิดหน้าต่างนำเข้าเวลาสแกนนิ้ว")

    def _create_kpi_card(self, parent, col, title, initial_val, text_col, bg_col):
        card = ctk.CTkFrame(parent, fg_color=bg_col, corner_radius=14, border_width=1.5, border_color="#cbd5e1")
        card.grid(row=0, column=col, padx=6, pady=4, sticky="nsew")
        lbl_v = ctk.CTkLabel(card, text=initial_val, font=ctk.CTkFont(family=self.font_family_bold, size=36), text_color=text_col)
        lbl_v.pack(pady=(10, 2))
        lbl_t = ctk.CTkLabel(card, text=title, font=ctk.CTkFont(family=self.font_family_bold, size=18), text_color="#334155")
        lbl_t.pack(pady=(0, 10))
        return lbl_v

    def render_empty_state(self):
        for w in self.scroll_preview.winfo_children():
            w.destroy()
        empty_box = ctk.CTkFrame(self.scroll_preview, fg_color="#ffffff", corner_radius=10, border_width=1, border_color="#e2e8f0")
        empty_box.pack(fill="x", padx=10, pady=20)
        lbl = ctk.CTkLabel(
            empty_box,
            text="ยังไม่มีไฟล์สแกนนิ้วในรายการ\nกรุณากดปุ่ม 'เลือกไฟล์สแกนนิ้ว' หรือลากไฟล์มาวางในกรอบด้านบน",
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color="#94a3b8",
            justify="center"
        )
        lbl.pack(pady=30)

    def browse_target_file(self):
        f = filedialog.askopenfilename(
            parent=self,
            title="เลือกไฟล์หลัก STAFF TIME (.xlsx, .xlsm)",
            filetypes=[("Excel Files (*.xlsx;*.xlsm)", "*.xlsx;*.xlsm"), ("All Files (*.*)", "*.*")]
        )
        if f:
            self.main_file = f
            self.lbl_target_path.configure(text=os.path.basename(f), text_color="#1d4ed8")
            if self.selected_files:
                self.process_selected_files()

    def on_files_dropped(self, files):
        if not files:
            return
        # Flash drop_box border green on drop
        if hasattr(self, 'drop_box') and self.drop_box:
            try:
                self.drop_box.configure(border_color="#10b981", border_width=3)
                self.after(400, lambda: self.drop_box.configure(border_color="#bfdbfe", border_width=2) if self.drop_box.winfo_exists() else None)
            except Exception:
                pass
        # ป้องกันโปรแกรมเด้ง: ส่งต่อการประมวลผลผ่าน event loop เพื่อคืนการควบคุมให้ Windows WNDPROC ก่อน
        self.after(20, lambda p=list(files): self._handle_dropped_files_safe(p))

    def _handle_dropped_files_safe(self, files):
        try:
            valid_files = []
            for f in files:
                if isinstance(f, bytes):
                    for enc in ['utf-8', 'mbcs', 'cp874', 'tis-620']:
                        try:
                            f = f.decode(enc)
                            break
                        except UnicodeDecodeError:
                            continue
                    if isinstance(f, bytes):
                        f = f.decode('utf-8', errors='ignore')
                path_str = os.path.normpath(str(f).strip().strip('"').strip("'"))
                if os.path.isdir(path_str):
                    for root_dir, _, filenames in os.walk(path_str):
                        for fname in filenames:
                            if fname.lower().endswith(('.csv', '.xlsx', '.xls', '.txt')) and not fname.startswith('~$'):
                                valid_files.append(os.path.join(root_dir, fname))
                elif os.path.isfile(path_str) and path_str.lower().endswith(('.csv', '.xlsx', '.xls', '.txt')):
                    valid_files.append(path_str)
            if valid_files:
                self.add_files(valid_files)
        except Exception as e:
            print("Drop files error in FingerprintImportDialog:", e)

    def browse_scan_files(self):
        files = filedialog.askopenfilenames(
            parent=self,
            title="เลือกไฟล์สแกนลายนิ้วมือ (เลือกได้หลายไฟล์พร้อมกัน)",
            filetypes=[
                ("Fingerprint Scans (*.csv, *.xlsx, *.xls, *.txt)", "*.csv;*.xlsx;*.xls;*.txt"),
                ("CSV Files (*.csv)", "*.csv"),
                ("Excel Files (*.xlsx;*.xls)", "*.xlsx;*.xls"),
                ("Text Files (*.txt)", "*.txt"),
                ("All Files (*.*)", "*.*")
            ]
        )
        if files:
            self.add_files(list(files))

    def add_files(self, new_files):
        for f in new_files:
            if f not in self.selected_files:
                self.selected_files.append(f)
        self.process_selected_files()

    def clear_scan_files(self):
        self.selected_files = []
        self.all_records = []
        self.files_summary = []
        self.dates_dict = {}
        self.lbl_kpi_files.configure(text="0 ไฟล์")
        self.lbl_kpi_dates.configure(text="0 วัน")
        self.lbl_kpi_emps.configure(text="0 คน")
        self.lbl_kpi_scans.configure(text="0 รายการ")
        self.lbl_status_hint.configure(text="กรุณาเลือกไฟล์สแกนนิ้วเพื่อเริ่มต้นการกรอกข้อมูลอัตโนมัติ", text_color="#64748b")
        self.btn_execute.configure(state="disabled")
        self.render_empty_state()

    def process_selected_files(self):
        if not self.selected_files:
            self.clear_scan_files()
            return

        all_records, files_summary, dates_dict = parse_multiple_fingerprint_files(self.selected_files)
        self.all_records = all_records
        self.files_summary = files_summary
        self.dates_dict = dates_dict

        unique_emps = set(r['ac_no'] for r in all_records if r.get('ac_no'))
        scans_count = sum(1 for r in all_records if r.get('time'))

        self.lbl_kpi_files.configure(text=f"{len(self.selected_files):,} ไฟล์")
        self.lbl_kpi_dates.configure(text=f"{len(dates_dict):,} วัน")
        self.lbl_kpi_emps.configure(text=f"{len(unique_emps):,} คน")
        self.lbl_kpi_scans.configure(text=f"{scans_count:,} รายการ")

        # Map with STAFF TIME sheets
        sheet_map = {}
        if self.main_file and os.path.exists(self.main_file):
            try:
                wb = openpyxl.load_workbook(self.main_file, read_only=True)
                sheet_map = map_workbook_sheets(wb)
                wb.close()
            except Exception:
                pass

        # Render Breakdown
        for w in self.scroll_preview.winfo_children():
            w.destroy()

        if not dates_dict:
            self.render_empty_state()
            self.lbl_status_hint.configure(text="⚠️ ไม่พบข้อมูลวันที่และเวลาสแกนในไฟล์ที่เลือก", text_color="#b91c1c")
            self.btn_execute.configure(state="disabled")
            return

        sorted_dates = sorted(dates_dict.keys())
        all_sheets_found = True

        for idx, dt in enumerate(sorted_dates, 1):
            d_recs = dates_dict[dt]
            d_scans = sum(1 for r in d_recs if r.get('time'))
            target_sheet = sheet_map.get(dt)
            is_matched = bool(target_sheet)
            if not is_matched:
                all_sheets_found = False

            card = ctk.CTkFrame(self.scroll_preview, fg_color="#ffffff", corner_radius=10, border_width=1.5, border_color="#86efac" if is_matched else "#fca5a5")
            card.pack(fill="x", pady=4, padx=4)
            card.grid_columnconfigure(0, weight=1)

            top_row = ctk.CTkFrame(card, fg_color="transparent")
            top_row.pack(fill="x", padx=14, pady=(10, 4))
            top_row.grid_columnconfigure(0, weight=1)

            dt_str = dt.strftime('%d/%m/%Y')
            lbl_d = ctk.CTkLabel(
                top_row,
                text=f"[{idx:02d}] วันที่: {dt_str}   |   รวม {len(d_recs):,} คน (มีเวลาสแกน {d_scans:,} คน)",
                font=ctk.CTkFont(family=self.font_family_bold, size=18),
                text_color="#0f172a"
            )
            lbl_d.grid(row=0, column=0, sticky="w")

            badge = ctk.CTkLabel(
                top_row,
                text=f" ✅ พบชีท '{target_sheet}' ตรงกัน " if is_matched else " ⚠️ ไม่พบชีทในไฟล์ STAFF TIME ",
                font=ctk.CTkFont(family=self.font_family_bold, size=15),
                fg_color="#dcfce7" if is_matched else "#fee2e2",
                text_color="#15803d" if is_matched else "#b91c1c",
                corner_radius=6,
                height=30
            )
            badge.grid(row=0, column=1, sticky="e")

            mid_row = ctk.CTkFrame(card, fg_color="transparent")
            mid_row.pack(fill="x", padx=14, pady=(0, 8))

            src_files = list(set(r.get('source_file', '') for r in d_recs))
            lbl_sources = ctk.CTkLabel(
                mid_row,
                text=f"• แหล่งข้อมูล: {', '.join(src_files)}",
                font=ctk.CTkFont(family=self.font_family, size=16),
                text_color="#64748b"
            )
            lbl_sources.pack(anchor="w")

        if self.main_file and os.path.exists(self.main_file):
            if all_sheets_found:
                self.lbl_status_hint.configure(text=f"พร้อมดำเนินการ! ตรวจพบชีทตรงกันครบทั้ง {len(sorted_dates)} วัน", text_color="#15803d")
            else:
                self.lbl_status_hint.configure(text=f"พร้อมดำเนินการบางส่วน (บางวันไม่พบชีทตรงกันในไฟล์ STAFF TIME)", text_color="#b45309")
            self.btn_execute.configure(state="normal")
        else:
            self.lbl_status_hint.configure(text="กรุณาเลือกไฟล์ STAFF TIME (.xlsx) ปลายทางก่อนเริ่มกรอกข้อมูล", text_color="#b91c1c")
            self.btn_execute.configure(state="disabled")

    def execute_import(self):
        if not self.main_file or not os.path.exists(self.main_file):
            messagebox.showerror("ข้อผิดพลาด", "ไม่พบไฟล์ STAFF TIME ปลายทางสำหรับกรอกข้อมูล", parent=self)
            return

        if not self.all_records:
            messagebox.showinfo("ไม่มีข้อมูล", "ไม่พบข้อมูลเวลาสแกนนิ้วที่จะดำเนินการ", parent=self)
            return

        scans_count = sum(1 for r in self.all_records if r.get('time'))
        confirm = messagebox.askyesno(
            "ยืนยันการกรอกเวลาสแกนนิ้ว (สำรองอัตโนมัติก่อนบันทึก)",
            f"ระบบจะนำเวลาสแกนนิ้วจำนวน {scans_count:,} รายการ (จาก {len(self.selected_files)} ไฟล์ รวม {len(self.dates_dict)} วัน)\n"
            f"ไปกรอกลงในช่อง E ของชีทรายวัน:\n\n"
            f"📁 {os.path.basename(self.main_file)}\n"
            f"💾 ระบบจะสำรองไฟล์ต้นฉบับไว้ในโฟลเดอร์ Backup_STAFF_TIME และตรวจความสมบูรณ์ไฟล์ก่อนบันทึกทับ\n\n"
            f"ต้องการเริ่มดำเนินการทันทีหรือไม่?",
            parent=self
        )
        if not confirm:
            return

        self.btn_execute.configure(state="disabled", text="⏳ กำลังสำรองและกรอกข้อมูลลง Excel...")
        self.update_idletasks()

        res = inject_fingerprint_scans_to_workbook(self.main_file, self.all_records, self.col_config)

        self.btn_execute.configure(state="normal", text="🚀 เริ่มกรอกเวลาลงไฟล์ STAFF TIME (สำรอง + บันทึกอัตโนมัติ)")

        if res.get('success'):
            bak_info = f"\n• สำรองต้นฉบับไว้ที่: Backup_STAFF_TIME\\{os.path.basename(res['backup_file'])}" if res.get('backup_file') else ""
            msg = (
                f"🎉 บันทึกเวลาสแกนนิ้วลงไฟล์ STAFF TIME เรียบร้อยแล้ว!\n\n"
                f"• จำนวนรายการที่อัปเดต: {res['updated_count']:,} รายการ\n"
                f"• จำนวนชีทที่อัปเดต: {res['sheets_updated']:,} ชีท\n"
                f"• วันที่ครอบคลุม: {res['dates_processed']:,} วัน\n"
                f"• บันทึกลงไฟล์: {os.path.basename(self.main_file)}{bak_info}\n\n"
                f"ระบบพร้อมให้ท่านทำการ Pre-Check หรือเริ่มประมวลผลต่อได้ทันทีครับ"
            )
            messagebox.showinfo("ดำเนินการสำเร็จ", msg, parent=self)

            if self.on_success_callback:
                try:
                    self.on_success_callback(res)
                except Exception:
                    pass

            self.destroy()
        else:
            messagebox.showerror("เกิดข้อผิดพลาด", res.get('error', 'ไม่สามารถบันทึกข้อมูลได้'), parent=self)

# -------------------------------------------------------------
# ระบบอัปเดตโปรแกรมอัตโนมัติผ่าน Google Drive (Auto-Updater)
# -------------------------------------------------------------

class UpdateDialog(ctk.CTkToplevel):
    def __init__(self, parent, current_version=APP_VERSION, gdrive_source=DEFAULT_GDRIVE_SOURCE,
                 github_repo=DEFAULT_GITHUB_REPO, update_channel="auto", icon_path=None, on_source_save=None):
        super().__init__(parent)
        self.parent = parent
        self.current_version = current_version
        self.gdrive_source = gdrive_source or DEFAULT_GDRIVE_SOURCE
        self.github_repo = github_repo or DEFAULT_GITHUB_REPO
        self.update_channel = (update_channel or "auto").lower()
        self.icon_path = icon_path
        self.on_source_save = on_source_save
        self.font_family = DEFAULT_UI_FONT
        self.font_family_bold = DEFAULT_UI_FONT_BOLD

        self.release_data = None
        self.is_downloading = False
        self.is_cancelled = False

        self.title("ระบบตรวจสอบและอัปเดตโปรแกรม (GitHub + Google Drive Auto-Updater)")
        center_window(self, 800, 770, parent)
        set_adaptive_minsize(self, 680, 520, parent)

        if icon_path and os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self.setup_ui()
        apply_windows_titlebar_theme(self, getattr(parent, 'theme_mode', 'light'))
        bring_dialog_to_front(self, self.parent)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        # เริ่มตรวจสอบเวอร์ชันอัตโนมัติเมื่อเปิดหน้าต่าง
        self.after(300, self.start_check_update)

    def _on_close(self):
        self.is_cancelled = True
        self.destroy()

    def _safe_after(self, fn):
        try:
            if self.winfo_exists():
                self.after(0, fn)
        except Exception:
            pass

    def setup_ui(self):
        # แถบหัวเรื่อง
        header = ctk.CTkFrame(self, fg_color=COLOR_SURFACE, border_width=1, border_color=COLOR_BORDER, corner_radius=0, height=80)
        header.pack(fill="x")

        lbl_t = ctk.CTkLabel(
            header,
            text="ระบบอัปเดตโปรแกรมอัตโนมัติ 2 ช่องทาง (GitHub + Google Drive)",
            font=ctk.CTkFont(family=self.font_family, size=20, weight="bold"),
            text_color=COLOR_TEXT_PRIMARY
        )
        lbl_t.pack(pady=(12, 2))

        lbl_sub = ctk.CTkLabel(
            header,
            text="รองรับทั้ง GitHub Releases และ Google Drive พร้อมสลับช่องทางสำรองอัตโนมัติหากอีกฝั่งเข้าไม่ได้",
            font=ctk.CTkFont(family=self.font_family, size=13),
            text_color=COLOR_TEXT_SECONDARY
        )
        lbl_sub.pack(pady=(0, 12))

        scroll = ctk.CTkScrollableFrame(self, fg_color="#f8fafc")
        scroll.pack(fill="both", expand=True, padx=16, pady=10)

        # -------------------------------------------------------------
        # CARD 1: ข้อมูลเวอร์ชันและแหล่งอัปเดต (GitHub + Google Drive)
        # -------------------------------------------------------------
        c1 = ctk.CTkFrame(scroll, fg_color="#ffffff", corner_radius=10, border_width=1, border_color="#cbd5e1")
        c1.pack(fill="x", pady=(0, 12))

        lbl_c1_t = ctk.CTkLabel(
            c1,
            text="ข้อมูลเวอร์ชันและช่องทางดาวน์โหลด (Update Channels)",
            font=ctk.CTkFont(family=self.font_family, size=15, weight="bold"),
            text_color="#1e293b"
        )
        lbl_c1_t.pack(anchor="w", padx=16, pady=(12, 6))

        # แถวเวอร์ชันปัจจุบัน + ตัวเลือกช่องทางอัปเดต
        row_ver = ctk.CTkFrame(c1, fg_color="transparent")
        row_ver.pack(fill="x", padx=16, pady=4)
        lbl_v1 = ctk.CTkLabel(row_ver, text="เวอร์ชันปัจจุบันในเครื่อง:", font=ctk.CTkFont(family=self.font_family, size=16), text_color="#475569")
        lbl_v1.pack(side="left")
        badge_v1 = ctk.CTkLabel(
            row_ver,
            text=f" v{self.current_version} ",
            font=ctk.CTkFont(family=self.font_family_bold, size=16),
            fg_color="#e2e8f0",
            text_color="#0f172a",
            corner_radius=6
        )
        badge_v1.pack(side="left", padx=8)

        self._channel_disp_map = {
            "🔄 อัตโนมัติ (ทั้ง 2 ทาง)": "auto",
            "🐙 GitHub": "github",
            "☁️ Google Drive": "gdrive",
        }
        self._channel_code_map = {v: k for k, v in self._channel_disp_map.items()}
        self.channel_seg = ctk.CTkSegmentedButton(
            row_ver,
            values=list(self._channel_disp_map.keys()),
            font=ctk.CTkFont(family=self.font_family_bold, size=15),
            height=38,
            command=self._on_channel_changed
        )
        self.channel_seg.set(self._channel_code_map.get(self.update_channel, "🔄 อัตโนมัติ (ทั้ง 2 ทาง)"))
        self.channel_seg.pack(side="right")

        # แถว GitHub Repository
        row_gh = ctk.CTkFrame(c1, fg_color="transparent")
        row_gh.pack(fill="x", padx=16, pady=(6, 4))
        lbl_gh = ctk.CTkLabel(row_gh, text="GitHub Repo:", width=116, anchor="w", font=ctk.CTkFont(family=self.font_family_bold, size=16), text_color="#334155")
        lbl_gh.pack(side="left")
        self.txt_github = ctk.CTkEntry(
            row_gh,
            height=38,
            fg_color="#f8fafc",
            text_color="#0f172a",
            border_color="#cbd5e1",
            placeholder_text="เช่น OHM282/LeaveAutomation-CNT หรือลิงก์ GitHub...",
            font=ctk.CTkFont(family=self.font_family, size=16)
        )
        self.txt_github.insert(0, self.github_repo)
        self.txt_github.pack(side="left", fill="x", expand=True, padx=8)

        # แถว Google Drive URL / Folder ID
        row_repo = ctk.CTkFrame(c1, fg_color="transparent")
        row_repo.pack(fill="x", padx=16, pady=4)
        lbl_rp = ctk.CTkLabel(row_repo, text="Google Drive:", width=116, anchor="w", font=ctk.CTkFont(family=self.font_family_bold, size=16), text_color="#334155")
        lbl_rp.pack(side="left")
        self.txt_source = ctk.CTkEntry(
            row_repo,
            height=38,
            fg_color="#f8fafc",
            text_color="#0f172a",
            border_color="#cbd5e1",
            placeholder_text="วางลิงก์โฟลเดอร์ หรือลิงก์ไฟล์ Google Drive ที่เปิดแชร์สาธารณะ...",
            font=ctk.CTkFont(family=self.font_family, size=16)
        )
        self.txt_source.insert(0, self.gdrive_source)
        self.txt_source.pack(side="left", fill="x", expand=True, padx=8)

        btn_save_rp = ctk.CTkButton(
            row_repo,
            text="บันทึกและตรวจสอบ",
            font=ctk.CTkFont(family=self.font_family_bold, size=15),
            fg_color="#0284c7",
            hover_color="#0369a1",
            text_color="#ffffff",
            width=160,
            height=38,
            corner_radius=8,
            command=self.on_save_source_clicked
        )
        btn_save_rp.pack(side="left")

        # แถวแสดงสถานะการตรวจสอบ
        row_st = ctk.CTkFrame(c1, fg_color="#f1f5f9", corner_radius=8)
        row_st.pack(fill="x", padx=16, pady=(6, 12))
        self.lbl_status = ctk.CTkLabel(
            row_st,
            text="⏳ กำลังเตรียมตรวจสอบเวอร์ชันล่าสุด...",
            font=ctk.CTkFont(family=self.font_family_bold, size=16),
            text_color="#0284c7",
            wraplength=650,
            justify="left"
        )
        self.lbl_status.pack(anchor="w", padx=12, pady=10)

        # -------------------------------------------------------------
        # CARD 2: ข้อมูลการอัปเดตและบันทึกการเปลี่ยนแปลง (Changelog)
        # -------------------------------------------------------------
        c2 = ctk.CTkFrame(scroll, fg_color="#ffffff", corner_radius=10, border_width=1, border_color="#cbd5e1")
        c2.pack(fill="x", pady=(0, 12))

        lbl_c2_t = ctk.CTkLabel(
            c2,
            text="รายละเอียดเวอร์ชันล่าสุดและบันทึกการเปลี่ยนแปลง (What's New)",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            text_color="#1e293b"
        )
        lbl_c2_t.pack(anchor="w", padx=16, pady=(12, 4))

        self.lbl_release_title = ctk.CTkLabel(
            c2,
            text="ชื่อเวอร์ชัน: -",
            font=ctk.CTkFont(family=self.font_family_bold, size=17),
            text_color="#0f172a"
        )
        self.lbl_release_title.pack(anchor="w", padx=16, pady=2)

        self.lbl_release_meta = ctk.CTkLabel(
            c2,
            text="วันที่เผยแพร่: -  |  ขนาดไฟล์: -",
            font=ctk.CTkFont(family=self.font_family, size=15),
            text_color="#475569"
        )
        self.lbl_release_meta.pack(anchor="w", padx=16, pady=(0, 6))

        lbl_ch_title = ctk.CTkLabel(c2, text="บันทึกการเปลี่ยนแปลง (Release Notes):", font=ctk.CTkFont(family=self.font_family_bold, size=15), text_color="#334155")
        lbl_ch_title.pack(anchor="w", padx=16, pady=(4, 2))

        self.txt_changelog = ctk.CTkTextbox(
            c2,
            height=135,
            font=ctk.CTkFont(family=self.font_family, size=16),
            wrap="word",
            border_width=1,
            border_color="#cbd5e1",
            fg_color="#f8fafc",
            text_color="#0f172a"
        )
        self.txt_changelog.pack(fill="x", padx=16, pady=(0, 12))

        # -------------------------------------------------------------
        # CARD 3: ความคืบหน้าการดาวน์โหลดและติดตั้ง
        # -------------------------------------------------------------
        c3 = ctk.CTkFrame(scroll, fg_color="#ffffff", corner_radius=10, border_width=1, border_color="#cbd5e1")
        c3.pack(fill="x", pady=(0, 12))

        lbl_c3_t = ctk.CTkLabel(
            c3,
            text="ความคืบหน้าการดาวน์โหลดและติดตั้ง (Progress)",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            text_color="#1e293b"
        )
        lbl_c3_t.pack(anchor="w", padx=16, pady=(12, 6))

        self.prog_bar = ctk.CTkProgressBar(c3, height=16, corner_radius=8, progress_color="#16a34a")
        self.prog_bar.pack(fill="x", padx=16, pady=4)
        self.prog_bar.set(0.0)

        self.lbl_progress = ctk.CTkLabel(
            c3,
            text="พร้อมดาวน์โหลด",
            font=ctk.CTkFont(family=self.font_family, size=16),
            text_color="#475569"
        )
        self.lbl_progress.pack(anchor="w", padx=16, pady=(2, 12))

        # -------------------------------------------------------------
        # แถบปุ่มกดด้านล่าง (Action Buttons)
        # -------------------------------------------------------------
        bar_bottom = ctk.CTkFrame(self, fg_color="#ffffff", height=65, border_width=1, border_color="#e2e8f0")
        bar_bottom.pack(fill="x", side="bottom")

        btn_box = ctk.CTkFrame(bar_bottom, fg_color="transparent")
        btn_box.pack(side="right", padx=16, pady=12)

        self.btn_download = ctk.CTkButton(
            btn_box,
            text="⚡ อัปเดตทันที (ดาวน์โหลด & ติดตั้ง)",
            font=ctk.CTkFont(family=self.font_family, size=14, weight="bold"),
            fg_color="#16a34a",
            hover_color="#15803d",
            text_color="#ffffff",
            height=42,
            corner_radius=8,
            state="disabled",
            command=self.start_download_and_install
        )
        self.btn_download.pack(side="left", padx=6)

        self.btn_local = ctk.CTkButton(
            btn_box,
            text="📁 ติดตั้งจากไฟล์ในเครื่อง...",
            font=ctk.CTkFont(family=self.font_family, size=13),
            fg_color="#f1f5f9",
            hover_color="#e2e8f0",
            text_color="#0f172a",
            border_width=1,
            border_color="#cbd5e1",
            height=42,
            corner_radius=8,
            command=self.choose_local_update_file
        )
        self.btn_local.pack(side="left", padx=6)

        self.btn_check = ctk.CTkButton(
            btn_box,
            text="ตรวจสอบอีกครั้ง",
            font=ctk.CTkFont(family=self.font_family, size=13, weight="bold"),
            fg_color="#0284c7",
            hover_color="#0369a1",
            text_color="#ffffff",
            height=42,
            corner_radius=8,
            command=self.start_check_update
        )
        self.btn_check.pack(side="left", padx=6)

        self.btn_close = ctk.CTkButton(
            btn_box,
            text="ปิดหน้าต่าง",
            font=ctk.CTkFont(family=self.font_family, size=13),
            fg_color="#64748b",
            hover_color="#475569",
            text_color="#ffffff",
            height=42,
            corner_radius=8,
            command=self._on_close
        )
        self.btn_close.pack(side="left", padx=6)

    def _on_channel_changed(self, disp_val):
        self.update_channel = self._channel_disp_map.get(disp_val, "auto")
        if self.on_source_save:
            self.on_source_save(
                self.txt_source.get().strip() or self.gdrive_source,
                github_repo=self.txt_github.get().strip() or self.github_repo,
                update_channel=self.update_channel
            )
        self.start_check_update()

    def on_save_source_clicked(self):
        new_src = self.txt_source.get().strip()
        new_gh = self.txt_github.get().strip()
        if new_src and parse_gdrive_source(new_src)['kind'] == 'invalid':
            messagebox.showwarning(
                "แจ้งเตือน",
                "กรุณาระบุลิงก์หรือ ID ของ Google Drive ให้ถูกต้อง\n"
                "เช่น https://drive.google.com/drive/folders/1EmeLDa8UQrkTeTBcy9X4FwE6IvhcSwq8"
            )
            return
        if new_gh and not parse_github_repo(new_gh):
            messagebox.showwarning(
                "แจ้งเตือน",
                "กรุณาระบุชื่อ GitHub Repository ในรูปแบบ 'owner/repo'\n"
                "เช่น OHM282/LeaveAutomation-CNT"
            )
            return
        self.gdrive_source = new_src or DEFAULT_GDRIVE_SOURCE
        self.github_repo = parse_github_repo(new_gh) or DEFAULT_GITHUB_REPO
        if self.on_source_save:
            self.on_source_save(self.gdrive_source, github_repo=self.github_repo, update_channel=self.update_channel)
        self.start_check_update()

    def start_check_update(self):
        src = self.txt_source.get().strip() or self.gdrive_source
        gh_repo = self.txt_github.get().strip() or self.github_repo
        ch = self.update_channel
        ch_desc = "ทั้ง GitHub และ Google Drive" if ch == "auto" else ("GitHub" if ch == "github" else "Google Drive")
        self.lbl_status.configure(text=f"⏳ กำลังตรวจสอบเวอร์ชันล่าสุดจาก {ch_desc}...", text_color="#0284c7")
        self.btn_download.configure(state="disabled")
        self.btn_check.configure(state="disabled")
        self.txt_changelog.configure(state="normal")
        self.txt_changelog.delete("1.0", "end")
        self.txt_changelog.insert("1.0", f"กำลังดึงข้อมูลอัปเดตจาก {ch_desc}...")
        self.txt_changelog.configure(state="disabled")

        def _worker():
            res = check_dual_source_update(
                self.current_version,
                github_repo=gh_repo,
                gdrive_source=src,
                preferred_channel=ch
            )
            self._safe_after(lambda: self._on_check_completed(res))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_check_completed(self, res):
        self.btn_check.configure(state="normal")
        if not res.get("success"):
            err = res.get("error_msg", "ไม่สามารถตรวจสอบการอัปเดตได้")
            err_code = res.get("error_code", "")
            self.lbl_status.configure(text=f"⚠️ {err}", text_color="#ef4444")
            self.lbl_release_title.configure(text="ชื่อเวอร์ชัน: -")
            self.lbl_release_meta.configure(text="วันที่เผยแพร่: -  |  ขนาดไฟล์: -")
            self.txt_changelog.configure(state="normal")
            self.txt_changelog.delete("1.0", "end")
            if err_code == "unauthorized":
                guide = (
                    f"ไม่สามารถเข้าถึงโฟลเดอร์/ไฟล์บน Google Drive ได้:\n{err}\n\n"
                    f"วิธีเปิดสิทธิ์แชร์ให้โปรแกรมอัปเดตได้ (ทำเพียงครั้งเดียว):\n"
                    f"1. เปิดโฟลเดอร์บน Google Drive แล้วคลิกขวาเลือก 'แชร์' (Share)\n"
                    f"2. หัวข้อ 'การเข้าถึงทั่วไป' (General access) เปลี่ยนจาก จำกัด ➔ 'ทุกคนที่มีลิงก์' (Anyone with the link)\n"
                    f"3. ตั้งบทบาทเป็น 'ผู้มีสิทธิ์อ่าน' (Viewer) แล้วกด เสร็จสิ้น\n"
                    f"4. อัปโหลดไฟล์ LeaveAutomation.zip (หรือ LeaveAutomation.exe) และ version.json ลงในโฟลเดอร์\n"
                    f"5. กลับมากดปุ่ม 'ตรวจสอบอีกครั้ง' ด้านล่าง"
                )
            else:
                guide = (
                    f"ไม่สามารถดึงข้อมูลจาก Google Drive ได้:\n{err}\n\n"
                    f"คำแนะนำการตรวจสอบ:\n"
                    f"1. ตรวจสอบการเชื่อมต่ออินเทอร์เน็ตและลิงก์ Google Drive ด้านบน\n"
                    f"2. ตรวจสอบว่าตั้งสิทธิ์แชร์เป็น 'ทุกคนที่มีลิงก์สามารถดูได้' แล้ว\n"
                    f"3. หรือเลือกติดตั้งจากไฟล์ในเครื่องผ่านปุ่ม '📁 ติดตั้งจากไฟล์ในเครื่อง...'"
                )
            self.txt_changelog.insert("1.0", guide)
            self.txt_changelog.configure(state="disabled")
            self.btn_download.configure(state="disabled")
            return

        self.release_data = res
        tag = res.get("tag_name", "")
        name = res.get("release_name", "")
        body = res.get("body", "")
        pub = (res.get("published_at", "") or "-")[:10]
        size_bytes = res.get("asset_size", 0)
        size_str = f"{size_bytes / (1024*1024):.1f} MB" if size_bytes > 0 else "ไม่ระบุ"
        asset_name = res.get("asset_name", "")
        ch_label = res.get("channel_label") or ("GitHub" if res.get("channel") == "github" else "Google Drive")
        dual_note = res.get("dual_note", "")

        self.lbl_release_title.configure(text=f"เวอร์ชัน {tag}: {name}  [{ch_label}]")
        meta_text = f"ช่องทาง: {ch_label}  |  เผยแพร่: {pub}  |  ไฟล์: {asset_name or 'ไม่พบไฟล์'} ({size_str})"
        if dual_note:
            meta_text += f"  •  {dual_note}"
        self.lbl_release_meta.configure(text=meta_text)

        self.txt_changelog.configure(state="normal")
        self.txt_changelog.delete("1.0", "end")
        self.txt_changelog.insert("1.0", body)
        self.txt_changelog.configure(state="disabled")

        if res.get("version_unknown") and res.get("asset_url"):
            self.lbl_status.configure(text=f"📦 พบไฟล์ล่าสุดทาง {ch_label} ({asset_name}) พร้อมดาวน์โหลดและติดตั้ง", text_color="#059669")
            self.btn_download.configure(
                text=f"⚡ ดาวน์โหลด & อัปเดตจาก {ch_label} ทันที",
                state="normal",
                fg_color="#16a34a",
                hover_color="#15803d"
            )
        elif res.get("update_available"):
            self.lbl_status.configure(text=f"ตรวจพบเวอร์ชันใหม่ {tag} ทาง {ch_label} (พร้อมให้อัปเดต)", text_color="#059669")
            if res.get("asset_url"):
                self.btn_download.configure(
                    text=f"⚡ ดาวน์โหลด & อัปเดตเป็น {tag} ({ch_label})",
                    state="normal",
                    fg_color="#16a34a",
                    hover_color="#15803d"
                )
            else:
                self.lbl_status.configure(text=f"⚠️ พบเวอร์ชันใหม่ {tag} ทาง {ch_label} แต่ยังไม่มีไฟล์ .exe/.zip", text_color="#eab308")
                self.btn_download.configure(state="disabled")
        else:
            if not res.get("asset_url"):
                self.lbl_status.configure(text=f"ℹ️ {name}", text_color="#0284c7")
                self.btn_download.configure(state="disabled")
            else:
                self.lbl_status.configure(text=f"✅ ท่านกำลังใช้งานเวอร์ชันล่าสุดแล้ว ({self.current_version}) [{ch_label}]", text_color="#0284c7")
                self.btn_download.configure(
                    text=f"ดาวน์โหลดและติดตั้งเวอร์ชัน {tag} ซ้ำ",
                    state="normal",
                    fg_color="#0284c7",
                    hover_color="#0369a1"
                )

    def choose_local_update_file(self):
        """ตัวเลือกติดตั้งจากไฟล์ในเครื่อง (.exe หรือ .zip) สำหรับกรณีออฟไลน์"""
        filepath = filedialog.askopenfilename(
            title="เลือกไฟล์อัปเดต LeaveAutomation (.exe หรือ .zip)",
            filetypes=[("Leave Automation Update", "*.exe *.zip"), ("All Files", "*.*")]
        )
        if not filepath:
            return

        confirm = messagebox.askyesno(
            "ยืนยันการติดตั้งไฟล์อัปเดต",
            f"ไฟล์ที่เลือก:\n{os.path.basename(filepath)}\n\nระบบจะตรวจสอบความสมบูรณ์ สำรองข้อมูล และติดตั้งเวอร์ชันใหม่โดยอัตโนมัติ\nต้องการดำเนินการต่อหรือไม่?"
        )
        if not confirm:
            return

        self.btn_download.configure(state="disabled")
        self.btn_check.configure(state="disabled")
        if hasattr(self, 'btn_local'):
            self.btn_local.configure(state="disabled")
        self.btn_close.configure(state="disabled")
        self.prog_bar.set(0.3)
        self.lbl_progress.configure(text="🔍 [ขั้นตอน 2/6] กำลังตรวจสอบความสมบูรณ์ของไฟล์...")

        threading.Thread(
            target=self._local_install_worker,
            args=(filepath,),
            daemon=True
        ).start()

    def _local_install_worker(self, src_file):
        """ติดตั้งไฟล์อัปเดตจากเครื่องคอมพิวเตอร์ตาม 6 ขั้นตอนสมบูรณ์แบบ"""
        try:
            is_frozen = getattr(sys, 'frozen', False)
            if is_frozen:
                current_exe = os.path.abspath(sys.executable)
                exe_dir = os.path.dirname(current_exe)
                exe_name = os.path.basename(current_exe)
            else:
                exe_dir = os.path.dirname(os.path.abspath(__file__))
                exe_name = "LeaveAutomation.exe"
                current_exe = os.path.join(exe_dir, exe_name)

            target_new_exe = os.path.join(exe_dir, f"{exe_name}.new")
            is_zip = src_file.lower().endswith(".zip")

            # -------------------------------------------------------------
            # ขั้นตอนที่ 2: ตรวจสอบความสมบูรณ์ของไฟล์ (Integrity Check)
            # -------------------------------------------------------------
            if is_zip:
                def _m1(): self.lbl_progress.configure(text="📦 [ขั้นตอน 2/6] ตรวจสอบโครงสร้าง ZIP และแตกไฟล์...")
                self._safe_after(_m1)
                ok, msg = extract_exe_from_zip(src_file, target_new_exe)
                if not ok:
                    raise Exception(f"ไฟล์ .zip ไม่สมบูรณ์: {msg}")
            else:
                def _m2(): self.lbl_progress.configure(text="🔍 [ขั้นตอน 2/6] ตรวจสอบ PE Signature และขนาดไฟล์...")
                self._safe_after(_m2)
                ok, msg = verify_exe_integrity(src_file)
                if not ok:
                    raise Exception(f"ไฟล์ .exe ไม่สมบูรณ์: {msg}")
                shutil.copy2(src_file, target_new_exe)

            def _m_ok():
                self.prog_bar.set(0.7)
                self.lbl_progress.configure(text="✅ [ขั้นตอน 2/6] ตรวจสอบผ่านสมบูรณ์ 100% พร้อมติดตั้ง")
            self._safe_after(_m_ok)

            self._dispatch_atomic_update(current_exe, target_new_exe, exe_dir, is_frozen)

        except Exception as e:
            self._handle_update_error(str(e))

    def start_download_and_install(self):
        """ขั้นตอนที่ 1: ดาวน์โหลดไฟล์อัปเดตจาก Google Drive"""
        if not self.release_data or not self.release_data.get("asset_url"):
            messagebox.showwarning("แจ้งเตือน", "ไม่พบลิงก์ดาวน์โหลดสำหรับเวอร์ชันนี้")
            return

        tag = self.release_data.get("tag_name", "")
        confirm = messagebox.askyesno(
            "ยืนยันการอัปเดตอัตโนมัติ (6-Step Safe Auto-Update)",
            f"ระบบจะดำเนินการอัปเดตเป็นเวอร์ชันใหม่ ({tag}) จาก Google Drive อย่างปลอดภัย:\n\n"
            "1. ดาวน์โหลดไฟล์เวอร์ชันใหม่\n"
            "2. ตรวจสอบความสมบูรณ์ของไฟล์ (Integrity Check)\n"
            "3. บันทึกข้อมูลและปิดโปรแกรมเดิมอย่างถูกต้อง\n"
            "4. สำรองไฟล์เดิม (.bak) และติดตั้งไฟล์ใหม่\n"
            "5. เปิดโปรแกรมใหม่เพียง 1 ครั้งด้วย Clean Environment\n"
            "6. ตรวจสอบความเสถียร (หากไม่สำเร็จจะ Rollback คืนค่าเดิมทันที)\n\n"
            "ต้องการเริ่มดำเนินการทันทีหรือไม่?"
        )
        if not confirm:
            return

        self.is_downloading = True
        self.is_cancelled = False
        self.btn_download.configure(state="disabled")
        self.btn_check.configure(state="disabled")
        if hasattr(self, 'btn_local'):
            self.btn_local.configure(state="disabled")
        self.btn_close.configure(state="disabled")
        self.prog_bar.set(0.0)
        self.lbl_progress.configure(text="⏳ [ขั้นตอน 1/6] กำลังเชื่อมต่อ Google Drive เพื่อดาวน์โหลดไฟล์อัปเดต...")

        asset_url = self.release_data.get("asset_url")
        asset_name = self.release_data.get("asset_name")
        total_size = self.release_data.get("asset_size", 0)
        expected_sha256 = self.release_data.get("sha256", "")

        threading.Thread(
            target=self._download_worker,
            args=(asset_url, asset_name, total_size, expected_sha256),
            daemon=True
        ).start()

    def _download_worker(self, asset_url, asset_name, total_size, expected_sha256=""):
        try:
            is_frozen = getattr(sys, 'frozen', False)
            if is_frozen:
                current_exe = os.path.abspath(sys.executable)
                exe_dir = os.path.dirname(current_exe)
                exe_name = os.path.basename(current_exe)
            else:
                exe_dir = os.path.dirname(os.path.abspath(__file__))
                exe_name = "LeaveAutomation.exe"
                current_exe = os.path.join(exe_dir, exe_name)

            is_zip = asset_name.lower().endswith(".zip")
            if is_zip:
                temp_download = os.path.join(exe_dir, "temp_update_download.zip")
            else:
                temp_download = os.path.join(exe_dir, f"{exe_name}.download.tmp")

            # -------------------------------------------------------------
            # ขั้นตอนที่ 1: Download ไฟล์อัปเดต (รองรับสลับช่องทางสำรองอัตโนมัติ)
            # -------------------------------------------------------------
            active_channel = (self.release_data or {}).get("channel_label") or "เซิร์ฟเวอร์"

            def _make_progress_cb(ch_lbl):
                def _on_dl_progress(downloaded, actual_size):
                    frac = (downloaded / actual_size) if actual_size > 0 else 0.5
                    mb_d = downloaded / (1024 * 1024)
                    mb_t = actual_size / (1024 * 1024) if actual_size > 0 else 0
                    percent = int(frac * 100) if actual_size > 0 else 50

                    def _up(p=percent, d=mb_d, t=mb_t, fr=frac, lbl=ch_lbl):
                        self.prog_bar.set(min(max(fr, 0.0), 1.0))
                        t_str = f" / {t:.1f} MB ({p}%)" if t > 0 else " MB"
                        self.lbl_progress.configure(
                            text=f"📥 [ขั้นตอน 1/6] กำลังดาวน์โหลดจาก {lbl}: {d:.1f}{t_str}"
                        )
                    self._safe_after(_up)
                return _on_dl_progress

            dl_ok, dl_msg = download_update_file_with_progress(
                asset_url,
                temp_download,
                progress_cb=_make_progress_cb(active_channel),
                cancel_check=lambda: self.is_cancelled,
                expected_size=total_size,
                expected_sha256=expected_sha256
            )
            if not dl_ok:
                if self.is_cancelled:
                    return
                fb = (self.release_data or {}).get("fallback")
                if fb and fb.get("asset_url") and not is_newer_version(
                    (self.release_data or {}).get("version", ""), fb.get("version", "")
                ):
                    fb_lbl = fb.get("channel_label") or "ช่องทางสำรอง"
                    fb_asset = fb.get("asset_name") or asset_name
                    fb_zip = fb_asset.lower().endswith(".zip")
                    if fb_zip != is_zip:
                        temp_download = os.path.join(exe_dir, "temp_update_download.zip" if fb_zip else f"{exe_name}.download.tmp")
                        is_zip = fb_zip
                    self._safe_after(lambda lbl=fb_lbl: self.lbl_progress.configure(
                        text=f"🔄 ดาวน์โหลดจาก {active_channel} ไม่สำเร็จ กำลังสลับไป {lbl} อัตโนมัติ..."
                    ))
                    dl_ok, dl_msg = download_update_file_with_progress(
                        fb["asset_url"],
                        temp_download,
                        progress_cb=_make_progress_cb(fb_lbl),
                        cancel_check=lambda: self.is_cancelled,
                        expected_size=fb.get("asset_size", 0),
                        expected_sha256=fb.get("sha256", "")
                    )
                if not dl_ok:
                    if self.is_cancelled:
                        return
                    raise Exception(dl_msg)

            # -------------------------------------------------------------
            # ขั้นตอนที่ 2: ตรวจสอบความสมบูรณ์ของไฟล์ (Integrity Check)
            # -------------------------------------------------------------
            def _prog2():
                self.prog_bar.set(0.8)
                self.lbl_progress.configure(text="🔍 [ขั้นตอน 2/6] กำลังตรวจสอบความสมบูรณ์ของไฟล์ดาวน์โหลด...")
            self._safe_after(_prog2)

            target_new_exe = os.path.join(exe_dir, f"{exe_name}.new")

            if is_zip:
                ok, msg = extract_exe_from_zip(temp_download, target_new_exe)
                if not ok:
                    try: os.remove(temp_download)
                    except Exception: pass
                    raise Exception(f"ไฟล์ .zip ไม่สมบูรณ์หรือเสียหาย: {msg}")
                try: os.remove(temp_download)
                except Exception: pass
            else:
                ok, msg = verify_exe_integrity(temp_download)
                if not ok:
                    try: os.remove(temp_download)
                    except Exception: pass
                    raise Exception(f"ไฟล์ .exe ไม่สมบูรณ์: {msg}")
                if os.path.exists(target_new_exe):
                    try: os.remove(target_new_exe)
                    except Exception: pass
                shutil.move(temp_download, target_new_exe)

            def _prog2_done():
                self.prog_bar.set(0.9)
                self.lbl_progress.configure(text="✅ [ขั้นตอน 2/6] ตรวจสอบไฟล์สมบูรณ์ 100% (PE Valid)")
            self._safe_after(_prog2_done)

            self._dispatch_atomic_update(current_exe, target_new_exe, exe_dir, is_frozen)

        except Exception as e:
            self._handle_update_error(str(e))

    def _dispatch_atomic_update(self, current_exe, target_new_exe, exe_dir, is_frozen):
        """เตรียมการปิดโปรแกรมเดิม และส่งไม้ต่อให้ PowerShell สคริปต์ทำหน้าที่แทนที่และ Health Check"""
        if is_frozen:
            def _prep_msg():
                self.prog_bar.set(1.0)
                self.lbl_progress.configure(text="🚀 [ขั้นตอน 3-6] ปิดโปรแกรมและเริ่มการแทนที่ไฟล์แบบ Atomic...")
            self._safe_after(_prep_msg)

            # บันทึกการตั้งค่าปัจจุบันก่อนปิด
            try:
                if hasattr(self.parent, 'save_current_settings'):
                    self.parent.save_current_settings()
            except Exception:
                pass

            old_pid = os.getpid()
            ps_script_path = os.path.join(exe_dir, "updater.ps1")
            build_powershell_updater_script(
                current_exe=current_exe,
                new_exe=target_new_exe,
                old_pid=old_pid,
                script_path=ps_script_path
            )

            execute_powershell_updater(ps_script_path, exe_dir)
            self.after(600, self._exit_app)
        else:
            # โหมดพัฒนา (Python dev)
            final_exe = os.path.join(exe_dir, "LeaveAutomation.exe")
            if os.path.exists(final_exe):
                try: os.remove(final_exe)
                except Exception: pass
            shutil.move(target_new_exe, final_exe)

            def _done_dev():
                self.prog_bar.set(1.0)
                self.lbl_progress.configure(text="✅ ตรวจสอบและเตรียมไฟล์ใหม่เรียบร้อย!")
                self.btn_close.configure(state="normal")
                if hasattr(self, 'btn_local'):
                    self.btn_local.configure(state="normal")
                messagebox.showinfo(
                    "ตรวจสอบไฟล์สำเร็จ",
                    f"ตรวจสอบความสมบูรณ์และจัดเตรียมไฟล์เรียบร้อยแล้ว:\n{final_exe}\n\n(เนื่องจากรันในโหมด Python Dev จึงไม่แทนที่ python.exe)"
                )
            self._safe_after(_done_dev)

    def _handle_update_error(self, err_str):
        def _err():
            self.lbl_progress.configure(text=f"❌ การอัปเดตล้มเหลว: {err_str}", text_color="#ef4444")
            self.btn_download.configure(state="normal")
            self.btn_check.configure(state="normal")
            if hasattr(self, 'btn_local'):
                self.btn_local.configure(state="normal")
            self.btn_close.configure(state="normal")
            messagebox.showerror("ข้อผิดพลาดในการอัปเดต", f"เกิดข้อผิดพลาดในการอัปเดต:\n{err_str}")
        self._safe_after(_err)

    def _exit_app(self):
        try:
            self.parent.destroy()
        except Exception:
            pass
        os._exit(0)


# -------------------------------------------------------------
# หน้าต่างโปรแกรมหลัก โมเดิร์นพรีเมียม CustomTkinter (Senior-Friendly)
# -------------------------------------------------------------


class ModernCustomTkinterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("CNT LEAVE AUTOMATION - บริษัท คริสเตียนีและนีลเส็น (ไทย) จำกัด (มหาชน) [BY WERAWAT THAMRONGDULLAPARK]")
        center_window(self.root, 1360, 880)
        set_adaptive_minsize(self.root, 960, 620)
        
        self.font_family = DEFAULT_UI_FONT
        self.font_family_bold = DEFAULT_UI_FONT_BOLD
        self.font_scale_var = ctk.StringVar(value="100%")
        self.font_scale = 1.0

        # ตัวแปรระบบธีม Microsoft Fluent 2 Adaptive (System, Light, Dark)
        self.theme_mode = "system"
        self.theme_mode_var = ctk.StringVar(value="ระบบ")
        self.log_entries = []
        self.current_log_filter = "all"
        self.activity_dialog = None
        self.current_layout_mode = "standard"
        self.root.bind("<Configure>", self.on_window_resize)

        # ตัวแปรฟอนต์มาตรฐานสำหรับระบบ Senior-Friendly Dynamic Font Scaler (UI/UX Pro Max)
        # ใช้ Native True Vector Bold ป้องกัน GDI Synthetic Bolding ทับซ้อนหรือทำลายสระภาษาไทย
        self.font_title = ctk.CTkFont(family=self.font_family_bold, size=30)
        self.font_h2 = ctk.CTkFont(family=self.font_family_bold, size=26)       # 26 pt: หัวข้อหลัก
        self.font_btn = ctk.CTkFont(family=self.font_family_bold, size=22)      # 22 pt: หัวข้อรอง / ปุ่ม
        self.font_cta = ctk.CTkFont(family=self.font_family_bold, size=22)      # 22 pt: ปุ่มหลัก
        self.font_nav = ctk.CTkFont(family=self.font_family_bold, size=20)      # 20 pt: ปุ่มแถบนำทาง
        self.font_body = ctk.CTkFont(family=self.font_family, size=18)          # 18 pt: คำอธิบาย / Radio
        self.font_sub = ctk.CTkFont(family=self.font_family, size=18)           # 18 pt: คำอธิบาย
        self.font_step_title = ctk.CTkFont(family=self.font_family_bold, size=20) # 20 pt: สเต็ป (+4 pt)
        self.font_step_sub = ctk.CTkFont(family=self.font_family, size=18) # 18 pt (+4 pt)
        self.font_sm = ctk.CTkFont(family=self.font_family, size=16)            # 16 pt: รายละเอียดเล็กน้อย
        self.font_util = ctk.CTkFont(family=self.font_family_bold, size=16)
        self.font_log_normal = ctk.CTkFont(family=self.font_family, size=16)
        self.font_log_bold = ctk.CTkFont(family=self.font_family_bold, size=16)

        self.current_toast = None
        self.output_file = None
        self.report_file = None
        self.is_processing = False
        
        # โหลดไอคอนประจำโปรแกรม
        self.icon_path = ensure_clock_icon()
        if self.icon_path and os.path.exists(self.icon_path):
            try:
                self.root.iconbitmap(self.icon_path)
            except Exception:
                pass

        # โหลดโลโก้บริษัท Christiani & Nielsen
        self.logo_path, self.logo_white_path = ensure_cnt_logo()
        self.logo_img_light = None
        self.logo_img_dark = None
        self.cnt_logo_img = None
        if self.logo_path and os.path.exists(self.logo_path):
            try:
                from PIL import Image
                logo_pil_light = Image.open(self.logo_path)
                logo_pil_dark = Image.open(self.logo_white_path) if (self.logo_white_path and os.path.exists(self.logo_white_path)) else logo_pil_light
                self.logo_img_light = ctk.CTkImage(light_image=logo_pil_light, dark_image=logo_pil_light, size=(55, 40))
                self.logo_img_dark = ctk.CTkImage(light_image=logo_pil_dark, dark_image=logo_pil_dark, size=(55, 40))
                self.cnt_logo_img = ctk.CTkImage(
                    light_image=logo_pil_light,
                    dark_image=logo_pil_dark,
                    size=(55, 40)
                )
            except Exception:
                self.cnt_logo_img = None

                
        self.gdrive_source = DEFAULT_GDRIVE_SOURCE
        self.github_repo = DEFAULT_GITHUB_REPO
        self.update_channel = "auto"
        self.skip_anomaly_sunday = True
        self.skip_anomaly_holiday = True
        self.setup_ui()
        apply_windows_titlebar_theme(self.root, self.theme_mode)
        self.load_saved_settings()

        # บันทึกการตั้งค่าอัตโนมัติเมื่อปิดโปรแกรม
        self.root.protocol("WM_DELETE_WINDOW", self.on_close_app)

        # ระบบ Drag & Drop ลากไฟล์มาวางบนโปรแกรมได้ทันที
        self._enable_drag_and_drop()
        self.root.after(200, self._enable_drag_and_drop)

        # ตรวจสอบการอัปเดตแบบเบื้องหลัง (Background update check)
        self.root.after(2000, self.start_silent_update_check)

    def on_font_scale_changed(self, val):
        """จัดการเมื่อผู้ใช้เปลี่ยนสเกลตัวอักษร [100% | 115% | 125%]"""
        mapping = {"100%": 1.0, "115%": 1.15, "125%": 1.25}
        scale = mapping.get(val, 1.0)
        self._apply_font_scale(scale)
        self.save_current_settings()
        self.show_toast(f"ปรับขนาดตัวอักษรเป็น {val}", "info")

    def _update_segmented_button_colors(self, seg_widget, selected_val):
        """อัปเดตสีตัวอักษรของ Segmented Button ให้ High-Contrast ชัดเจนทั้ง Light และ Dark"""
        if not seg_widget or not hasattr(seg_widget, '_buttons_dict'):
            return
        try:
            for val, btn in seg_widget._buttons_dict.items():
                if val == selected_val:
                    btn.configure(text_color="#FFFFFF")
                else:
                    btn.configure(text_color=self.color_text_primary)
        except Exception:
            pass

    def _update_seg_font_colors(self, current_val):
        pass

    def _apply_font_scale(self, scale=1.0):
        """ขนาดตัวอักษรมาตรฐานเดี่ยวคงที่ตามสเปก Microsoft Word 100% (DB Airy Std Rounded)"""
        self.font_scale = 1.0
        self.font_title.configure(size=30)
        self.font_h2.configure(size=26)          # ขนาด 26 pt ใช้กับหัวข้อหลัก
        self.font_btn.configure(size=22)         # ขนาด 22 pt ใช้กับหัวข้อรอง / ปุ่ม
        self.font_cta.configure(size=22)         # ขนาด 22 pt ใช้กับปุ่มหลัก
        if hasattr(self, 'font_nav'):
            self.font_nav.configure(size=20)     # ขนาด 20 pt ปุ่มนำทางด้านบน
        self.font_body.configure(size=18)        # ขนาด 18 pt ใช้กับคำอธิบาย / Radio
        if hasattr(self, 'font_sub'):
            self.font_sub.configure(size=18)
        if hasattr(self, 'font_step_title'):
            self.font_step_title.configure(size=20) # ขนาด 20 pt (+4 pt)
        if hasattr(self, 'font_step_sub'):
            self.font_step_sub.configure(size=18) # ขนาด 18 pt (+4 pt)
        self.font_sm.configure(size=16)          # ขนาด 16 pt รายละเอียดเล็กน้อย
        if hasattr(self, 'font_util'):
            self.font_util.configure(size=16)
        if hasattr(self, 'font_log_normal'):
            self.font_log_normal.configure(size=16)
        if hasattr(self, 'font_log_bold'):
            self.font_log_bold.configure(size=16)
        try:
            self._refresh_file_ui()
        except Exception:
            pass

    def show_toast(self, message, toast_type="info", duration_ms=3500):
        """ระบบการ์ดแจ้งเตือนแบบไม่ขัดจังหวะ (Non-blocking Toast Notification - Senior-Friendly Single Font)"""
        try:
            if self.current_toast:
                self.current_toast.destroy()
                self.current_toast = None
        except Exception:
            pass

        theme = {
            "success": ("#10b981", "#ffffff", "✅"),
            "info": ("#2563eb", "#ffffff", "ℹ️"),
            "warning": ("#f59e0b", "#ffffff", "⚠️"),
            "error": ("#ef4444", "#ffffff", "❌")
        }
        bg_col, fg_col, icon = theme.get(toast_type, ("#1e293b", "#ffffff", "🔔"))

        toast = ctk.CTkFrame(
            self.root,
            fg_color=bg_col,
            corner_radius=12,
            border_width=1,
            border_color="#ffffff"
        )
        toast.place(relx=0.98, rely=0.94, anchor="se")
        self.current_toast = toast

        content_box = ctk.CTkFrame(toast, fg_color="transparent")
        content_box.pack(padx=20, pady=12)

        lbl_ico = ctk.CTkLabel(content_box, text=icon, font=ctk.CTkFont(size=18))
        lbl_ico.pack(side="left", padx=(0, 10))

        lbl_txt = ctk.CTkLabel(
            content_box,
            text=message,
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            text_color=fg_col
        )
        lbl_txt.pack(side="left")

        def _fade_out():
            try:
                if self.current_toast == toast:
                    toast.destroy()
                    self.current_toast = None
            except Exception:
                pass

        self.root.after(duration_ms, _fade_out)

    def _enable_drag_and_drop(self):
        """เปิดใช้งานระบบ Drag & Drop ลากไฟล์มาวางบนหน้าต่างและ Dropzone (Native 64-bit Recursive Hook)"""
        self.dnd_enabled = False
        try:
            self.root.update_idletasks()
            def _hook_tree(w, callback):
                if not w:
                    return
                hook_native_drop(w, callback)
                if hasattr(w, '_canvas') and w._canvas:
                    hook_native_drop(w._canvas, callback)
                try:
                    for ch in w.winfo_children():
                        _hook_tree(ch, callback)
                except Exception:
                    pass

            _hook_tree(self.root, self.on_files_dropped)
            self.dnd_enabled = True
        except Exception as e:
            print("Drag and drop init error:", e)
            self.dnd_enabled = False

    def _flash_card(self, card):
        """สร้างเอฟเฟกต์ไฮไลต์ขอบการ์ดเมื่อลากไฟล์มาวาง (Visual Drag & Drop Feedback)"""
        if not card:
            return
        try:
            is_dropzone = (card == getattr(self, 'dropzone_box', None))
            orig_border = ("#93C5FD", "#2563EB") if is_dropzone else ("#E2E7EF", "#384252")
            orig_width = 2.0 if is_dropzone else 1.5
            card.configure(border_color="#10B981", border_width=2.5)
            def _reset():
                try:
                    card.configure(border_color=orig_border, border_width=orig_width)
                except Exception:
                    pass
            self.root.after(850, _reset)
        except Exception:
            pass

    def setup_ui(self):
        self.root.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(0, weight=0)  # Tier 1: Brand & System Utilities
        self.root.grid_rowconfigure(1, weight=0)  # Tier 2: Dedicated Navigation Command Bar (Full Width, Never Clips!)
        self.root.grid_rowconfigure(2, weight=1)  # Main Adaptive Bento Workspace
        self.root.grid_rowconfigure(3, weight=0)  # Slim Footer Bar

        # สีธีม Microsoft Fluent 2 Adaptive Dual-Mode
        self.color_canvas = COLOR_APP_BG
        self.color_card_bg = COLOR_SURFACE
        self.color_glass_header = COLOR_SURFACE
        self.color_subtle_surface = COLOR_SUBTLE_SURFACE
        self.color_border = COLOR_BORDER
        self.color_border_subtle = COLOR_BORDER

        self.color_text_primary = COLOR_TEXT_PRIMARY
        self.color_text_muted = COLOR_TEXT_SECONDARY
        self.color_text_secondary = COLOR_TEXT_SECONDARY

        self.color_primary = COLOR_ACCENT
        self.color_primary_hover = COLOR_ACCENT_HOVER
        self.color_accent = COLOR_ACCENT
        self.color_accent_hover = COLOR_ACCENT_HOVER

        self.color_emerald = COLOR_SUCCESS
        self.color_emerald_hover = COLOR_SUCCESS_HOVER
        self.color_warning = COLOR_WARNING
        self.color_error = COLOR_ERROR

        self.color_console_bg = COLOR_CONSOLE_BG
        self.color_console_text = COLOR_CONSOLE_TEXT

        # Backward compatibility aliases
        self.color_navy = COLOR_SURFACE
        self.color_pineapple = COLOR_SUCCESS
        self.color_coconut = COLOR_SUCCESS
        self.color_text_dark = COLOR_TEXT_PRIMARY

        # =============================================================
        # TIER 1: แถบอัตลักษณ์แบรนด์ & ตัวควบคุมระบบ (Top Brand & Utility Bar)
        # =============================================================
        header_top = ctk.CTkFrame(
            self.root, 
            corner_radius=0, 
            fg_color=self.color_glass_header,
            border_width=0,
            height=54
        )
        header_top.grid(row=0, column=0, sticky="ew")
        header_top.grid_columnconfigure(0, weight=1) # Left Brand
        header_top.grid_columnconfigure(1, weight=0) # Right Utility

        # 1.1 ฝั่งซ้าย: โลโก้ CN และชื่อโปรแกรม
        brand_box = ctk.CTkFrame(header_top, fg_color="transparent")
        brand_box.grid(row=0, column=0, sticky="w", padx=(18, 10), pady=6)

        is_dark = (getattr(self, 'theme_mode', 'system') == 'dark')
        curr_logo = self.logo_img_dark if (is_dark and self.logo_img_dark) else self.logo_img_light
        if curr_logo or self.cnt_logo_img:
            self.lbl_logo = ctk.CTkLabel(brand_box, text="", image=curr_logo or self.cnt_logo_img, fg_color="transparent")
            self.lbl_logo.pack(side="left", padx=(0, 10))

        brand_text_box = ctk.CTkFrame(brand_box, fg_color="transparent")
        brand_text_box.pack(side="left")

        brand_title_row = ctk.CTkFrame(brand_text_box, fg_color="transparent")
        brand_title_row.pack(anchor="w")

        lbl_app_title = ctk.CTkLabel(
            brand_title_row,
            text="LEAVE AUTOMATION",
            font=self.font_h2,
            text_color=self.color_text_primary
        )
        lbl_app_title.pack(side="left", padx=(0, 8))

        lbl_ver_badge = ctk.CTkLabel(
            brand_title_row,
            text=f"v{APP_VERSION}",
            font=ctk.CTkFont(family=self.font_family_bold, size=15),
            fg_color=("#EFF6FF", "#1E293B"),
            text_color=self.color_primary,
            corner_radius=6,
            height=26,
            width=68
        )
        lbl_ver_badge.pack(side="left")

        self.lbl_company = ctk.CTkLabel(
            brand_text_box,
            text="CHRISTIANI & NIELSEN (THAI) PCL.",
            font=ctk.CTkFont(family=self.font_family, size=15),
            text_color=("#475569", "#FFFFFF")
        )
        self.lbl_company.pack(anchor="w", pady=(1, 0))

        # 1.2 ฝั่งขวา: สลับโหมดง่าย/โหมดเต็ม + อัปเดต + Adaptive Theme
        utility_box = ctk.CTkFrame(header_top, fg_color="transparent")
        utility_box.grid(row=0, column=1, sticky="e", padx=(0, 18), pady=6)

        self.ui_mode = "pro"
        self.seg_ui_mode = ctk.CTkSegmentedButton(
            utility_box,
            values=["🧭 โหมดง่าย", "⚙️ โหมดเต็ม"],
            font=ctk.CTkFont(family=self.font_family_bold, size=15, weight="bold"),
            height=38,
            corner_radius=19,
            selected_color=("#2563EB", "#2563EB"),
            selected_hover_color=("#1D4ED8", "#1D4ED8"),
            unselected_color=("#E2E8F0", "#1E293B"),
            unselected_hover_color=("#CBD5E1", "#334155"),
            text_color=("#0F172A", "#F8FAFC"),
            command=self.on_ui_mode_changed
        )
        self.seg_ui_mode.set("⚙️ โหมดเต็ม")
        self.seg_ui_mode.pack(side="left", padx=(0, 8))

        self.btn_update = ctk.CTkButton(
            utility_box,
            text=f"อัปเดต v{APP_VERSION}",
            font=self.font_util,
            fg_color=self.color_primary,
            hover_color=self.color_primary_hover,
            text_color="#ffffff",
            height=38,
            width=116,
            corner_radius=8,
            command=self.open_updater
        )
        self.btn_update.pack(side="left", padx=(0, 6))

        # สวิตช์สลับธีมแบบ Segmented Button มนเนียน ไร้กรอบเหลี่ยม ไม่แหว่ง (Apple / Fluent Design)
        self.seg_theme = ctk.CTkSegmentedButton(
            utility_box,
            values=["💻 ระบบ", "☀️ สว่าง", "🌙 มืด"],
            font=ctk.CTkFont(family=self.font_family_bold, size=15, weight="bold"),
            height=38,
            corner_radius=19,
            selected_color=("#FFFFFF", "#334155"),
            selected_hover_color=("#F1F5F9", "#475569"),
            unselected_color=("#E2E8F0", "#1E293B"),
            unselected_hover_color=("#CBD5E1", "#334155"),
            text_color=("#0F172A", "#F8FAFC"),
            command=self.on_theme_mode_changed
        )
        self.seg_theme.pack(side="left")

        # (100% / 115% / 125% removed - single fixed Word 100% calibration)

        # =============================================================
        # TIER 2: แถบนำทาง Bento Dock ระดับพรีเมียม (Floating Liquid Glass Dock)
        # =============================================================
        self.header_nav_bar = ctk.CTkFrame(
            self.root,
            corner_radius=0,
            fg_color=self.color_subtle_surface,
            border_width=0,
            height=46
        )
        self.header_nav_bar.grid(row=1, column=0, sticky="ew")
        self.header_nav_bar.grid_columnconfigure(0, weight=1)

        # Bento Dock Container (ทรง Glass Pill ลอยตัว สไตล์ Modern Bento)
        nav_dock = ctk.CTkFrame(
            self.header_nav_bar,
            fg_color=("#F1F5F9", "#111827"),
            corner_radius=14,
            border_width=1.5,
            border_color=("#CBD5E1", "#1E293B"),
            height=38
        )
        nav_dock.pack(expand=True, pady=4)

        nav_items = [
            ("📖 คู่มือระบบ", "#2563EB", ("#EFF6FF", "#1E2B4C"), self.open_manual, "เปิดคู่มือการใช้งานระบบ บันทึกเวลาและการประมวลผลการลาอย่างละเอียด"),
            ("📥 สแกนนิ้ว", "#4F46E5", ("#EEF2FF", "#22234B"), self.open_fingerprint_importer, "นำเข้าไฟล์สแกนลายนิ้วมือ (.csv / .xlsx) หลายไฟล์พร้อมกัน"),
            ("📊 สถิติภาพรวม", "#0284C7", ("#F0F9FF", "#112D42"), self.open_analytics, "เปิดหน้าต่างวิเคราะห์สถิติภาพรวม การมาทำงานและประเภทการลา"),
            ("⚠️ ตรวจเวลา", "#D97706", ("#FFFBEB", "#3B2807"), self.open_anomaly_dialog, "เปิดระบบวิเคราะห์เวลาผิดปกติ (ขาดสแกนขาเดียว / ไม่พบสแกนและไม่ลา)"),
            ("🔍 ตรวจสอบรายคน", "#7C3AED", ("#FAF5FF", "#2D1754"), self.open_inspector, "เปิดระบบตรวจสอบประวัติเวลาทำงานและข้อมูลย้อนหลังรายบุคคล"),
            ("☁️ ซิงค์ CNTIWEB", "#059669", ("#F0FDF4", "#0D3823"), self.open_cntiweb_sync_dialog, "ซิงค์ข้อมูลวันลาอนุมัติและใบแจ้งเวลาจาก CNTIWEB อัตโนมัติ (1-Click Sync)"),
            ("📋 ประวัติการทำงาน", "#475569", ("#F8FAFC", "#1E2530"), self.open_activity_history, "เปิดหน้าต่างบันทึกประวัติการทำงานของระบบ (Activity History Log)")
        ]

        for text, text_col, hover_col, cmd, tip in nav_items:
            btn = ctk.CTkButton(
                nav_dock,
                text=text,
                font=ctk.CTkFont(family=self.font_family_bold, size=18, weight="bold"),
                fg_color=("#FFFFFF", "#1E2530"),
                hover_color=hover_col,
                text_color=text_col,
                border_width=1,
                border_color=("#E2E8F0", "#334155"),
                corner_radius=9,
                height=36,
                command=cmd
            )
            btn.pack(side="left", padx=3, pady=3)
            add_tooltip(btn, tip)

        add_tooltip(self.seg_ui_mode, "สลับระหว่าง 'โหมดง่าย (ทีละขั้นแบบเล่นเกม)' สำหรับผู้ใหญ่ กับ 'โหมดเต็ม (ครบทุกเครื่องมือ)'")
        add_tooltip(self.btn_update, "ตรวจสอบและอัปเดตโปรแกรมเป็นเวอร์ชันล่าสุด (GitHub + Google Drive)")
        add_tooltip(self.seg_theme, "สลับโหมดการแสดงผล (ระบบ Windows • สว่าง Light • มืด Dark)")

        # สร้างโครงโหมดง่าย 6 ด่าน (ซ่อนไว้จนกว่าจะเลือกโหมดง่าย)
        self.guided_wizard = GuidedWizardFrame(self.root, self)
        
        # -------------------------------------------------------------
        # 2. พื้นที่หลัก: Microsoft Fluent 2 Balanced Bento Workspace (ขนาดตัวหนังสือใหญ่เดิม คมชัด สบายตา)
        # -------------------------------------------------------------
        self.split_container = ctk.CTkFrame(self.root, fg_color=self.color_canvas, corner_radius=0)
        self.split_container.grid(row=2, column=0, sticky="nsew", padx=14, pady=(6, 4))
        self.split_container.grid_columnconfigure(0, weight=1, uniform="bento_col")  # Col A: แฟ้มหลัก & Cloud Sync (ขนาดสมดุล 50%)
        self.split_container.grid_columnconfigure(1, weight=1, uniform="bento_col")  # Col B: บันทึก & คอนฟิก & ปฏิบัติการ (ขนาดสมดุล 50%)
        self.split_container.grid_columnconfigure(2, weight=0, minsize=185)          # Col C: ลำดับขั้นตอนกะทัดรัด (Compact 185px Stepper Rail)
        self.split_container.grid_rowconfigure(0, weight=1)

        # =============================================================
        # 2A. คอลัมน์ฝั่งซ้าย (COLUMN A): DROPZONE + ไฟล์หลัก STAFF TIME + CNTIWEB
        # =============================================================
        self.col_left = ctk.CTkFrame(self.split_container, fg_color="transparent")
        self.col_left.grid(row=0, column=0, sticky="nsew", padx=(0, 6), pady=0)
        self.col_left.grid_columnconfigure(0, weight=1)



        # Hidden internal text entries for data binding & backward compatibility
        self.txt_main = ctk.CTkEntry(self.col_left)
        self.txt_appr = ctk.CTkEntry(self.col_left)
        self.txt_att = ctk.CTkEntry(self.col_left)

        # DROPZONE HERO BANNER (สไตล์ Modern Web SaaS Upload Component สวยงามระดับพรีเมียม)
        self.dropzone_box = ctk.CTkFrame(
            self.col_left,
            fg_color=("#F8FAFC", "#151C2C"),
            border_width=2,
            border_color=("#93C5FD", "#2563EB"),
            corner_radius=14,
            cursor="hand2"
        )
        self.dropzone_box.pack(fill="x", pady=(0, 10))

        # Dropzone internal flex container
        dz_container = ctk.CTkFrame(self.dropzone_box, fg_color="transparent", cursor="hand2")
        dz_container.pack(fill="x", padx=14, pady=10)

        dz_top = ctk.CTkFrame(dz_container, fg_color="transparent", cursor="hand2")
        dz_top.pack(fill="x")

        # 1. Left Icon Capsule (ทรงแคปซูลโมเดิร์น ก้อนเมฆอัปโหลดสีฟ้าสบายตา)
        icon_capsule = ctk.CTkFrame(
            dz_top,
            width=54,
            height=54,
            corner_radius=14,
            fg_color=("#EFF6FF", "#1E293B"),
            border_width=1.5,
            border_color=("#BFDBFE", "#3B82F6"),
            cursor="hand2"
        )
        icon_capsule.pack(side="left", padx=(0, 12))
        icon_capsule.pack_propagate(False)

        lbl_drop_cloud = ctk.CTkLabel(
            icon_capsule,
            text="☁",
            font=ctk.CTkFont(size=30),
            text_color=self.color_primary,
            cursor="hand2"
        )
        lbl_drop_cloud.place(relx=0.5, rely=0.5, anchor="center")

        # 2. Right Action Button (แพ็กฝั่งขวาก่อนเพื่อให้ได้ความกว้างเต็ม 130px ไม่โดนบีบ)
        btn_drop_browse = ctk.CTkButton(
            dz_top,
            text="📁 เลือกไฟล์",
            font=ctk.CTkFont(family=self.font_family_bold, size=18, weight="bold"),
            fg_color=self.color_primary,
            hover_color=self.color_primary_hover,
            text_color="#FFFFFF",
            width=130,
            height=40,
            corner_radius=8,
            command=self.browse_main
        )
        btn_drop_browse.pack(side="right", padx=(10, 0))
        add_tooltip(btn_drop_browse, "คลิกเพื่อเปิดหน้าต่างเลือกไฟล์ Excel จากเครื่องคอมพิวเตอร์")

        # 3. Center Text (ขยายเต็มพื้นที่ตรงกลางไม่ซ้อนทับขอบ)
        drop_text_frame = ctk.CTkFrame(dz_top, fg_color="transparent", cursor="hand2")
        drop_text_frame.pack(side="left", fill="both", expand=True)

        lbl_drop_prompt = ctk.CTkLabel(
            drop_text_frame,
            text="ลากไฟล์ Excel มาวางที่นี่ หรือ คลิกเลือกไฟล์",
            font=ctk.CTkFont(family=self.font_family_bold, size=20, weight="bold"),
            text_color=self.color_primary,
            anchor="w",
            cursor="hand2"
        )
        lbl_drop_prompt.pack(anchor="w", fill="x")

        lbl_drop_sub = ctk.CTkLabel(
            drop_text_frame,
            text="รองรับ STAFF TIME, วันลาอนุมัติ และใบแจ้งเวลาทำงาน",
            font=ctk.CTkFont(family=self.font_family, size=16),
            text_color=self.color_text_muted,
            anchor="w",
            cursor="hand2"
        )
        lbl_drop_sub.pack(anchor="w", fill="x", pady=(1, 0))

        # 4. Tag Pills Row เต็มความกว้างด้านล่าง (ป้องกันข้อความชิปโดนบีบตัดขอบ)
        pills_row = ctk.CTkFrame(dz_container, fg_color="transparent", cursor="hand2")
        pills_row.pack(fill="x", pady=(8, 0))

        pill_exts = ctk.CTkLabel(
            pills_row,
            text="📄 XLSX / XLSM / XLS",
            font=ctk.CTkFont(family=self.font_family_bold, size=14),
            fg_color=("#E0F2FE", "#1E3A8A"),
            text_color=self.color_primary,
            corner_radius=6,
            height=26,
            padx=10,
            cursor="hand2"
        )
        pill_exts.pack(side="left", padx=(0, 8))

        pill_size = ctk.CTkLabel(
            pills_row,
            text="📦 สูงสุด 50 MB",
            font=ctk.CTkFont(family=self.font_family, size=14),
            fg_color=("#F1F5F9", "#242C3D"),
            text_color=self.color_text_muted,
            corner_radius=6,
            height=26,
            padx=10,
            cursor="hand2"
        )
        pill_size.pack(side="left", padx=(0, 8))

        pill_auto = ctk.CTkLabel(
            pills_row,
            text="⚡ ตรวจจับคอลัมน์อัตโนมัติ",
            font=ctk.CTkFont(family=self.font_family_bold, size=14),
            fg_color=("#DCFCE7", "#14532D"),
            text_color=self.color_emerald,
            corner_radius=6,
            height=26,
            padx=10,
            cursor="hand2"
        )
        pill_auto.pack(side="left")

        # ผูกคลิกทุกชิ้นส่วนใน Dropzone เพื่อเรียก browse_main()
        for _w in (self.dropzone_box, dz_container, dz_top, icon_capsule, lbl_drop_cloud,
                   drop_text_frame, lbl_drop_prompt, lbl_drop_sub, pills_row,
                   pill_exts, pill_size, pill_auto):
            _w.bind("<Button-1>", lambda e: self.browse_main())

        def _dz_enter(e):
            self.dropzone_box.configure(border_color="#2563EB", fg_color=("#EFF6FF", "#1E2B4C"))
            icon_capsule.configure(border_color="#2563EB", fg_color=("#DBEAFE", "#2563EB"))
        def _dz_leave(e):
            self.dropzone_box.configure(border_color=("#93C5FD", "#2563EB"), fg_color=("#F8FAFC", "#151C2C"))
            icon_capsule.configure(border_color=("#BFDBFE", "#3B82F6"), fg_color=("#EFF6FF", "#1E293B"))
        self.dropzone_box.bind("<Enter>", _dz_enter)
        self.dropzone_box.bind("<Leave>", _dz_leave)

        # CARD 1: 1. ไฟล์ STAFF TIME (.xlsx, .xlsm)
        self.card_file_main = SmartFileCard(
            self.col_left,
            title_label="1. ไฟล์ STAFF TIME",
            file_type_badge="XLSX",
            badge_color="#2563EB",
            on_browse=self.browse_main,
            on_remove=self.clear_main
        )
        self.card_file_main.pack(fill="x", pady=(0, 8))

        # CARD 2: CNTIWEB Cloud Sync Bento Card (ขนาดตัวหนังสือใหญ่ 23 pt ตามสั่งเดิม)
        self.card_cloud_sync = ctk.CTkFrame(
            self.col_left,
            fg_color=("#F0FDF4", "#0D281E"),
            border_width=1.5,
            border_color=("#86EFAC", "#1E6545"),
            corner_radius=12
        )
        self.card_cloud_sync.pack(fill="x", pady=(0, 8))

        cloud_head = ctk.CTkFrame(self.card_cloud_sync, fg_color="transparent")
        cloud_head.pack(fill="x", padx=14, pady=(8, 2))

        lbl_cloud_badge = ctk.CTkLabel(
            cloud_head,
            text="☁️ CNTIWEB",
            font=ctk.CTkFont(family=self.font_family_bold, size=16),
            fg_color=("#DCFCE7", "#14532D"),
            text_color=self.color_emerald,
            corner_radius=6,
            height=26,
            padx=8
        )
        lbl_cloud_badge.pack(side="left", padx=(0, 8))

        lbl_cloud_title = ctk.CTkLabel(
            cloud_head,
            text="ระบบซิงค์ข้อมูลตรงจาก CNTIWEB",
            font=ctk.CTkFont(family=self.font_family_bold, size=23),
            text_color=self.color_text_primary
        )
        lbl_cloud_title.pack(side="left")

        lbl_cloud_sub = ctk.CTkLabel(
            self.card_cloud_sync,
            text="ดึงวันลาอนุมัติและใบแจ้งเวลาจากระบบคลาวด์อัตโนมัติ ไม่ต้องโหลด Excel",
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color=self.color_text_muted,
            anchor="w"
        )
        lbl_cloud_sub.pack(anchor="w", padx=14, pady=(2, 6))

        btn_cloud_sync = ctk.CTkButton(
            self.card_cloud_sync,
            text="⚡ 1-Click Sync จาก CNTIWEB",
            font=ctk.CTkFont(family=self.font_family_bold, size=23),
            fg_color=self.color_emerald,
            hover_color=self.color_emerald_hover,
            height=40,
            corner_radius=8,
            command=self.open_cntiweb_sync_dialog
        )
        btn_cloud_sync.pack(fill="x", padx=14, pady=(0, 8))
        add_tooltip(btn_cloud_sync, "คลิกเพื่อเปิดหน้าต่างซิงค์ข้อมูลวันลาและใบแจ้งเวลาจาก CNTIWEB อัตโนมัติ (1-Click Sync)")

        # CARD 3: 📌 แผงสรุปกฎเกณฑ์บริษัทและเงื่อนไขประมวลผล (Corporate Attendance & Leave Rules Dashboard)
        # เติมเต็มพื้นที่ว่างด้านล่างของ Col A ให้สมดุล แน่นหนา ไม่โล่ง และแสดงเงื่อนไขสำคัญที่เพิ่งปรับปรุง
        self.card_rules_dashboard = ctk.CTkFrame(
            self.col_left,
            fg_color=self.color_card_bg,
            border_width=1.5,
            border_color=self.color_border,
            corner_radius=12
        )
        self.card_rules_dashboard.pack(fill="x", pady=(0, 8))

        rules_head = ctk.CTkFrame(self.card_rules_dashboard, fg_color="transparent")
        rules_head.pack(fill="x", padx=14, pady=(8, 4))

        lbl_rules_badge = ctk.CTkLabel(
            rules_head,
            text="📌 กฎเกณฑ์บริษัท",
            font=ctk.CTkFont(family=self.font_family_bold, size=15),
            fg_color=("#EFF6FF", "#1E293B"),
            text_color=self.color_primary,
            corner_radius=6,
            height=24,
            padx=8
        )
        lbl_rules_badge.pack(side="left", padx=(0, 8))

        lbl_rules_title = ctk.CTkLabel(
            rules_head,
            text="สรุปกฎเกณฑ์และเงื่อนไขการประมวลผล (Corporate Rules)",
            font=ctk.CTkFont(family=self.font_family_bold, size=18, weight="bold"),
            text_color=self.color_text_primary
        )
        lbl_rules_title.pack(side="left")

        # Container for the 3 rule chips (แผงชิป 3 ข้อ กว้างสบายตา ไม่ล้น ไม่เบียด)
        rules_body = ctk.CTkFrame(self.card_rules_dashboard, fg_color="transparent")
        rules_body.pack(fill="x", padx=12, pady=(2, 8))

        rules_list = [
            ("🌴 กฎข้ามวันหยุด", self.color_emerald, "ลาต่อเนื่องตรงกับวันอาทิตย์/วันหยุดบริษัท ไม่นับเป็นการลา (รองรับสูงสุด 90 วัน)"),
            ("⏰ เวลาเข้า-ออกงาน", self.color_primary, "เข้า (04:01-11:30 น.) ลง 07:30 | เลิกดึกหลังเที่ยงคืน-04:00 น. ปัดลง 30 นาที"),
            ("📝 หมายเหตุช่อง G", ("#D97706", "#F59E0B"), "ระบบเติมคำว่า 'มีใบแจ้งฯ' ลงในช่องประเภทลาให้อัตโนมัติ เพื่อให้ผู้ดูแลตรวจสอบได้ง่าย")
        ]

        for tag_text, tag_color, desc_text in rules_list:
            row_box = ctk.CTkFrame(
                rules_body,
                fg_color=self.color_subtle_surface,
                corner_radius=6,
                border_width=1,
                border_color=self.color_border_subtle,
                height=30
            )
            row_box.pack(fill="x", pady=2)
            row_box.pack_propagate(False)

            lbl_t = ctk.CTkLabel(
                row_box,
                text=tag_text,
                font=ctk.CTkFont(family=self.font_family_bold, size=14, weight="bold"),
                text_color=tag_color,
                width=175,
                anchor="w"
            )
            lbl_t.pack(side="left", padx=(8, 4))

            lbl_d = ctk.CTkLabel(
                row_box,
                text=desc_text,
                font=ctk.CTkFont(family=self.font_family, size=14),
                text_color=self.color_text_muted,
                anchor="w"
            )
            lbl_d.pack(side="left", fill="x", expand=True)


        # =============================================================
        # 2B. คอลัมน์ฝั่งขวา (COLUMN B): วันลา/ใบแจ้งย่อซ่อน + SAVE MODE + ACTION
        # =============================================================
        self.col_right = ctk.CTkFrame(self.split_container, fg_color="transparent")
        self.col_right.grid(row=0, column=1, sticky="nsew", padx=6, pady=0)
        self.col_right.grid_columnconfigure(0, weight=1)

        # กรอบ 2 & 3: ข้อมูลวันลาอนุมัติ และ ใบแจ้งเวลา (ย่อซ่อนได้ตามคำสั่งผู้ใช้)
        self.frame_inputs_collapse = ctk.CTkFrame(
            self.col_right,
            fg_color=self.color_card_bg,
            border_width=1,
            border_color=self.color_border,
            corner_radius=12
        )
        self.frame_inputs_collapse.pack(fill="x", pady=(0, 8))

        self.inputs_expanded = False

        self.btn_toggle_inputs = ctk.CTkButton(
            self.frame_inputs_collapse,
            text="📂 [+] นำเข้าไฟล์ Excel สำรอง (วันลาอนุมัติ / ใบแจ้งเวลา)",
            font=ctk.CTkFont(family=self.font_family_bold, size=17, weight="bold"),
            fg_color=("#F1F5F9", "#1E2530"),
            hover_color=("#E2E8F0", "#334155"),
            text_color=self.color_primary,
            anchor="w",
            height=38,
            corner_radius=8,
            command=self.toggle_manual_inputs
        )
        self.btn_toggle_inputs.pack(fill="x", padx=6, pady=4)
        add_tooltip(self.btn_toggle_inputs, "คลิกเพื่อเปิด/ปิด แผงเลือกไฟล์วันลาอนุมัติและใบแจ้งเวลาทำงานแบบเดิม (กรณีไม่ได้ซิงค์ผ่าน CNTIWEB)")

        self.frame_inputs_body = ctk.CTkFrame(self.frame_inputs_collapse, fg_color="transparent")

        self.card_file_appr = SmartFileCard(
            self.frame_inputs_body,
            title_label="2. ข้อมูลวันลาอนุมัติ",
            file_type_badge="LEAVE",
            badge_color="#D97706",
            on_browse=self.browse_appr,
            on_remove=self.clear_appr
        )
        self.card_file_appr.pack(fill="x", padx=6, pady=(0, 6))

        self.card_file_att = SmartFileCard(
            self.frame_inputs_body,
            title_label="3. ใบแจ้งเวลา / ลืมสแกน",
            file_type_badge="ATT",
            badge_color="#10B981",
            on_browse=self.browse_att,
            on_remove=self.clear_att
        )
        self.card_file_att.pack(fill="x", padx=6, pady=(0, 6))

        # SAVE MODE BENTO CARD (ขนาดตัวหนังสือใหญ่เดิม self.font_h2, self.font_body)
        self.card_save_mode = ctk.CTkFrame(
            self.col_right,
            corner_radius=12,
            fg_color=self.color_card_bg,
            border_width=1,
            border_color=self.color_border
        )
        self.card_save_mode.pack(fill="x", pady=(0, 8))

        sm_hdr = ctk.CTkFrame(self.card_save_mode, fg_color="transparent")
        sm_hdr.pack(fill="x", padx=12, pady=(8, 2))

        lbl_sm_t = ctk.CTkLabel(
            sm_hdr,
            text="💾 โหมดการบันทึกผลลัพธ์ (Save Mode)",
            font=self.font_h2,
            text_color=self.color_text_primary
        )
        lbl_sm_t.pack(side="left")

        self.save_mode_var = tk.StringVar(value="overwrite")

        sm_opt_box = ctk.CTkFrame(self.card_save_mode, fg_color="transparent")
        sm_opt_box.pack(fill="x", padx=12, pady=(2, 4))

        r_sm2 = ctk.CTkRadioButton(
            sm_opt_box,
            text="บันทึกไฟล์จริงชื่อเดิม + สำรองต้นฉบับแยกโฟลเดอร์ Backup_STAFF_TIME (แนะนำ)",
            variable=self.save_mode_var,
            value="overwrite",
            font=self.font_body,
            radiobutton_width=18,
            radiobutton_height=18,
            fg_color=self.color_primary,
            text_color=self.color_text_primary,
            command=self.on_save_mode_selected
        )
        r_sm2.pack(anchor="w", pady=2)

        r_sm1 = ctk.CTkRadioButton(
            sm_opt_box,
            text="บันทึกเป็นไฟล์ใหม่ชื่อ _updated_วันที่เวลา (ไม่แตะไฟล์เดิม)",
            variable=self.save_mode_var,
            value="new_file",
            font=self.font_body,
            radiobutton_width=18,
            radiobutton_height=18,
            fg_color=self.color_primary,
            text_color=self.color_text_primary,
            command=self.on_save_mode_selected
        )
        r_sm1.pack(anchor="w", pady=2)

        r_sm3 = ctk.CTkRadioButton(
            sm_opt_box,
            text="บันทึกทับไฟล์เดิมโดยตรง (ไม่สร้าง Backup - มีระบบ Safe Staging)",
            variable=self.save_mode_var,
            value="overwrite_no_backup",
            font=self.font_body,
            radiobutton_width=18,
            radiobutton_height=18,
            fg_color="#DC2626",
            text_color=("#991B1B", "#FCA5A5"),
            command=self.on_save_mode_selected
        )
        r_sm3.pack(anchor="w", pady=2)

        # Destination Path Preview (ขนาด 18 pt ชัดเจน)
        dest_box = ctk.CTkFrame(
            self.card_save_mode,
            fg_color=self.color_subtle_surface,
            corner_radius=8,
            border_width=1,
            border_color=self.color_border
        )
        dest_box.pack(fill="x", padx=12, pady=(2, 8))

        self.lbl_save_dest_preview = ctk.CTkLabel(
            dest_box,
            text="ปลายทาง: รอเลือกไฟล์หลัก STAFF TIME...",
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color=self.color_text_muted,
            justify="left",
            anchor="w"
        )
        self.lbl_save_dest_preview.pack(fill="x", padx=8, pady=4)

        # CARD: การกำหนดตำแหน่งคอลัมน์ (Collapsible Column Configuration)
        self.card_cols = ctk.CTkFrame(
            self.col_right,
            corner_radius=12,
            fg_color=self.color_card_bg,
            border_width=1,
            border_color=self.color_border
        )
        self.card_cols.pack(fill="x", pady=(0, 8))

        self.cols_expanded = False

        self.btn_toggle_cols = ctk.CTkButton(
            self.card_cols,
            text="⚙️ [+] กำหนดตำแหน่งคอลัมน์ (A–Q, แถว 2)",
            font=ctk.CTkFont(family=self.font_family, size=15),
            fg_color="#F0F2F6",
            hover_color="#E2E8F0",
            text_color=self.color_primary,
            border_width=1,
            border_color=self.color_border,
            anchor="w",
            height=36,
            corner_radius=8,
            command=self.toggle_column_settings
        )
        self.btn_toggle_cols.pack(fill="x", padx=8, pady=4)
        add_tooltip(self.btn_toggle_cols, "คลิกเพื่อเปิด/ปิด การตั้งค่าตำแหน่งคอลัมน์และแถวเริ่มต้น (มาตรฐาน: A, B, E, G, L, M, Q, แถว 2)")

        self.frame_cols_body = ctk.CTkFrame(self.card_cols, fg_color="transparent")

        lbl_cols_hint = ctk.CTkLabel(
            self.frame_cols_body,
            text="* ปรับตำแหน่งคอลัมน์ตามแบบฟอร์มของโครงการ (มาตรฐาน A-Q, เริ่มแถว 2)",
            font=self.font_util,
            text_color=self.color_text_muted
        )
        lbl_cols_hint.pack(anchor="w", padx=8, pady=(0, 4))

        col_inputs_frame = ctk.CTkFrame(self.frame_cols_body, fg_color=self.color_subtle_surface, corner_radius=8, border_width=1, border_color=self.color_border)
        col_inputs_frame.pack(fill="x", padx=6, pady=(0, 6))
        for col_i in range(4):
            col_inputs_frame.grid_columnconfigure(col_i, weight=1)

        # แถว 1: รหัส, ชื่อ, สแกนดิบ, ประเภทลา
        lbl_c_emp = ctk.CTkLabel(col_inputs_frame, text="รหัส", font=self.font_util, text_color=self.color_text_primary)
        lbl_c_emp.grid(row=0, column=0, pady=(4, 1))
        self.entry_col_emp = ctk.CTkEntry(col_inputs_frame, font=self.font_btn, width=54, height=34, corner_radius=6, border_width=1, border_color=self.color_border, fg_color=self.color_card_bg, text_color=self.color_text_primary, justify="center")
        self.entry_col_emp.insert(0, "A")
        self.entry_col_emp.grid(row=1, column=0, pady=(0, 4))

        lbl_c_name = ctk.CTkLabel(col_inputs_frame, text="ชื่อ", font=self.font_util, text_color=self.color_text_primary)
        lbl_c_name.grid(row=0, column=1, pady=(4, 1))
        self.entry_col_name = ctk.CTkEntry(col_inputs_frame, font=self.font_btn, width=54, height=34, corner_radius=6, border_width=1, border_color=self.color_border, fg_color=self.color_card_bg, text_color=self.color_text_primary, justify="center")
        self.entry_col_name.insert(0, "B")
        self.entry_col_name.grid(row=1, column=1, pady=(0, 4))

        lbl_c_scan = ctk.CTkLabel(col_inputs_frame, text="สแกน", font=self.font_util, text_color=self.color_text_primary)
        lbl_c_scan.grid(row=0, column=2, pady=(4, 1))
        self.entry_col_scan = ctk.CTkEntry(col_inputs_frame, font=self.font_btn, width=54, height=34, corner_radius=6, border_width=1, border_color=self.color_border, fg_color=self.color_card_bg, text_color=self.color_text_primary, justify="center")
        self.entry_col_scan.insert(0, "E")
        self.entry_col_scan.grid(row=1, column=2, pady=(0, 4))

        lbl_c_leave = ctk.CTkLabel(col_inputs_frame, text="วันลา", font=self.font_util, text_color=self.color_text_primary)
        lbl_c_leave.grid(row=0, column=3, pady=(4, 1))
        self.entry_col_leave = ctk.CTkEntry(col_inputs_frame, font=self.font_btn, width=54, height=34, corner_radius=6, border_width=1, border_color=self.color_border, fg_color=self.color_card_bg, text_color=self.color_text_primary, justify="center")
        self.entry_col_leave.insert(0, "G")
        self.entry_col_leave.grid(row=1, column=3, pady=(0, 4))

        # แถว 2: เข้า, ออก, โค้ด, เริ่มแถว
        lbl_c_in = ctk.CTkLabel(col_inputs_frame, text="เวลาเข้า", font=self.font_util, text_color=self.color_text_primary)
        lbl_c_in.grid(row=2, column=0, pady=(2, 1))
        self.entry_col_in = ctk.CTkEntry(col_inputs_frame, font=self.font_btn, width=54, height=34, corner_radius=6, border_width=1, border_color=self.color_border, fg_color=self.color_card_bg, text_color=self.color_text_primary, justify="center")
        self.entry_col_in.insert(0, "L")
        self.entry_col_in.grid(row=3, column=0, pady=(0, 4))

        lbl_c_out = ctk.CTkLabel(col_inputs_frame, text="เวลาออก", font=self.font_util, text_color=self.color_text_primary)
        lbl_c_out.grid(row=2, column=1, pady=(2, 1))
        self.entry_col_out = ctk.CTkEntry(col_inputs_frame, font=self.font_btn, width=54, height=34, corner_radius=6, border_width=1, border_color=self.color_border, fg_color=self.color_card_bg, text_color=self.color_text_primary, justify="center")
        self.entry_col_out.insert(0, "M")
        self.entry_col_out.grid(row=3, column=1, pady=(0, 4))

        lbl_c_code = ctk.CTkLabel(col_inputs_frame, text="รหัสย่อ", font=self.font_util, text_color=self.color_text_primary)
        lbl_c_code.grid(row=2, column=2, pady=(2, 1))
        self.entry_col_code = ctk.CTkEntry(col_inputs_frame, font=self.font_btn, width=54, height=34, corner_radius=6, border_width=1, border_color=self.color_border, fg_color=self.color_card_bg, text_color=self.color_text_primary, justify="center")
        self.entry_col_code.insert(0, "Q")
        self.entry_col_code.grid(row=3, column=2, pady=(0, 4))

        lbl_c_row = ctk.CTkLabel(col_inputs_frame, text="แถวเริ่ม", font=self.font_util, text_color=self.color_text_primary)
        lbl_c_row.grid(row=2, column=3, pady=(2, 1))
        self.entry_start_row = ctk.CTkEntry(col_inputs_frame, font=self.font_btn, width=54, height=34, corner_radius=6, border_width=1, border_color=self.color_border, fg_color=self.color_card_bg, text_color=self.color_text_primary, justify="center")
        self.entry_start_row.insert(0, "2")
        self.entry_start_row.grid(row=3, column=3, pady=(0, 4))

        col_btn_box = ctk.CTkFrame(self.frame_cols_body, fg_color="transparent")
        col_btn_box.pack(fill="x", padx=6, pady=(0, 4))

        btn_save_cols = ctk.CTkButton(
            col_btn_box,
            text="บันทึกคอลัมน์",
            font=self.font_sm,
            fg_color=self.color_emerald,
            hover_color=self.color_emerald_hover,
            text_color="#FFFFFF",
            height=34,
            corner_radius=6,
            command=self.save_column_settings_explicit
        )
        btn_save_cols.pack(side="left", fill="x", expand=True, padx=(0, 4))

        btn_reset_cols = ctk.CTkButton(
            col_btn_box,
            text="คืนค่ามาตรฐาน",
            font=self.font_sm,
            fg_color=("#F0F2F6", "#2D3542"),
            hover_color=("#E2E8F0", "#3B4658"),
            text_color=self.color_primary,
            border_width=1,
            border_color=self.color_border,
            height=34,
            corner_radius=6,
            command=self.reset_column_defaults
        )
        btn_reset_cols.pack(side="left", fill="x", expand=True)

        for entry_w in [self.entry_col_emp, self.entry_col_name, self.entry_col_scan,
                        self.entry_col_leave, self.entry_col_in, self.entry_col_out,
                        self.entry_col_code, self.entry_start_row]:
            entry_w.bind("<KeyRelease>", lambda e: self.save_current_settings())
            entry_w.bind("<FocusOut>", lambda e: self.save_current_settings())

        # Dual-Channel Auto-Update Setting Box (GitHub + Google Drive)
        repo_bar = ctk.CTkFrame(self.frame_cols_body, fg_color=self.color_subtle_surface, corner_radius=8, border_width=1, border_color=self.color_border)
        repo_bar.pack(fill="x", padx=6, pady=(4, 6))
        row_gh_set = ctk.CTkFrame(repo_bar, fg_color="transparent")
        row_gh_set.pack(fill="x", padx=6, pady=(4, 2))
        lbl_gh_repo = ctk.CTkLabel(row_gh_set, text="GitHub:", width=88, anchor="w", font=self.font_util, text_color=self.color_text_primary)
        lbl_gh_repo.pack(side="left", padx=(2, 4))
        self.entry_github_repo = ctk.CTkEntry(row_gh_set, font=self.font_sm, height=38, corner_radius=6, border_width=1, border_color=self.color_border, fg_color=self.color_card_bg, text_color=self.color_text_primary)
        self.entry_github_repo.insert(0, self.github_repo)
        self.entry_github_repo.pack(side="left", fill="x", expand=True, padx=4)

        row_gd_set = ctk.CTkFrame(repo_bar, fg_color="transparent")
        row_gd_set.pack(fill="x", padx=6, pady=(2, 4))
        lbl_repo = ctk.CTkLabel(row_gd_set, text="Google Drive:", width=88, anchor="w", font=self.font_util, text_color=self.color_text_primary)
        lbl_repo.pack(side="left", padx=(2, 4))
        self.entry_gdrive_source = ctk.CTkEntry(row_gd_set, font=self.font_sm, height=38, corner_radius=6, border_width=1, border_color=self.color_border, fg_color=self.color_card_bg, text_color=self.color_text_primary)
        self.entry_gdrive_source.insert(0, self.gdrive_source)
        self.entry_gdrive_source.pack(side="left", fill="x", expand=True, padx=4)
        btn_save_repo = ctk.CTkButton(row_gd_set, text="บันทึก", font=self.font_sm, fg_color=self.color_primary, hover_color=self.color_primary_hover, text_color="#FFFFFF", height=38, width=76, corner_radius=8, command=self.save_gdrive_source_from_entry)
        btn_save_repo.pack(side="left", padx=(0, 2))

        # ACTION CENTER BENTO (ศูนย์ปฏิบัติการหลักแบบโมเดิร์นเบนโตะ ขนาดตัวหนังสือใหญ่เดิม)
        self.card_actions = ctk.CTkFrame(
            self.col_right,
            corner_radius=12,
            fg_color=self.color_card_bg,
            border_width=1,
            border_color=self.color_border
        )
        self.card_actions.pack(fill="x", pady=(0, 6))

        # Row 1: Status & Log Ticker (แยกแถวเดี่ยว ไม่เบียดกับปุ่ม ขนาด 16 pt)
        hint_box = ctk.CTkFrame(
            self.card_actions,
            fg_color=self.color_subtle_surface,
            corner_radius=7,
            height=30
        )
        hint_box.pack(fill="x", padx=10, pady=(8, 4))

        self.lbl_act_hint = ctk.CTkLabel(
            hint_box,
            text="📌 ระบบพร้อมทำงาน • แนะนำให้กด Pre-Check Preview",
            font=self.font_sm,
            text_color=self.color_text_muted,
            anchor="w"
        )
        self.lbl_act_hint.pack(side="left", padx=8, fill="x", expand=True)

        # Row 2: 3 Quick Utility Bento Pills (ขนาด 17 pt ชัดเจน)
        util_box = ctk.CTkFrame(self.card_actions, fg_color="transparent")
        util_box.pack(fill="x", padx=10, pady=(2, 6))
        util_box.grid_columnconfigure(0, weight=1)
        util_box.grid_columnconfigure(1, weight=1)
        util_box.grid_columnconfigure(2, weight=1)

        self.btn_activity_history = ctk.CTkButton(
            util_box,
            text="📋 ประวัติ",
            font=ctk.CTkFont(family=self.font_family_bold, size=17, weight="bold"),
            fg_color=("#F1F5F9", "#2D3542"),
            hover_color=("#E2E8F0", "#3B4758"),
            text_color=self.color_text_primary,
            border_width=1,
            border_color=self.color_border,
            height=34,
            corner_radius=7,
            command=self.open_activity_history
        )
        self.btn_activity_history.grid(row=0, column=0, sticky="ew", padx=(0, 3))
        add_tooltip(self.btn_activity_history, "เปิดหน้าต่างบันทึกประวัติการทำงานของระบบ (Activity History Log)")

        self.btn_open_report = ctk.CTkButton(
            util_box,
            text="📄 รายงานตรวจสอบ",
            font=ctk.CTkFont(family=self.font_family_bold, size=17, weight="bold"),
            fg_color=("#F1F5F9", "#2D3542"),
            hover_color=("#DCFCE7", "#1E6545"),
            text_color=self.color_emerald,
            border_width=1,
            border_color=self.color_border,
            height=34,
            corner_radius=7,
            state="disabled",
            command=self.open_audit_report
        )
        self.btn_open_report.grid(row=0, column=1, sticky="ew", padx=3)
        add_tooltip(self.btn_open_report, "เปิดไฟล์รายงานตรวจสอบ (Audit Report) สรุปรายการทั้งหมดที่อัปเดต")

        self.btn_open_folder = ctk.CTkButton(
            util_box,
            text="📁 โฟลเดอร์",
            font=ctk.CTkFont(family=self.font_family_bold, size=17, weight="bold"),
            fg_color=("#F1F5F9", "#2D3542"),
            hover_color=("#EFF6FF", "#1E3A8A"),
            text_color=self.color_primary,
            border_width=1,
            border_color=self.color_border,
            height=34,
            corner_radius=7,
            state="disabled",
            command=self.open_result_folder
        )
        self.btn_open_folder.grid(row=0, column=2, sticky="ew", padx=(3, 0))
        add_tooltip(self.btn_open_folder, "เปิดโฟลเดอร์ที่เก็บไฟล์ผลลัพธ์ใน File Explorer")

        # Row 3: 2 Primary Action Execution CTAs (ขนาดใหญ่ 22 pt คมชัดเต็มตา)
        act_box = ctk.CTkFrame(self.card_actions, fg_color="transparent")
        act_box.pack(fill="x", padx=10, pady=(2, 8))
        act_box.grid_columnconfigure(0, weight=1)
        act_box.grid_columnconfigure(1, weight=1)

        self.btn_preview = ctk.CTkButton(
            act_box,
            text="👁️ Pre-Check Preview",
            font=self.font_btn,
            fg_color=("#EFF6FF", "#1E2B4C"),
            hover_color=("#DBEAFE", "#2563EB"),
            text_color=self.color_primary,
            border_width=1.5,
            border_color=("#93C5FD", "#2563EB"),
            height=48,
            corner_radius=10,
            command=self.open_preview
        )
        self.btn_preview.grid(row=0, column=0, sticky="ew", padx=(0, 4))
        add_tooltip(self.btn_preview, "จำลองการประมวลผลเพื่อตรวจสอบรายการแก้ไขทุกจุดแบบละเอียดก่อนบันทึกลงไฟล์จริง")

        self.btn_process = ctk.CTkButton(
            act_box,
            text="▶ เริ่มประมวลผลทันที",
            font=self.font_cta,
            fg_color=self.color_emerald,
            hover_color=self.color_emerald_hover,
            text_color="#FFFFFF",
            height=48,
            corner_radius=10,
            command=self.start_processing_thread
        )
        self.btn_process.grid(row=0, column=1, sticky="ew", padx=(4, 0))
        add_tooltip(self.btn_process, "เริ่มประมวลผล นำข้อมูลการลาและเวลาทำงานมาบันทึกลงไฟล์ STAFF TIME ทันที")

        # Compatibility dummy labels
        self.lbl_precheck_main = ctk.CTkLabel(self.col_right)
        self.lbl_precheck_input = ctk.CTkLabel(self.col_right)
        self.lbl_precheck_ready = ctk.CTkLabel(self.col_right)

        # CARD 4: ⚡ บันทึกการทำงานสด (Live Activity Feed & Status Console)
        # เติมเต็มพื้นที่ว่างด้านล่างของ Col B ให้สมดุล แน่นหนา เห็นสถานะสดได้ทันทีบนหน้าจอหลัก
        self.card_live_stream = ctk.CTkFrame(
            self.col_right,
            fg_color=self.color_card_bg,
            border_width=1.5,
            border_color=self.color_border,
            corner_radius=12
        )
        self.card_live_stream.pack(fill="both", expand=True, pady=(0, 6))

        feed_hdr = ctk.CTkFrame(self.card_live_stream, fg_color="transparent")
        feed_hdr.pack(fill="x", padx=12, pady=(8, 4))

        lbl_feed_badge = ctk.CTkLabel(
            feed_hdr,
            text="⚡ LIVE",
            font=ctk.CTkFont(family=self.font_family_bold, size=14),
            fg_color=("#DCFCE7", "#14532D"),
            text_color=self.color_emerald,
            corner_radius=6,
            height=24,
            padx=8
        )
        lbl_feed_badge.pack(side="left", padx=(0, 8))

        lbl_feed_title = ctk.CTkLabel(
            feed_hdr,
            text="บันทึกกิจกรรมระบบแบบเรียลไทม์ (Live Activity Feed)",
            font=ctk.CTkFont(family=self.font_family_bold, size=18, weight="bold"),
            text_color=self.color_text_primary
        )
        lbl_feed_title.pack(side="left")

        btn_feed_history = ctk.CTkButton(
            feed_hdr,
            text="🔍 ดูประวัติเต็ม",
            font=ctk.CTkFont(family=self.font_family, size=14),
            fg_color=self.color_subtle_surface,
            hover_color=("#E2E8F0", "#334155"),
            text_color=self.color_primary,
            border_width=1,
            border_color=self.color_border_subtle,
            width=90,
            height=26,
            corner_radius=6,
            command=self.open_activity_history
        )
        btn_feed_history.pack(side="right")
        add_tooltip(btn_feed_history, "เปิดหน้าต่างประวัติการทำงานแบบขยายเต็ม (Activity History Viewer)")

        self.txt_live_feed = ctk.CTkTextbox(
            self.card_live_stream,
            font=ctk.CTkFont(family=self.font_family, size=15),
            fg_color=self.color_subtle_surface,
            text_color=self.color_text_primary,
            corner_radius=8,
            border_width=1,
            border_color=self.color_border_subtle,
            height=140,
            wrap="word"
        )
        self.txt_live_feed.pack(fill="both", expand=True, padx=10, pady=(0, 8))


        # =============================================================
        # 2C. คอลัมน์ขวาสุด (COLUMN C): ลำดับขั้นตอนแนวตั้ง (Bento Stepper Rail 185px ตัวหนังสือใหญ่เดิม 20pt/18pt)
        # =============================================================
        self.stepper_rail = ctk.CTkFrame(
            self.split_container,
            width=185,
            corner_radius=12,
            fg_color=self.color_card_bg,
            border_width=1,
            border_color=self.color_border
        )
        self.stepper_rail.grid(row=0, column=2, sticky="nsew", padx=(6, 0), pady=0)
        self.stepper_rail.pack_propagate(False)

        st_hdr = ctk.CTkFrame(self.stepper_rail, fg_color="transparent")
        st_hdr.pack(fill="x", padx=10, pady=(10, 2))

        lbl_rail_t = ctk.CTkLabel(
            st_hdr,
            text="📌 ขั้นตอนทำงาน",
            font=ctk.CTkFont(family=self.font_family_bold, size=18, weight="bold"),
            text_color=self.color_text_primary
        )
        lbl_rail_t.pack(anchor="w")

        lbl_rail_sub = ctk.CTkLabel(
            st_hdr,
            text="Workflow Stepper",
            font=ctk.CTkFont(family=self.font_family, size=13),
            text_color=self.color_text_muted
        )
        lbl_rail_sub.pack(anchor="w")

        self.lbl_progress_status = ctk.CTkLabel(
            self.stepper_rail,
            text="⚪ รอเริ่มงาน (0%)",
            font=self.font_sm,
            text_color=self.color_text_muted
        )
        self.lbl_progress_status.pack(anchor="w", padx=10, pady=(2, 2))

        self.progress_bar = ctk.CTkProgressBar(
            self.stepper_rail,
            height=6,
            corner_radius=3,
            progress_color=self.color_emerald,
            fg_color=("#E5E7EB", "#2D3542")
        )
        self.progress_bar.set(0.0)
        self.progress_bar.pack(fill="x", padx=10, pady=(2, 6))

        # Vertical Step Cards (ขนาดใหญ่เดิม 20 pt bold และ 18 pt ชัดเจน)
        self.step_cards = {}
        self.step_labels = {}
        self.step_sublabels = {}

        steps_def = [
            (1, "① แฟ้มหลัก", "STAFF TIME"),
            (2, "② ข้อมูลนำเข้า", "วันลา/ใบแจ้ง"),
            (3, "③ กำหนดคอลัมน์", "ผัง A–Q"),
            (4, "④ โหมดบันทึก", "สร้างใหม่"),
            (5, "⑤ Pre-Check", "พรีวิวตรวจ"),
            (6, "⑥ ประมวลผล", "บันทึกเวลา")
        ]

        for num, title, subtitle in steps_def:
            card = ctk.CTkFrame(
                self.stepper_rail,
                fg_color=("#F3F5F9", "#222731"),
                corner_radius=8,
                border_width=1,
                border_color=("#E2E7EF", "#384252"),
                height=48
            )
            card.pack(fill="x", padx=6, pady=3)
            card.pack_propagate(False)

            lbl_t = ctk.CTkLabel(card, text=title, font=self.font_step_title, text_color=self.color_text_primary, anchor="w")
            lbl_t.pack(anchor="w", padx=8, pady=(2, 0))

            lbl_sub = ctk.CTkLabel(card, text=f"○ {subtitle}", font=self.font_step_sub, text_color=self.color_text_secondary, anchor="w")
            lbl_sub.pack(anchor="w", padx=8, pady=(0, 2))

            self.step_cards[num] = card
            self.step_labels[num] = lbl_t
            self.step_sublabels[num] = lbl_sub
        # -------------------------------------------------------------
        # 3. แถบล่างสุดแสดงเครดิตผู้พัฒนาและเบอร์ติดต่อ (Slim macOS Light Footer Bar)
        # -------------------------------------------------------------
        footer_bar = ctk.CTkFrame(self.root, fg_color=self.color_canvas, border_width=1, border_color=self.color_border_subtle, corner_radius=0, height=36)
        footer_bar.grid(row=3, column=0, sticky="ew")
        footer_bar.grid_columnconfigure(0, weight=1)
        footer_bar.grid_columnconfigure(1, weight=1)

        lbl_footer_left = ctk.CTkLabel(
            footer_bar,
            text="CNT STAFF TIME AUTOMATION SUITE 2026  •  CHRISTIANI & NIELSEN (THAI) PCL.  •  BY WERAWAT THAMRONGDULLAPARK",
            font=ctk.CTkFont(family=self.font_family, size=14),
            text_color="#8E8E93"
        )
        lbl_footer_left.grid(row=0, column=0, sticky="w", padx=16, pady=4)

        lbl_footer_right = ctk.CTkLabel(
            footer_bar,
            text="📞 แจ้งปัญหา / ติดต่อผู้พัฒนา: 063-960-4230",
            font=ctk.CTkFont(family=self.font_family_bold, size=14),
            text_color=self.color_primary
        )
        lbl_footer_right.grid(row=0, column=1, sticky="e", padx=16, pady=4)
        add_tooltip(lbl_footer_right, "โทรศัพท์ติดต่อสอบถามการใช้งาน หรือแจ้งปัญหาโปรแกรม: 063-960-4230 (คุณวีรวัช)")

        self.log("✅ ระบบพร้อมทำงาน — กรุณาเลือกไฟล์หลัก STAFF TIME เพื่อเริ่มต้น")
        self.log("💡 คำแนะนำ: กด 'Pre-Check Preview' เพื่อดูผลลัพธ์จำลองก่อนบันทึกจริงได้ตลอดเวลา")
        self.log("📞 กรณีพบปัญหาการใช้งาน ติดต่อ: 063-960-4230 (คุณวีรวัช)")

    def copy_log_to_clipboard(self):
        """คัดลอกข้อความ Log ทั้งหมดลงใน Windows Clipboard"""
        try:
            if self.log_entries:
                content = "\n".join([f"[{ts}] [{lvl}] {msg}" for ts, lvl, msg in self.log_entries])
                self.root.clipboard_clear()
                self.root.clipboard_append(content)
                self.show_toast("📋 คัดลอกประวัติการทำงานทั้งหมดเรียบร้อยแล้ว", "success")
            else:
                self.show_toast("ยังไม่มีบันทึกประวัติการทำงาน", "warning")
        except Exception as e:
            self.show_toast(f"ไม่สามารถคัดลอกได้: {e}", "error")

    def open_activity_history(self):
        """เปิดหน้าต่างประวัติการทำงานของระบบ (Activity History Log Viewer)"""
        if hasattr(self, 'activity_dialog') and self.activity_dialog and self.activity_dialog.winfo_exists():
            self.activity_dialog.lift()
            self.activity_dialog.focus_force()
            return
        self.activity_dialog = ActivityHistoryDialog(self.root, log_entries=self.log_entries, icon_path=self.icon_path)

    def clear_main(self):
        if hasattr(self, 'txt_main'):
            self.txt_main.delete(0, 'end')
        self.save_current_settings()
        self._refresh_file_ui()
        self.log("ล้างการเลือกแฟ้มหลัก STAFF TIME")

    def clear_appr(self):
        if hasattr(self, 'txt_appr'):
            self.txt_appr.delete(0, 'end')
        self.save_current_settings()
        self._refresh_file_ui()
        self.log("ล้างการเลือกไฟล์วันลาอนุมัติ")

    def clear_att(self):
        if hasattr(self, 'txt_att'):
            self.txt_att.delete(0, 'end')
        self.save_current_settings()
        self._refresh_file_ui()
        self.log("ล้างการเลือกไฟล์ใบแจ้งเวลาทำงาน")

    def on_save_mode_selected(self):
        sm = self.save_mode_var.get()
        if sm == "overwrite_no_backup":
            self.log("⚠️ ผู้ใช้เลือกโหมด: บันทึกทับไฟล์เดิมโดยตรง (ไม่สร้าง Backup)")
        elif sm == "overwrite":
            self.log("💾 ผู้ใช้เลือกโหมด: บันทึกทับไฟล์เดิม พร้อมสร้าง Backup")
        else:
            self.log("📁 ผู้ใช้เลือกโหมด: บันทึกเป็นไฟล์ใหม่")
        self.save_current_settings()
        self.update_save_dest_preview()
        self.update_precheck_center()
        self.update_workflow_stepper()

    def update_save_dest_preview(self):
        if not hasattr(self, 'lbl_save_dest_preview'):
            return
        main_p = self.txt_main.get().strip() if hasattr(self, 'txt_main') else ""
        sm = self.save_mode_var.get() if hasattr(self, 'save_mode_var') else "overwrite"

        if not main_p:
            self.lbl_save_dest_preview.configure(
                text="ปลายทาง: รอเลือกไฟล์หลัก STAFF TIME...",
                text_color=self.color_text_muted
            )
            return

        base_name = os.path.basename(main_p)
        name_only, ext_only = os.path.splitext(base_name)

        if sm == "new_file":
            self.lbl_save_dest_preview.configure(
                text=f"📁 บันทึกไฟล์ใหม่: {name_only}_updated_วันที่เวลา{ext_only}\n(ไฟล์ต้นฉบับปลอดภัย ไม่ถูกแก้ไขใดๆ)",
                text_color=("#0284C7", "#38BDF8")
            )
        elif sm == "overwrite":
            self.lbl_save_dest_preview.configure(
                text=f"💾 บันทึกไฟล์จริงชื่อเดิม: {base_name}\n(สำรองต้นฉบับไว้ที่: Backup_STAFF_TIME\\{name_only}_backup_วันที่เวลา{ext_only})",
                text_color=("#16865C", "#34D399")
            )
        elif sm == "overwrite_no_backup":
            self.lbl_save_dest_preview.configure(
                text=f"⚠️ บันทึกทับไฟล์เดิมโดยตรง: {base_name}\n(ไม่สร้าง Backup • ระบบ Safe Staging คุ้มครองความปลอดภัย)",
                text_color=("#DC2626", "#F87171")
            )

    def update_precheck_center(self):
        if not hasattr(self, 'lbl_precheck_main'):
            return
        main_p = self.txt_main.get().strip() if hasattr(self, 'txt_main') else ""
        appr_p = self.txt_appr.get().strip() if hasattr(self, 'txt_appr') else ""
        att_p = self.txt_att.get().strip() if hasattr(self, 'txt_att') else ""

        has_main = bool(main_p and os.path.exists(main_p))
        has_appr = bool(appr_p and os.path.exists(appr_p))
        has_att = bool(att_p and os.path.exists(att_p))

        # 1. Main File Status
        if has_main:
            m_name = os.path.basename(main_p)
            try:
                m_size = format_file_size(os.path.getsize(main_p))
            except Exception:
                m_size = ""
            self.lbl_precheck_main.configure(
                text=f"✓ แฟ้มหลักพร้อม: {m_name} ({m_size})",
                text_color=("#16865C", "#34D399")
            )
        else:
            self.lbl_precheck_main.configure(
                text="○ รอระบุแฟ้มหลัก STAFF TIME (.xlsx, .xlsm)",
                text_color=self.color_text_muted
            )

        # 2. Input Files Status
        if has_appr and has_att:
            self.lbl_precheck_input.configure(
                text="✓ ข้อมูลนำเข้าครบถ้วน: วันลาอนุมัติ + ใบแจ้งเวลาทำงาน",
                text_color=("#16865C", "#34D399")
            )
        elif has_appr:
            self.lbl_precheck_input.configure(
                text="✓ ข้อมูลนำเข้า: วันลาอนุมัติ (CNTIWEB) พร้อมใช้งาน",
                text_color=("#16865C", "#34D399")
            )
        elif has_att:
            self.lbl_precheck_input.configure(
                text="✓ ข้อมูลนำเข้า: ใบแจ้งเวลาทำงาน พร้อมใช้งาน",
                text_color=("#16865C", "#34D399")
            )
        else:
            self.lbl_precheck_input.configure(
                text="○ รอเลือกข้อมูลนำเข้า (วันลาอนุมัติ หรือ ใบแจ้งเวลา)",
                text_color=self.color_text_muted
            )

        # 3. Overall Readiness
        if has_main and (has_appr or has_att):
            if getattr(self, 'precheck_done', False):
                self.lbl_precheck_ready.configure(
                    text="🟢 ผ่านการตรวจสอบ Pre-Check แล้ว • พร้อมประมวลผล",
                    text_color=("#16865C", "#34D399")
                )
            else:
                self.lbl_precheck_ready.configure(
                    text="🔵 ข้อมูลพร้อมเริ่มประมวลผล (แนะนำกด Pre-Check Preview ก่อน)",
                    text_color=("#2563EB", "#60A5FA")
                )
        else:
            self.lbl_precheck_ready.configure(
                text="⚪ รอความพร้อมของแหล่งข้อมูลนำเข้า",
                text_color=self.color_text_muted
            )

    def on_window_resize(self, event):
        """จัดการการปรับขยายหน้าต่างแบบ Responsive Adaptive Bento (Compact, Standard, Wide)"""
        if event.widget != self.root:
            return
        w = event.width
        mode = "standard"
        if w < 1120:
            mode = "compact"
        elif w > 1460:
            mode = "wide"

        if mode != getattr(self, "current_layout_mode", None):
            self.current_layout_mode = mode
            self._apply_adaptive_layout(mode)

    def _apply_adaptive_layout(self, mode):
        if not hasattr(self, 'split_container'):
            return
        try:
            if hasattr(self, 'stepper_rail'):
                if mode == "compact":
                    self.stepper_rail.configure(width=220)
                    self.split_container.grid_columnconfigure(1, minsize=220)
                else:
                    self.stepper_rail.configure(width=250)
                    self.split_container.grid_columnconfigure(1, minsize=250)
            self.split_container.grid_columnconfigure(0, weight=1)
        except Exception:
            pass

    def _analyze_and_show_main_file(self, filepath):
        """วิเคราะห์ข้อมูลโครงสร้างจากไฟล์ Excel (รอบการทำงาน, สายได้ 5 นาที, โครงการ, ชีท)"""
        try:
            from cntiweb_sync import extract_project_info_from_staff_time
            info = extract_project_info_from_staff_time(filepath)
            proj_name = info.get('project_name', '')
            dept = info.get('dept_code', '')
            s_date = info.get('start_date', '')
            e_date = info.get('end_date', '')
            cycle_str = f"{s_date} ถึง {e_date}" if (s_date and e_date) else ""
            work_rule_desc = info.get('work_rule_desc', '')

            sheet_cnt = info.get('sheet_count', 0)
            if not sheet_cnt:
                import openpyxl
                wb = openpyxl.load_workbook(filepath, read_only=True)
                sheet_cnt = sum(1 for s in wb.sheetnames if re.match(r'^\d{1,2}[\.\-]\d{1,2}[\.\-]\d{2,4}$', s.strip()))
                wb.close()

            if hasattr(self, 'card_file_main') and hasattr(self.card_file_main, 'show_analysis'):
                self.card_file_main.show_analysis(
                    project_name=proj_name,
                    dept_code=dept,
                    cycle_str=cycle_str,
                    sheet_count=sheet_cnt,
                    work_rule_desc=work_rule_desc
                )
        except Exception:
            if hasattr(self, 'card_file_main') and hasattr(self.card_file_main, 'show_analysis'):
                self.card_file_main.show_analysis()

    def _refresh_file_ui(self):
        """อัปเดตการแสดงผล Smart File Cards, Pre-Check Center และ Workflow Stepper ตามสถานะไฟล์จริง"""
        # 1. STAFF TIME File
        main_p = self.txt_main.get().strip() if hasattr(self, 'txt_main') else ""
        if main_p and os.path.exists(main_p):
            self.card_file_main.set_file(main_p, "พร้อมประมวลผล")
            self._analyze_and_show_main_file(main_p)
        else:
            self.card_file_main.clear_file()

        # 2. Approved Leave File
        appr_p = self.txt_appr.get().strip() if hasattr(self, 'txt_appr') else ""
        if appr_p and os.path.exists(appr_p):
            self.card_file_appr.set_file(appr_p, "พร้อมใช้งาน")
        else:
            self.card_file_appr.clear_file()

        # 3. Attendance File
        att_p = self.txt_att.get().strip() if hasattr(self, 'txt_att') else ""
        if att_p and os.path.exists(att_p):
            self.card_file_att.set_file(att_p, "พร้อมใช้งาน")
        else:
            self.card_file_att.clear_file()

        self.update_save_dest_preview()
        self.update_precheck_center()
        self.update_workflow_stepper()

    def update_workflow_stepper(self):
        """อัปเดตสถานะและสีของ 6 ขั้นตอนใน Workflow Stepper แบบ Real-Time"""
        try:
            main_p = self.txt_main.get().strip() if hasattr(self, 'txt_main') else ""
            has_main = bool(main_p and os.path.exists(main_p))

            appr_p = self.txt_appr.get().strip() if hasattr(self, 'txt_appr') else ""
            att_p = self.txt_att.get().strip() if hasattr(self, 'txt_att') else ""
            has_appr = bool(appr_p and os.path.exists(appr_p))
            has_att = bool(att_p and os.path.exists(att_p))
            has_inputs = has_appr or has_att

            # Step 1
            if has_main:
                self._set_step_status(1, "completed", "✓ พร้อมใช้งาน")
            else:
                self._set_step_status(1, "waiting", "○ รอเลือกไฟล์")

            # Step 2
            if has_inputs:
                cnt = (1 if has_appr else 0) + (1 if has_att else 0)
                self._set_step_status(2, "completed", f"✓ {cnt} แหล่งข้อมูล")
            else:
                self._set_step_status(2, "waiting", "○ รอเลือกไฟล์")

            # Step 3
            self._set_step_status(3, "completed", "✓ กำหนดแล้ว")

            # Step 4
            sm = self.save_mode_var.get() if hasattr(self, 'save_mode_var') else "new_file"
            if sm == "new_file":
                sm_lbl = "✓ ไฟล์ใหม่"
            elif sm == "overwrite":
                sm_lbl = "✓ บันทึกทับ+Backup"
            else:
                sm_lbl = "⚠️ บันทึกทับโดยตรง"
            self._set_step_status(4, "completed", sm_lbl)

            # Step 5
            if getattr(self, 'precheck_done', False):
                self._set_step_status(5, "completed", "✓ ตรวจแล้ว")
            elif has_main and has_inputs:
                self._set_step_status(5, "ready", "● พร้อมตรวจ")
            else:
                self._set_step_status(5, "waiting", "○ รอดำเนินการ")

            # Step 6
            if getattr(self, 'is_processing', False):
                self._set_step_status(6, "active", "⏳ กำลังทำงาน")
            elif getattr(self, 'processing_done', False):
                self._set_step_status(6, "completed", "✓ สำเร็จ")
            elif has_main and has_inputs:
                self._set_step_status(6, "ready", "● พร้อมเริ่มงาน")
            else:
                self._set_step_status(6, "waiting", "○ รอดำเนินการ")
        except Exception:
            pass

    def _set_step_status(self, step_num, status, sub_text):
        if not hasattr(self, 'step_cards') or step_num not in self.step_cards:
            return
        card = self.step_cards[step_num]
        lbl_t = self.step_labels[step_num]
        lbl_sub = self.step_sublabels[step_num]

        status_styles = {
            "completed": {
                "card_fg": ("#EBFDF5", "#163326"),
                "border": ("#A7F3D0", "#1E6545"),
                "title_text": ("#065F46", "#A7F3D0"),
                "sub_text": ("#16865C", "#34D399")
            },
            "ready": {
                "card_fg": ("#EFF6FF", "#1E2B4C"),
                "border": ("#BFDBFE", "#2563EB"),
                "title_text": ("#1E40AF", "#93C5FD"),
                "sub_text": ("#2563EB", "#3B82F6")
            },
            "active": {
                "card_fg": ("#FEF3C7", "#3B2807"),
                "border": ("#FDE68A", "#D97706"),
                "title_text": ("#92400E", "#FDE68A"),
                "sub_text": ("#D97706", "#F59E0B")
            },
            "waiting": {
                "card_fg": ("#F3F5F9", "#222731"),
                "border": ("#E2E7EF", "#384252"),
                "title_text": self.color_text_primary,
                "sub_text": self.color_text_secondary
            },
            "error": {
                "card_fg": ("#FEF2F2", "#3B1111"),
                "border": ("#FECACA", "#DC2626"),
                "title_text": ("#991B1B", "#FCA5A5"),
                "sub_text": ("#DC2626", "#F87171")
            }
        }

        style = status_styles.get(status, status_styles["waiting"])
        card.configure(fg_color=style["card_fg"], border_color=style["border"])
        lbl_t.configure(text_color=style["title_text"])
        lbl_sub.configure(text=sub_text, text_color=style["sub_text"])

    def load_saved_settings(self):
        settings = load_app_settings()
        if not settings:
            return

        main_f = settings.get("main_file", "")
        if main_f and os.path.exists(main_f):
            self.txt_main.insert(0, main_f)
            self._auto_detect_columns_from_file(main_f)

        appr_f = settings.get("appr_file", "")
        if appr_f and os.path.exists(appr_f):
            self.txt_appr.insert(0, appr_f)

        att_f = settings.get("att_file", "")
        if att_f and os.path.exists(att_f):
            self.txt_att.insert(0, att_f)

        col_cfg = settings.get("col_config", {})
        if col_cfg:
            self.entry_col_emp.delete(0, 'end'); self.entry_col_emp.insert(0, col_cfg.get('emp_id_col', 'A'))
            self.entry_col_name.delete(0, 'end'); self.entry_col_name.insert(0, col_cfg.get('emp_name_col', 'B'))
            self.entry_col_scan.delete(0, 'end'); self.entry_col_scan.insert(0, col_cfg.get('scan_col', 'E'))
            self.entry_col_leave.delete(0, 'end'); self.entry_col_leave.insert(0, col_cfg.get('leave_type_col', 'G'))
            self.entry_col_in.delete(0, 'end'); self.entry_col_in.insert(0, col_cfg.get('checkin_col', 'L'))
            self.entry_col_out.delete(0, 'end'); self.entry_col_out.insert(0, col_cfg.get('checkout_col', 'M'))
            self.entry_col_code.delete(0, 'end'); self.entry_col_code.insert(0, col_cfg.get('leave_code_col', 'Q'))
            self.entry_start_row.delete(0, 'end'); self.entry_start_row.insert(0, str(col_cfg.get('start_row', '2')))

        sm = settings.get("save_mode", "overwrite")
        if sm in ["new_file", "overwrite", "overwrite_no_backup"]:
            self.save_mode_var.set(sm)

        # โหลดค่าสเกลตัวอักษรที่บันทึกไว้
        scale_val = settings.get("font_scale", "100%")
        if scale_val in ["100%", "115%", "125%"]:
            self.font_scale_var.set(scale_val)
            mapping = {"100%": 1.0, "115%": 1.15, "125%": 1.25}
            self._apply_font_scale(mapping.get(scale_val, 1.0))

        # โหลดค่าโหมดธีมที่บันทึกไว้
        theme_val = settings.get("theme_mode", "light")
        if theme_val in ["system", "light", "dark"]:
            mapping_disp = {"system": "💻 ระบบ", "light": "☀️ สว่าง", "dark": "🌙 มืด"}
            self.theme_mode_var.set(mapping_disp.get(theme_val, "☀️ สว่าง"))
            self.set_theme_mode(theme_val, save=False)

        self.gdrive_source = settings.get("gdrive_source") or DEFAULT_GDRIVE_SOURCE
        if hasattr(self, "entry_gdrive_source"):
            self.entry_gdrive_source.delete(0, 'end')
            self.entry_gdrive_source.insert(0, self.gdrive_source)

        self.github_repo = settings.get("github_repo") or DEFAULT_GITHUB_REPO
        if hasattr(self, "entry_github_repo"):
            self.entry_github_repo.delete(0, 'end')
            self.entry_github_repo.insert(0, self.github_repo)

        ch_val = str(settings.get("update_channel", "auto")).lower()
        self.update_channel = ch_val if ch_val in ("auto", "github", "gdrive") else "auto"

        self.skip_anomaly_sunday = bool(settings.get("skip_anomaly_sunday", True))
        self.skip_anomaly_holiday = bool(settings.get("skip_anomaly_holiday", True))

        saved_ui_mode = str(settings.get("ui_mode", "pro")).lower()
        self.set_ui_mode(saved_ui_mode if saved_ui_mode in ("guided", "pro") else "pro", save=False)

        self._refresh_file_ui()

    def save_current_settings(self):
        src_val = self.gdrive_source
        if hasattr(self, "entry_gdrive_source"):
            val = self.entry_gdrive_source.get().strip()
            if val:
                src_val = val
                self.gdrive_source = src_val
        gh_val = getattr(self, "github_repo", DEFAULT_GITHUB_REPO)
        if hasattr(self, "entry_github_repo"):
            val_gh = self.entry_github_repo.get().strip()
            if val_gh:
                gh_val = val_gh
                self.github_repo = gh_val
        data = {
            "main_file": self.txt_main.get().strip() if hasattr(self, 'txt_main') else "",
            "appr_file": self.txt_appr.get().strip() if hasattr(self, 'txt_appr') else "",
            "att_file": self.txt_att.get().strip() if hasattr(self, 'txt_att') else "",
            "save_mode": self.save_mode_var.get() if hasattr(self, 'save_mode_var') else "new_file",
            "gdrive_source": src_val,
            "github_repo": gh_val,
            "update_channel": getattr(self, "update_channel", "auto"),
            "skip_anomaly_sunday": getattr(self, "skip_anomaly_sunday", True),
            "skip_anomaly_holiday": getattr(self, "skip_anomaly_holiday", True),
            "col_config": self.get_column_config(),
            "font_scale": self.font_scale_var.get() if hasattr(self, 'font_scale_var') else "100%",
            "theme_mode": getattr(self, "theme_mode", "light"),
            "ui_mode": getattr(self, "ui_mode", "pro"),
        }
        save_app_settings(data)

    def on_ui_mode_changed(self, val):
        mode = "guided" if "ง่าย" in str(val) else "pro"
        self.set_ui_mode(mode, save=True)
        label = "โหมดง่าย (ทีละขั้น 6 ด่าน)" if mode == "guided" else "โหมดเต็ม"
        self.show_toast(f"สลับเป็น {label} เรียบร้อย", "info")

    def set_ui_mode(self, mode, save=True):
        """สลับหน้าจอระหว่าง 'โหมดง่าย (ทีละขั้นสำหรับผู้ใหญ่)' และ 'โหมดเต็ม' โดยคงไฟล์ที่เลือกไว้ครบ"""
        self.ui_mode = "guided" if mode == "guided" else "pro"
        if hasattr(self, "seg_ui_mode"):
            try:
                self.seg_ui_mode.set("🧭 โหมดง่าย" if self.ui_mode == "guided" else "⚙️ โหมดเต็ม")
                self._update_segmented_button_colors(self.seg_ui_mode, "🧭 โหมดง่าย" if self.ui_mode == "guided" else "⚙️ โหมดเต็ม")
            except Exception:
                pass

        if self.ui_mode == "guided":
            try:
                self.header_nav_bar.grid_remove()
                self.split_container.grid_remove()
                self.guided_wizard.grid(row=1, column=0, rowspan=2, sticky="nsew")
                self.guided_wizard.refresh_status(auto_jump=False)
            except Exception:
                pass
        else:
            try:
                self.guided_wizard.grid_remove()
                self.header_nav_bar.grid(row=1, column=0, sticky="ew")
                self.split_container.grid(row=2, column=0, sticky="nsew", padx=14, pady=(6, 4))
            except Exception:
                pass

        if save:
            self.save_current_settings()

    def _refresh_guided_wizard(self):
        if hasattr(self, "guided_wizard") and self.guided_wizard and getattr(self, "ui_mode", "pro") == "guided":
            try:
                self.guided_wizard.refresh_status(auto_jump=False)
            except Exception:
                pass

    def on_theme_mode_changed(self, val):
        """จัดการเมื่อผู้ใช้เปลี่ยนโหมดธีม [💻 ระบบ | ☀️ สว่าง | 🌙 มืด]"""
        mapping = {"💻 ระบบ": "system", "☀️ สว่าง": "light", "🌙 มืด": "dark", "ระบบ": "system", "สว่าง": "light", "มืด": "dark"}
        mode = mapping.get(val, "system")
        self.set_theme_mode(mode, save=True)
        self.show_toast(f"สลับโหมดการแสดงผลเป็น: {val}", "info")

    def set_theme_mode(self, mode, save=True):
        """เปลี่ยนโหมดการแสดงผลของโปรแกรม และอัปเดต Native Title Bar ของ Windows 11"""
        self.theme_mode = mode
        mapping_disp = {"system": "💻 ระบบ", "light": "☀️ สว่าง", "dark": "🌙 มืด"}
        disp = mapping_disp.get(mode, "💻 ระบบ")
        if hasattr(self, 'theme_mode_var'):
            self.theme_mode_var.set(disp)
        if hasattr(self, 'seg_theme'):
            try:
                self.seg_theme.set(disp)
            except Exception:
                pass

        if mode == "system":
            ctk.set_appearance_mode("System")
        elif mode == "dark":
            ctk.set_appearance_mode("Dark")
        else:
            ctk.set_appearance_mode("Light")
        if hasattr(self, "guided_wizard") and self.guided_wizard:
            try:
                self.guided_wizard.apply_theme()
            except Exception:
                pass

        apply_windows_titlebar_theme(self.root, mode)
        self._refresh_theme_ui()
        if save:
            self.save_current_settings()

    def _refresh_theme_ui(self):
        """รีเฟรชการแสดงผลของ Terminal Textbox และ Stepper หลังสลับธีม"""
        is_dark = (ctk.get_appearance_mode().lower() == "dark")
        if hasattr(self, 'lbl_logo'):
            try:
                if is_dark and hasattr(self, 'logo_img_dark') and self.logo_img_dark:
                    self.lbl_logo.configure(image=self.logo_img_dark)
                elif hasattr(self, 'logo_img_light') and self.logo_img_light:
                    self.lbl_logo.configure(image=self.logo_img_light)
                elif self.cnt_logo_img:
                    self.lbl_logo.configure(image=self.cnt_logo_img)
            except Exception:
                pass
        if hasattr(self, 'lbl_company'):
            try:
                self.lbl_company.configure(text_color="#FFFFFF" if is_dark else "#475569")
            except Exception:
                pass
        try:
            is_dark = (ctk.get_appearance_mode().lower() == "dark")
            tb = self.txt_log._textbox
            success_col = FLUENT_DARK["success"] if is_dark else FLUENT_LIGHT["success"]
            warn_col = FLUENT_DARK["warning"] if is_dark else FLUENT_LIGHT["warning"]
            error_col = FLUENT_DARK["error"] if is_dark else FLUENT_LIGHT["error"]
            info_col = FLUENT_DARK["accent"] if is_dark else FLUENT_LIGHT["accent"]
            norm_col = FLUENT_DARK["console_text"] if is_dark else FLUENT_LIGHT["console_text"]

            tb.tag_configure("tag_success", foreground=success_col, font=self.font_log_bold)
            tb.tag_configure("tag_skip", foreground=warn_col, font=self.font_log_bold)
            tb.tag_configure("tag_warn", foreground=error_col, font=self.font_log_bold)
            tb.tag_configure("tag_info", foreground=info_col, font=self.font_log_bold)
            tb.tag_configure("tag_normal", foreground=norm_col, font=self.font_log_normal)
        except Exception:
            pass

        try:
            if hasattr(self, 'seg_theme'):
                mapping_disp = {"system": "💻 ระบบ", "light": "☀️ สว่าง", "dark": "🌙 มืด"}
                disp = mapping_disp.get(getattr(self, 'theme_mode', 'system'), "💻 ระบบ")
                self.seg_theme.set(disp)
        except Exception:
            pass

        try:
            self.update_workflow_stepper()
        except Exception:
            pass

    def on_close_app(self):
        """บันทึกการตั้งค่าทั้งหมดก่อนปิดหน้าต่างโปรแกรม"""
        try:
            self.save_current_settings()
        except Exception:
            pass
        self.root.destroy()

    def save_column_settings_explicit(self):
        """บันทึกการตั้งค่าตำแหน่งคอลัมน์โดยผู้ใช้กดปุ่ม"""
        self.save_current_settings()
        self.log("บันทึกการตั้งค่าตำแหน่งคอลัมน์เป้าหมายลงระบบเรียบร้อย (ระบบจดจำถาวร)")
        self.show_toast("บันทึกตำแหน่งคอลัมน์เป้าหมายเรียบร้อย (จดจำถาวร)", "success")

    def on_files_dropped(self, files):
        """จัดการเมื่อผู้ใช้ลากไฟล์มาวางบนหน้าต่างโปรแกรม (Drag & Drop พร้อม Visual Feedback)"""
        if not files:
            return
        self.root.after(20, lambda p=list(files): self._handle_main_dropped_files_safe(p))

    def _handle_main_dropped_files_safe(self, files):
        try:
            valid_paths = []
            for f in files:
                if isinstance(f, bytes):
                    for enc in ['utf-8', 'cp874', 'mbcs', 'tis-620']:
                        try:
                            f = f.decode(enc)
                            break
                        except UnicodeDecodeError:
                            continue
                    if isinstance(f, bytes):
                        f = f.decode('utf-8', errors='ignore')
                path_str = os.path.normpath(str(f).strip().strip('"').strip("'"))
                if os.path.isfile(path_str) and path_str.lower().endswith(('.xlsx', '.xlsm', '.xls')):
                    valid_paths.append(path_str)

            if not valid_paths:
                self.log("ไฟล์ที่ลากมาวางไม่ใช่ไฟล์ Excel (.xlsx, .xlsm, .xls)")
                self.show_toast("ไฟล์ที่ลากมาไม่ใช่ไฟล์ Excel", "warning")
                return

            if len(valid_paths) == 1:
                p = valid_paths[0]
                fn = os.path.basename(p).lower()
                if "อนุมัติ" in fn or "leave" in fn:
                    self.txt_appr.delete(0, 'end')
                    self.txt_appr.insert(0, p)
                    self.save_current_settings()
                    if hasattr(self, 'card_file_appr'):
                        self._flash_card(self.card_file_appr)
                    self._refresh_file_ui()
                    self.log(f"ลากและวางไฟล์การลาที่ได้รับอนุมัติ: {os.path.basename(p)}")
                    self.show_toast(f"📥 ระบุไฟล์วันลา: {os.path.basename(p)}", "success")
                elif "ใบแจ้ง" in fn or "attendance" in fn or "ลืม" in fn:
                    self.txt_att.delete(0, 'end')
                    self.txt_att.insert(0, p)
                    self.save_current_settings()
                    if hasattr(self, 'card_file_att'):
                        self._flash_card(self.card_file_att)
                    self._refresh_file_ui()
                    self.log(f"ลากและวางไฟล์ใบแจ้งเวลาทำงาน: {os.path.basename(p)}")
                    self.show_toast(f"📥 ระบุไฟล์ใบแจ้งเวลา: {os.path.basename(p)}", "success")
                else:
                    self.txt_main.delete(0, 'end')
                    self.txt_main.insert(0, p)
                    self._auto_detect_columns_from_file(p)
                    self.save_current_settings()
                    if hasattr(self, 'card_file_main'):
                        self._flash_card(self.card_file_main)
                    if hasattr(self, 'dropzone_box'):
                        self._flash_card(self.dropzone_box)
                    self._refresh_file_ui()
                    self.log(f"ลากและวางไฟล์ STAFF TIME หลัก: {os.path.basename(p)}")
                    self.show_toast(f"📥 ระบุไฟล์ STAFF TIME: {os.path.basename(p)}", "success")
            else:
                # ลากหลายไฟล์มาพร้อมกัน จัดเข้าแต่ละช่องให้อัตโนมัติ
                assigned_main = False
                for p in valid_paths:
                    fn = os.path.basename(p).lower()
                    if "อนุมัติ" in fn or "leave" in fn:
                        self.txt_appr.delete(0, 'end')
                        self.txt_appr.insert(0, p)
                        self.log(f"ระบุไฟล์การลาที่ได้รับอนุมัติ: {os.path.basename(p)}")
                    elif "ใบแจ้ง" in fn or "attendance" in fn or "ลืม" in fn:
                        self.txt_att.delete(0, 'end')
                        self.txt_att.insert(0, p)
                        self.log(f"ระบุไฟล์ใบแจ้งเวลาทำงาน: {os.path.basename(p)}")
                    elif not assigned_main:
                        self.txt_main.delete(0, 'end')
                        self.txt_main.insert(0, p)
                        self._auto_detect_columns_from_file(p)
                        assigned_main = True
                        self.log(f"ระบุไฟล์ STAFF TIME หลัก: {os.path.basename(p)}")
                self.save_current_settings()
                if hasattr(self, 'card_file_main'):
                    self._flash_card(self.card_file_main)
                if hasattr(self, 'card_file_appr'):
                    self._flash_card(self.card_file_appr)
                if hasattr(self, 'card_file_att'):
                    self._flash_card(self.card_file_att)
                if hasattr(self, 'dropzone_box'):
                    self._flash_card(self.dropzone_box)
                self._refresh_file_ui()
                self.log("จัดไฟล์นำเข้าลงช่องทั้งหมดเรียบร้อยแล้ว")
                self.show_toast(f"📥 จัดระเบียบ {len(valid_paths)} ไฟล์ลงช่องสำเร็จ", "success")
        except Exception as e:
            print("Drop files error in main window:", e)

    # -------------------------------------------------------------
    # UI Actions & Modal Openers
    # -------------------------------------------------------------

    def open_updater(self):
        if hasattr(self, 'update_dialog') and self.update_dialog and self.update_dialog.winfo_exists():
            bring_dialog_to_front(self.update_dialog, self.root)
            return
        self.update_dialog = UpdateDialog(
            self.root,
            current_version=APP_VERSION,
            gdrive_source=self.gdrive_source,
            github_repo=self.github_repo,
            update_channel=self.update_channel,
            icon_path=self.icon_path,
            on_source_save=self.on_updater_source_saved
        )

    def on_updater_source_saved(self, new_src, github_repo=None, update_channel=None):
        self.gdrive_source = new_src or DEFAULT_GDRIVE_SOURCE
        if github_repo:
            self.github_repo = github_repo
        if update_channel in ("auto", "github", "gdrive"):
            self.update_channel = update_channel
        if hasattr(self, "entry_gdrive_source"):
            self.entry_gdrive_source.delete(0, 'end')
            self.entry_gdrive_source.insert(0, self.gdrive_source)
        if hasattr(self, "entry_github_repo"):
            self.entry_github_repo.delete(0, 'end')
            self.entry_github_repo.insert(0, self.github_repo)
        self.save_current_settings()
        self.log(f"บันทึกช่องทางอัปเดต ({self.update_channel}): GitHub={self.github_repo} | Drive={self.gdrive_source}")
        self.show_toast("บันทึกแหล่งอัปเดตเรียบร้อย", "success")
        self.start_silent_update_check()

    def save_gdrive_source_from_entry(self):
        new_src = self.entry_gdrive_source.get().strip()
        if not new_src:
            new_src = DEFAULT_GDRIVE_SOURCE
            self.entry_gdrive_source.delete(0, 'end')
            self.entry_gdrive_source.insert(0, new_src)
        self.gdrive_source = new_src
        if hasattr(self, "entry_github_repo"):
            new_gh = self.entry_github_repo.get().strip()
            if not new_gh:
                new_gh = DEFAULT_GITHUB_REPO
                self.entry_github_repo.delete(0, 'end')
                self.entry_github_repo.insert(0, new_gh)
            self.github_repo = new_gh
        self.save_current_settings()
        self.log(f"บันทึกแหล่งอัปเดต: GitHub={self.github_repo} | Drive={self.gdrive_source}")
        self.show_toast("บันทึกแหล่งอัปเดตเรียบร้อย", "success")
        self.start_silent_update_check()

    def start_silent_update_check(self):
        threading.Thread(target=self._worker_silent_check, daemon=True).start()

    def _worker_silent_check(self):
        try:
            res = check_dual_source_update(
                APP_VERSION,
                github_repo=self.github_repo,
                gdrive_source=self.gdrive_source,
                preferred_channel=self.update_channel
            )
            if res and res.get("success") and res.get("update_available") and not res.get("version_unknown"):
                tag = res.get("tag_name", "")
                def _update_ui():
                    if hasattr(self, "btn_update"):
                        self.btn_update.configure(
                            text=f"มีอัปเดตใหม่ ({tag})!",
                            fg_color="#f59e0b",
                            text_color="#ffffff",
                            hover_color="#d97706"
                        )
                self.root.after(0, _update_ui)
        except Exception:
            pass

    def open_manual(self):
        ManualDialog(self.root, self.icon_path)

    def open_fingerprint_importer(self):
        """เปิดหน้าต่างนำเข้าเวลาสแกนนิ้วอัตโนมัติ (Batch Fingerprint Importer) ไม่ให้หน้าต่างซ่อนด้านหลัง"""
        if hasattr(self, 'fingerprint_dialog') and self.fingerprint_dialog and self.fingerprint_dialog.winfo_exists():
            bring_dialog_to_front(self.fingerprint_dialog, self.root)
            return

        main_file = self.txt_main.get().strip()
        col_cfg = self.get_column_config()

        def _on_success(res):
            self.log("=" * 68, "SUCCESS")
            self.log(f"📥 นำเข้าเวลาสแกนลายนิ้วมือลงไฟล์ STAFF TIME สำเร็จเรียบร้อย!", "SUCCESS")
            self.log(f"  • จำนวนรายการที่อัปเดต: {res.get('updated_count', 0):,} รายการ", "SUCCESS")
            self.log(f"  • จำนวนชีทที่อัปเดต: {res.get('sheets_updated', 0):,} ชีท", "SUCCESS")
            self.log(f"  • วันที่ครอบคลุม: {res.get('dates_processed', 0):,} วัน", "SUCCESS")
            self.log(f"  • ไฟล์ที่บันทึกทับ: {os.path.basename(main_file or '')}", "SUCCESS")
            self.log("=" * 68, "SUCCESS")
            self.show_toast(f"บันทึกเวลาสแกนนิ้ว {res.get('updated_count', 0):,} รายการสำเร็จ!", "success")
            if main_file and os.path.exists(main_file):
                self.update_stepper(1, True)
                self.on_file_changed()
            self._refresh_guided_wizard()

        self.fingerprint_dialog = FingerprintImportDialog(
            parent=self.root,
            main_file=main_file if (main_file and os.path.exists(main_file)) else None,
            col_config=col_cfg,
            icon_path=self.icon_path,
            on_success_callback=_on_success
        )

    def open_cntiweb_sync_dialog(self):
        """เปิดหน้าต่างระบบซิงค์ข้อมูลคลาวด์ CNTIWEB อัตโนมัติ (1-Click Sync) ป้องกันการเปิดซ้ำ บัคค้าง และดึงหน้าต่างขึ้นมาด้านหน้าเสมอ"""
        try:
            if hasattr(self, 'cntiweb_dialog') and self.cntiweb_dialog and self.cntiweb_dialog.winfo_exists():
                bring_dialog_to_front(self.cntiweb_dialog, self.root)
                return

            main_file = self.txt_main.get().strip() if hasattr(self, 'txt_main') else None
            
            def _on_sync_done(leave_p, att_p):
                self.log("=" * 68, "SUCCESS")
                self.log("⚡ ซิงค์ข้อมูลจากระบบคลาวด์ CNTIWEB เสร็จสมบูรณ์แล้ว!", "SUCCESS")
                if leave_p:
                    self.log(f"  ✓ บันทึกไฟล์วันลาอนุมัติ: {os.path.basename(leave_p)}", "SUCCESS")
                if att_p:
                    self.log(f"  ✓ บันทึกไฟล์ใบแจ้งเวลาทำงาน: {os.path.basename(att_p)}", "SUCCESS")
                self.log("  ✓ สถานะ: ข้อมูลนำเข้าครบถ้วน พร้อมประมวลผลทันที", "SUCCESS")
                self.log("=" * 68, "SUCCESS")
                self.show_toast("ซิงค์ข้อมูลจาก CNTIWEB สำเร็จเรียบร้อย!", "success")
                self.update_workflow_stepper()
                self._refresh_file_ui()
                self._refresh_guided_wizard()
                
            self.cntiweb_dialog = CNTIWEBSyncDialog(
                parent=self.root,
                app=self,
                main_file=main_file if (main_file and os.path.exists(main_file)) else None,
                icon_path=self.icon_path,
                on_success_callback=_on_sync_done
            )
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.log(f"เกิดข้อผิดพลาดในการเปิดระบบซิงค์ CNTIWEB: {e}", "ERROR")
            messagebox.showerror("เกิดข้อผิดพลาด", f"ไม่สามารถเปิดหน้าต่างซิงค์ CNTIWEB ได้:\n{e}")

    def open_inspector(self):
        main_file = self.txt_main.get().strip()
        appr_file = self.txt_appr.get().strip()
        att_file = self.txt_att.get().strip()
        col_cfg = self.get_column_config()

        if not main_file or not os.path.exists(main_file):
            messagebox.showerror("แจ้งเตือน", "กรุณาเลือกไฟล์ STAFF TIME (.xlsx) ให้ถูกต้องก่อนใช้งานระบบตรวจสอบรายคน")
            return

        InspectorDialog(self.root, main_file, appr_file, att_file, col_cfg, self.icon_path)

    def open_analytics(self):
        if hasattr(self, 'analytics_dialog') and self.analytics_dialog and self.analytics_dialog.winfo_exists():
            bring_dialog_to_front(self.analytics_dialog, self.root)
            return

        main_file = self.txt_main.get().strip()
        appr_file = self.txt_appr.get().strip()
        att_file = self.txt_att.get().strip()
        col_cfg = self.get_column_config()

        if not main_file or not os.path.exists(main_file):
            messagebox.showerror("แจ้งเตือน", "กรุณาเลือกไฟล์ STAFF TIME (.xlsx) ให้ถูกต้องก่อนดูสถิติภาพรวม")
            return

        self.analytics_dialog = AnalyticsDialog(self.root, main_file, appr_file, att_file, col_cfg, self.icon_path)

    def on_anomaly_options_changed(self, skip_sun, skip_hol):
        self.skip_anomaly_sunday = bool(skip_sun)
        self.skip_anomaly_holiday = bool(skip_hol)
        self.save_current_settings()

    def open_anomaly_dialog(self):
        main_file = self.txt_main.get().strip()
        if not main_file or not os.path.exists(main_file):
            messagebox.showerror("แจ้งเตือน", "กรุณาระบุไฟล์รายงาน STAFF TIME (.xlsx) ให้ถูกต้องก่อนเปิดระบบวิเคราะห์เวลาทำงานผิดปกติ")
            return
        AnomalyDialog(
            self.root,
            main_file=main_file,
            col_config=self.get_column_config(),
            icon_path=self.icon_path,
            skip_sunday=getattr(self, 'skip_anomaly_sunday', True),
            skip_holiday=getattr(self, 'skip_anomaly_holiday', True),
            on_options_changed=self.on_anomaly_options_changed
        )

    def open_preview(self):
        main_file = self.txt_main.get().strip()
        appr_file = self.txt_appr.get().strip()
        att_file = self.txt_att.get().strip()
        col_cfg = self.get_column_config()

        if not main_file or not os.path.exists(main_file):
            messagebox.showerror("แจ้งเตือน", "กรุณาเลือกไฟล์ STAFF TIME (.xlsx) ให้ถูกต้องก่อนตรวจสอบรายการแก้ไข")
            return

        if (not appr_file or not os.path.exists(appr_file)) and (not att_file or not os.path.exists(att_file)):
            messagebox.showwarning("แจ้งเตือน", "กรุณาเลือกอย่างน้อย 1 ไฟล์ (การลาที่ได้รับการอนุมัติ หรือ ใบแจ้งการมาทำงาน)")
            return

        self.btn_preview.configure(text="⏳ กำลังจำลองและดึงรายการแก้ไขทั้งหมด...", state="disabled")
        self.progress_bar.set(0.05)
        self.lbl_progress_status.configure(text="⏳ กำลังจำลองและดึงรายการแก้ไขทั้งหมด... (5%)", text_color=self.color_accent)
        self.update_workflow_stepper()

        def _worker():
            try:
                def _log(msg):
                    self.root.after(0, lambda m=msg: self.log(m))
                def _prog(val):
                    def _update_p():
                        self.progress_bar.set(val / 100.0)
                        self.lbl_progress_status.configure(text=f"⏳ กำลังจำลองรายการแก้ไข... ({int(val)}%)", text_color=self.color_accent)
                    self.root.after(0, _update_p)

                summary, items = simulate_all_changes(
                    main_file, appr_file, att_file, col_cfg,
                    log_callback=_log, progress_callback=_prog
                )

                def _show():
                    self.btn_preview.configure(
                        text="👁️ Pre-Check Preview",
                        state="normal"
                    )
                    self.precheck_done = True
                    self.progress_bar.set(1.0)
                    self.lbl_progress_status.configure(text="✅ จำลองรายการแก้ไขสำเร็จ พร้อมตรวจสอบ (100%)", text_color=self.color_accent)
                    self.update_workflow_stepper()
                    PreviewDialog(self.root, summary, items, on_proceed_callback=self.start_processing_thread, icon_path=self.icon_path)

                self.root.after(0, _show)
            except Exception as e:
                def _err(err_msg):
                    self.btn_preview.configure(
                        text="👁️ Pre-Check Preview",
                        state="normal"
                    )
                    self.progress_bar.set(0.0)
                    self.lbl_progress_status.configure(text="❌ เกิดข้อผิดพลาดในการจำลองข้อมูล", text_color="#dc2626")
                    self.update_workflow_stepper()
                    messagebox.showerror("เกิดข้อผิดพลาด", f"ไม่สามารถจำลองการแก้ไขได้:\n{err_msg}")
                self.root.after(0, lambda err=str(e): _err(err))

        threading.Thread(target=_worker, daemon=True).start()

    def toggle_manual_inputs(self):
        """เปิด/ปิด แผงเลือกไฟล์วันลาอนุมัติและใบแจ้งเวลาแบบเดิม"""
        if self.inputs_expanded:
            self.frame_inputs_body.pack_forget()
            self.btn_toggle_inputs.configure(text="📂 [+] นำเข้าไฟล์ Excel สำรอง (วันลาอนุมัติ / ใบแจ้งเวลา)")
            self.inputs_expanded = False
        else:
            self.frame_inputs_body.pack(fill="x", padx=4, pady=(2, 6))
            self.btn_toggle_inputs.configure(text="📂 [-] ย่อซ่อนแผงนำเข้าไฟล์ Excel สำรอง")
            self.inputs_expanded = True

    def toggle_column_settings(self):
        if self.cols_expanded:
            self.frame_cols_body.pack_forget()
            self.btn_toggle_cols.configure(
                text="⚙️ [+] กำหนดตำแหน่งคอลัมน์ (A–Q, แถว 2)",
                fg_color="#F0F2F6"
            )
            self.cols_expanded = False
        else:
            self.frame_cols_body.pack(fill="x", padx=10, pady=(0, 10))
            self.btn_toggle_cols.configure(
                text="⚙️ [-] ซ่อนการตั้งค่าตำแหน่งคอลัมน์",
                fg_color="#E2E8F0"
            )
            self.cols_expanded = True

    def _auto_detect_columns_from_file(self, filepath):
        if not filepath or not os.path.exists(filepath):
            return
        try:
            detected = resolve_workbook_columns(filepath)
            self.entry_col_emp.delete(0, 'end'); self.entry_col_emp.insert(0, detected.get('emp_id_col', 'A'))
            self.entry_col_name.delete(0, 'end'); self.entry_col_name.insert(0, detected.get('emp_name_col', 'B'))
            self.entry_col_scan.delete(0, 'end'); self.entry_col_scan.insert(0, detected.get('scan_col', 'E'))
            self.entry_col_leave.delete(0, 'end'); self.entry_col_leave.insert(0, detected.get('leave_type_col', 'G'))
            self.entry_col_in.delete(0, 'end'); self.entry_col_in.insert(0, detected.get('checkin_col', 'L'))
            self.entry_col_out.delete(0, 'end'); self.entry_col_out.insert(0, detected.get('checkout_col', 'M'))
            self.entry_col_code.delete(0, 'end'); self.entry_col_code.insert(0, detected.get('leave_code_col', 'Q'))
            self.entry_start_row.delete(0, 'end'); self.entry_start_row.insert(0, str(detected.get('start_row', 2)))
            self.save_current_settings()
            self.log(f"🔍 ตรวจพบฟอร์มตารางอัตโนมัติ: วันลา={detected['leave_type_col']}, เข้า={detected['checkin_col']}, ออก={detected['checkout_col']}, สถานะ={detected['leave_code_col']}")
        except Exception:
            pass

    def reset_column_defaults(self):
        main_f = self.txt_main.get().strip()
        if main_f and os.path.exists(main_f):
            self._auto_detect_columns_from_file(main_f)
            self.show_toast("ตรวจจับตำแหน่งคอลัมน์จากไฟล์จริงเรียบร้อย", "info")
            return
        defaults = get_default_column_config()
        self.entry_col_emp.delete(0, 'end'); self.entry_col_emp.insert(0, defaults['emp_id_col'])
        self.entry_col_name.delete(0, 'end'); self.entry_col_name.insert(0, defaults['emp_name_col'])
        self.entry_col_scan.delete(0, 'end'); self.entry_col_scan.insert(0, defaults['scan_col'])
        self.entry_col_leave.delete(0, 'end'); self.entry_col_leave.insert(0, defaults['leave_type_col'])
        self.entry_col_in.delete(0, 'end'); self.entry_col_in.insert(0, defaults['checkin_col'])
        self.entry_col_out.delete(0, 'end'); self.entry_col_out.insert(0, defaults['checkout_col'])
        self.entry_col_code.delete(0, 'end'); self.entry_col_code.insert(0, defaults['leave_code_col'])
        self.entry_start_row.delete(0, 'end'); self.entry_start_row.insert(0, str(defaults['start_row']))
        self.save_current_settings()
        self.log("คืนค่าตำแหน่งคอลัมน์เป็นค่ามาตรฐานเรียบร้อย: A, B, E, G, L, M, Q, แถวที่ 2")
        self.show_toast("คืนค่าตำแหน่งคอลัมน์เป็นค่ามาตรฐานเรียบร้อย", "info")

    def get_column_config(self):
        return {
            'emp_id_col': self.entry_col_emp.get().strip().upper() or 'A',
            'emp_name_col': self.entry_col_name.get().strip().upper() or 'B',
            'scan_col': self.entry_col_scan.get().strip().upper() or 'E',
            'leave_type_col': self.entry_col_leave.get().strip().upper() or 'G',
            'checkin_col': self.entry_col_in.get().strip().upper() or 'L',
            'checkout_col': self.entry_col_out.get().strip().upper() or 'M',
            'leave_code_col': self.entry_col_code.get().strip().upper() or 'Q',
            'start_row': self.entry_start_row.get().strip() or '2'
        }

    def log(self, message):
        msg_str = str(message)
        # เติม Timestamp ในรูปแบบ [HH:MM:SS] หากยังไม่มี
        m = re.match(r"^\[(\d{2}:\d{2}:\d{2})\]\s*(.*)$", msg_str)
        if m:
            ts = m.group(1)
            body = m.group(2)
        else:
            ts = datetime.now().strftime("%H:%M:%S")
            body = msg_str
            msg_str = f"[{ts}] {msg_str}"

        level = "INFO"
        if any(w in msg_str for w in ["สำเร็จ", "อัปเดต", "พร้อมทำงาน", "สมบูรณ์", "100%", "✅"]):
            level = "SUCCESS"
        elif any(w in msg_str for w in ["ข้าม", "ละเว้น", "เตือน", "⚠️"]):
            level = "WARNING"
        elif any(w in msg_str for w in ["ผิดพลาด", "ล้มเหลว", "ไม่พบ", "❌", "Error", "Exception"]):
            level = "ERROR"

        if not hasattr(self, 'log_entries'):
            self.log_entries = []
        self.log_entries.append((ts, level, body))

        # ส่งต่อข้อความสดไปยัง txt_live_feed บนหน้าต่างหลัก
        if hasattr(self, 'txt_live_feed') and self.txt_live_feed:
            try:
                self.txt_live_feed.configure(state="normal")
                self.txt_live_feed.insert("end", f"[{ts}] {body}\n")
                self.txt_live_feed.see("end")
                self.txt_live_feed.configure(state="disabled")
            except Exception:
                pass

        # ส่งต่อข้อความสดไปยัง ActivityHistoryDialog หากเปิดอยู่
        if hasattr(self, 'activity_dialog') and self.activity_dialog and self.activity_dialog.winfo_exists():
            try:
                self.activity_dialog.append_log_item(ts, level, body)
            except Exception:
                pass

        # แสดงข้อความสั้นๆ บน Ticker / Hint ใน Action Center
        if hasattr(self, 'lbl_act_hint') and self.lbl_act_hint:
            try:
                clean_hint = re.sub(r"^[\s\-=*•]+", "", body).strip()
                if len(clean_hint) > 65:
                    clean_hint = clean_hint[:65] + "..."
                if clean_hint:
                    self.lbl_act_hint.configure(text=f"📌 {clean_hint}")
            except Exception:
                pass

    def clear_log(self):
        self.log_entries = []
        if hasattr(self, 'activity_dialog') and self.activity_dialog and self.activity_dialog.winfo_exists():
            self.activity_dialog.clear_logs()
        self.log("🧹 ล้างบันทึกการทำงานเรียบร้อย — ระบบพร้อมทำงานรอบใหม่")

    def browse_main(self):
        filename = filedialog.askopenfilename(
            title="เลือกไฟล์ STAFF TIME (Staff Time Report)",
            filetypes=[("Excel Files", "*.xlsx *.xlsm"), ("All Files", "*.*")]
        )
        if filename:
            self.txt_main.delete(0, "end")
            self.txt_main.insert(0, filename)
            self._auto_detect_columns_from_file(filename)
            self.save_current_settings()
            self._refresh_file_ui()
            self.log(f"📁 โหลดไฟล์หลัก STAFF TIME สำเร็จ: {os.path.basename(filename)}")

    def browse_appr(self):
        filename = filedialog.askopenfilename(
            title="เลือกการลาที่ได้รับการอนุมัติ (CNTIWEB)",
            filetypes=[("Excel / CSV Files", "*.xlsx *.xls *.csv"), ("All Files", "*.*")]
        )
        if filename:
            self.txt_appr.delete(0, "end")
            self.txt_appr.insert(0, filename)
            self.save_current_settings()
            self._refresh_file_ui()
            self.log(f"📄 โหลดไฟล์ข้อมูลวันลาอนุมัติสำเร็จ: {os.path.basename(filename)}")

    def browse_att(self):
        filename = filedialog.askopenfilename(
            title="เลือกใบแจ้งการมาทำงาน (CNTIWEB)",
            filetypes=[("Excel / CSV Files", "*.xlsx *.xls *.csv"), ("All Files", "*.*")]
        )
        if filename:
            self.txt_att.delete(0, "end")
            self.txt_att.insert(0, filename)
            self.save_current_settings()
            self._refresh_file_ui()
            self.log(f"⏰ โหลดไฟล์แจ้งเวลาทำงานสำเร็จ: {os.path.basename(filename)}")

    def open_result_folder(self):
        if self.output_file and os.path.exists(self.output_file):
            folder = os.path.dirname(self.output_file)
            try:
                os.startfile(folder)
            except Exception:
                import subprocess
                subprocess.Popen(f'explorer "{folder}"')

    def open_audit_report(self):
        if self.report_file and os.path.exists(self.report_file):
            try:
                os.startfile(self.report_file)
            except Exception:
                import subprocess
                subprocess.Popen(f'explorer "{self.report_file}"')

    def start_processing_thread(self):
        if self.is_processing:
            return

        main_file = self.txt_main.get().strip()
        appr_file = self.txt_appr.get().strip()
        att_file = self.txt_att.get().strip()
        col_cfg = self.get_column_config()
        self.save_current_settings()

        if not main_file or not os.path.exists(main_file):
            messagebox.showerror("แจ้งเตือน", "กรุณาเลือกไฟล์ STAFF TIME (.xlsx) ให้ถูกต้องก่อนเริ่มประมวลผล")
            return

        if (not appr_file or not os.path.exists(appr_file)) and (not att_file or not os.path.exists(att_file)):
            messagebox.showwarning("แจ้งเตือน", "กรุณาเลือกอย่างน้อย 1 ไฟล์ (การลาที่ได้รับการอนุมัติ หรือ ใบแจ้งการมาทำงาน)")
            return

        save_mode = self.save_mode_var.get()
        if save_mode == "overwrite_no_backup":
            dialog = OverwriteConfirmationDialog(
                parent=self.root,
                target_filepath=main_file,
                on_confirm=lambda: self._do_start_processing_thread(main_file, appr_file, att_file, save_mode, col_cfg),
                icon_path=self.icon_path
            )
            return

        self._do_start_processing_thread(main_file, appr_file, att_file, save_mode, col_cfg)

    def _do_start_processing_thread(self, main_file, appr_file, att_file, save_mode, col_cfg):
        self.is_processing = True
        self.processing_done = False
        self.btn_process.configure(
            text="⏳ กำลังประมวลผลข้อมูล... (ห้ามปิดโปรแกรม)",
            fg_color="#334155",
            state="disabled"
        )
        self.btn_preview.configure(state="disabled")
        self.progress_bar.set(0.0)
        self.lbl_progress_status.configure(text="⏳ กำลังเตรียมการประมวลผลข้อมูล... (0%)", text_color=self.color_primary)
        self.update_workflow_stepper()
        if hasattr(self, 'btn_open_folder'):
            self.btn_open_folder.configure(state="disabled")
        if hasattr(self, 'btn_open_report'):
            self.btn_open_report.configure(state="disabled")

        t = threading.Thread(
            target=self._run_processing, 
            args=(main_file, appr_file or None, att_file or None, save_mode, col_cfg),
            daemon=True
        )
        t.start()

    def _run_processing(self, main_file, appr_file, att_file, save_mode, col_cfg):
        try:
            def _on_prog(p):
                def _apply():
                    self.progress_bar.set(p / 100.0)
                    self.lbl_progress_status.configure(
                        text=f"⏳ กำลังประมวลผลและเขียนข้อมูล... ({int(p)}%)",
                        text_color=self.color_primary
                    )
                self.root.after(0, _apply)

            run_cfg = dict(col_cfg or {})
            run_cfg['skip_anomaly_sunday'] = getattr(self, 'skip_anomaly_sunday', True)
            run_cfg['skip_anomaly_holiday'] = getattr(self, 'skip_anomaly_holiday', True)

            out_file, rep_file, total_up, total_sk = process_all_files(
                main_filepath=main_file,
                approval_filepath=appr_file,
                attendance_filepath=att_file,
                save_mode=save_mode,
                col_config=run_cfg,
                log_callback=lambda msg: self.root.after(0, self.log, msg),
                progress_callback=_on_prog
            )
            self.output_file = out_file
            self.report_file = rep_file
            
            def on_success():
                self.btn_process.configure(
                    text="▶ เริ่มประมวลผลทันที",
                    fg_color=self.color_emerald,
                    state="normal"
                )
                self.btn_preview.configure(state="normal")
                self.is_processing = False
                self.processing_done = True
                self.progress_bar.set(1.0)
                self.lbl_progress_status.configure(text="✅ บันทึกข้อมูลลงไฟล์ STAFF TIME เสร็จสมบูรณ์ (100%)", text_color=self.color_emerald)
                self.update_workflow_stepper()
                self._refresh_guided_wizard()
                if out_file:
                    self.btn_open_folder.configure(state="normal")
                if rep_file:
                    self.btn_open_report.configure(state="normal")
                    
                rep_msg = f"\n\nไฟล์รายงานตรวจสอบ (Audit Report):\n{rep_file}" if rep_file else ""
                messagebox.showinfo(
                    "ประมวลผลสำเร็จ",
                    f"อัปเดตข้อมูลเรียบร้อยแล้ว!\n\n"
                    f"• รายการที่อัปเดตสำเร็จ: {total_up} จุด\n"
                    f"• รายการที่ข้าม/ติดเงื่อนไข: {total_sk} จุด\n\n"
                    f"ไฟล์ผลลัพธ์:\n{out_file}"
                    f"{rep_msg}"
                )
            self.root.after(0, on_success)
            
        except Exception as e:
            def on_error(err_msg):
                self.log(f"\n❌ เกิดข้อผิดพลาด: {err_msg}")
                self.btn_process.configure(
                    text="▶ เริ่มประมวลผลทันที",
                    fg_color=self.color_emerald,
                    state="normal"
                )
                self.btn_preview.configure(state="normal")
                self.is_processing = False
                self.progress_bar.set(0.0)
                self.lbl_progress_status.configure(text="❌ เกิดข้อผิดพลาดในการประมวลผล", text_color="#dc2626")
                self._set_step_status(6, "error", "❌ ขัดข้อง")
                messagebox.showerror("เกิดข้อผิดพลาด", f"ไม่สามารถประมวลผลได้:\n{err_msg}")
            self.root.after(0, on_error, str(e))


# -------------------------------------------------------------
# Main Entry Point
# -------------------------------------------------------------

def main():
    root = ctk.CTk()

    splash_path = get_resource_path(os.path.join("assets", "splash_game_art_640.jpg"))
    if not os.path.exists(splash_path):
        splash_path = get_resource_path(os.path.join("assets", "splash_game_art.jpg"))
    has_splash = os.path.exists(splash_path)

    if has_splash:
        try:
            root.withdraw()
        except Exception:
            pass

        app_holder = {}

        def init_app_background():
            app_holder['app'] = ModernCustomTkinterApp(root)

        def on_splash_finish():
            try:
                root.deiconify()
                root.attributes("-alpha", 1.0)
                root.lift()
                root.focus_force()
            except Exception:
                pass

        # เปิดหน้าต่าง Splash Screen ทันทีใน 50ms แรก
        splash = GameSplashScreen(root, splash_path, on_finish=on_splash_finish)

        # โหลดตัวโปรแกรมหลักในพื้นหลังอย่างราบรื่น
        root.after(80, init_app_background)
    else:
        app = ModernCustomTkinterApp(root)

    root.mainloop()

if __name__ == '__main__':
    main()
