"""
CNTIWEB Universal Cloud Sync Dialog for CNT STAFF TIME Automation Suite
Author: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK)
Version: 1.4.5
"""

import os
import sys
import re
import threading
import time
from datetime import datetime, date
import customtkinter as ctk
import openpyxl

from cntiweb_sync import (
    create_session,
    login_cntiweb,
    fetch_leave_data_from_cntiweb,
    fetch_attendance_data_from_cntiweb,
    export_dataframe_to_excel,
    load_saved_credentials,
    save_credentials,
    fetch_department_list,
    normalize_dept_code,
    DEFAULT_DEPARTMENTS,
    extract_project_info_from_staff_time,
    match_department_option
)


def _apply_dialog_titlebar_theme(window, theme_mode="system"):
    """ปรับแต่งสี Title Bar ของ Windows 11 ให้เป็นไปตามธีมของหน้าต่างหลัก โดยไม่ import app.py ซ้ำซ้อน"""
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

        dark_mode_val = ctypes.c_int(1 if is_dark else 0)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(dark_mode_val), ctypes.sizeof(dark_mode_val))

        # Enable native maximize and minimize buttons on Windows Titlebar
        GWL_STYLE = -16
        WS_MAXIMIZEBOX = 0x00010000
        WS_MINIMIZEBOX = 0x00020000
        WS_THICKFRAME = 0x00040000
        style = ctypes.windll.user32.GetWindowLongW(hwnd, GWL_STYLE)
        ctypes.windll.user32.SetWindowLongW(hwnd, GWL_STYLE, style | WS_MAXIMIZEBOX | WS_MINIMIZEBOX | WS_THICKFRAME)

        caption_hex = "#1E293B" if is_dark else "#FFFFFF"
        r = int(caption_hex[1:3], 16)
        g = int(caption_hex[3:5], 16)
        b = int(caption_hex[5:7], 16)
        color_bgr = (b << 16) | (g << 8) | r
        c_color = ctypes.c_int(color_bgr)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 35, ctypes.byref(c_color), ctypes.sizeof(c_color))

        txt_hex = "#F8FAFC" if is_dark else "#0F172A"
        tr = int(txt_hex[1:3], 16)
        tg = int(txt_hex[3:5], 16)
        tb = int(txt_hex[5:7], 16)
        t_bgr = (tb << 16) | (tg << 8) | tr
        c_text = ctypes.c_int(t_bgr)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 36, ctypes.byref(c_text), ctypes.sizeof(c_text))
    except Exception:
        pass

class CNTIWEBSyncDialog(ctk.CTkToplevel):
    def __init__(self, parent, app=None, main_file=None, icon_path=None, on_success_callback=None):
        super().__init__(parent)
        self.parent = parent
        self.app = app or parent
        self.main_file = main_file
        self.on_success_callback = on_success_callback
        
        # UI Constants & Fonts from parent or app
        self.font_family = getattr(self.app, "font_family", "DB Airy Std Rounded Med")
        self.font_family_bold = getattr(self.app, "font_family_bold", "DB Airy Std Rounded Med")
        
        # Colors
        self.color_primary = getattr(self.app, "color_primary", "#0284C7")
        self.color_primary_hover = getattr(self.app, "color_primary_hover", "#0369A1")
        self.color_emerald = getattr(self.app, "color_emerald", "#059669")
        self.color_emerald_hover = getattr(self.app, "color_emerald_hover", "#047857")
        self.color_card_bg = getattr(self.app, "color_card_bg", ("#FFFFFF", "#1E293B"))
        self.color_subtle_surface = getattr(self.app, "color_subtle_surface", ("#F8FAFC", "#0F172A"))
        self.color_border = getattr(self.app, "color_border", ("#E2E8F0", "#334155"))
        self.color_text_primary = getattr(self.app, "color_text_primary", ("#0F172A", "#F8FAFC"))
        self.color_text_muted = getattr(self.app, "color_text_muted", ("#64748B", "#94A3B8"))
        self.color_warning = getattr(self.app, "color_warning", "#D97706")
        self.color_danger = getattr(self.app, "color_danger", "#DC2626")
        
        # Fonts (Senior-friendly 3x readable typography)
        self.font_title = ctk.CTkFont(family=self.font_family_bold, size=28, weight="bold")
        self.font_subtitle = ctk.CTkFont(family=self.font_family, size=19)
        self.font_section = ctk.CTkFont(family=self.font_family_bold, size=23, weight="bold")
        self.font_body_bold = ctk.CTkFont(family=self.font_family_bold, size=20, weight="bold")
        self.font_body = ctk.CTkFont(family=self.font_family, size=20)
        self.font_sm = ctk.CTkFont(family=self.font_family, size=18)
        self.font_kpi_val = ctk.CTkFont(family=self.font_family_bold, size=34, weight="bold")
        self.font_kpi_lbl = ctk.CTkFont(family=self.font_family_bold, size=18)
        
        self.title("☁️ ระบบซิงค์ข้อมูลคลาวด์ CNTIWEB ออโต้ (1-Click Sync) - v1.4.7")
        
        # Responsive geometry guaranteeing 100% visibility of all controls on any screen
        try:
            self.update_idletasks()
            sw = self.winfo_screenwidth()
            sh = self.winfo_screenheight()
            w = min(1080, max(840, sw - 60))
            h = min(660, max(460, sh - 90))
            pw = parent.winfo_width()
            ph = parent.winfo_height()
            px = parent.winfo_rootx()
            py = parent.winfo_rooty()
            x = px + max(0, (pw - w) // 2)
            y = py + max(0, (ph - h) // 2)
            self.geometry(f"{w}x{h}+{x}+{y}")
            self.minsize(820, 440)
        except Exception:
            self.geometry("1060x640")
            self.minsize(820, 440)
            
        if icon_path and os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        # Data states
        self.saved_creds = load_saved_credentials()
        self.is_syncing = False
        self.show_password = False
        self.downloaded_leave_path = None
        self.downloaded_att_path = None
        self.leave_count = 0
        self.att_count = 0
        
        # Auto-detect project info and period from main file (Row 4, Row 5 & Daily sheets) safely
        try:
            self.project_info = extract_project_info_from_staff_time(self.main_file)
        except Exception:
            self.project_info = {
                "project_name": "",
                "dept_code": "1856",
                "year": str(datetime.now().year),
                "start_date": f"{datetime.now().year}-11-01",
                "end_date": f"{datetime.now().year}-11-14",
                "detected": False
            }
        self.detected_project_name = self.project_info.get("project_name", "")
        self.detected_dept_code = self.project_info.get("dept_code", self.saved_creds.get("last_dept", "1856"))
        self.detected_year = self.project_info.get("year", str(datetime.now().year))
        self.detected_start_date = self.project_info.get("start_date", f"{self.detected_year}-11-01")
        self.detected_end_date = self.project_info.get("end_date", f"{self.detected_year}-11-14")
        self.is_excel_detected = self.project_info.get("detected", False)

        self.setup_ui()
        
        # Auto-fetch live departments from CNTIWEB on startup if credentials exist
        if self.saved_creds.get("username") and self.saved_creds.get("password"):
            threading.Thread(target=self._auto_fetch_departments_on_init, daemon=True).start()

        # Apply Windows titlebar theme safely without importing app.py
        try:
            active_theme = getattr(self.app, 'theme_mode', 'light')
            _apply_dialog_titlebar_theme(self, active_theme)
        except Exception:
            pass
            
        # อนุญาตให้ย่อ-ขยายหน้าต่างได้อย่างอิสระ และแสดงปุ่ม Maximize บน Title Bar ของ Windows
        self.resizable(True, True)
        self.is_maximized = False
        self.transient(self.parent)
        def _raise_front(release=False):
            try:
                if not self.winfo_exists():
                    return
                if not release:
                    self.attributes("-topmost", True)
                    self.lift()
                    self.focus_force()
                else:
                    self.lift()
                    self.attributes("-topmost", False)
                    self.lift()
                    self.focus_force()
            except Exception:
                pass
        _raise_front(False)
        self.after(60, lambda: _raise_front(False))
        self.after(260, lambda: _raise_front(False))
        self.after(420, lambda: _raise_front(True))
        self.protocol("WM_DELETE_WINDOW", self._on_safe_close)

    def _toggle_maximize(self):
        """สลับขยายเต็มจอ / คืนขนาดเดิม"""
        try:
            if self.is_maximized or self.state() == "zoomed":
                self.state("normal")
                self.is_maximized = False
                if hasattr(self, "btn_maximize"):
                    self.btn_maximize.configure(text="🗖 ขยายเต็มจอ")
            else:
                self.state("zoomed")
                self.is_maximized = True
                if hasattr(self, "btn_maximize"):
                    self.btn_maximize.configure(text="🗗 ย่อขนาดเดิม")
        except Exception:
            pass

    def _on_safe_close(self):
        try:
            if hasattr(self.app, 'cntiweb_dialog'):
                self.app.cntiweb_dialog = None
        except Exception:
            pass
        self.destroy()

    def setup_ui(self):
        # 1. Header Hero Banner
        header = ctk.CTkFrame(self, fg_color=self.color_subtle_surface, border_width=1, border_color=self.color_border, corner_radius=0, height=88)
        header.pack(fill="x")
        
        head_inner = ctk.CTkFrame(header, fg_color="transparent")
        head_inner.pack(fill="both", expand=True, padx=24, pady=12)
        
        # Left title & subtitle
        title_box = ctk.CTkFrame(head_inner, fg_color="transparent")
        title_box.pack(side="left", fill="y", anchor="w")
        
        lbl_h_title = ctk.CTkLabel(
            title_box,
            text="⚡ ระบบซิงค์ข้อมูลคลาวด์ CNTIWEB (Universal 1-Click Sync)",
            font=self.font_title,
            text_color=self.color_text_primary,
            anchor="w"
        )
        lbl_h_title.pack(anchor="w")
        
        lbl_h_sub = ctk.CTkLabel(
            title_box,
            text="เชื่อมต่อระบบภายในบริษัท Christiani & Nielsen (Thai) ดึงวันลาอนุมัติและใบแจ้งเวลาตรงเข้าสู่ระบบ",
            font=self.font_body,
            text_color=self.color_text_muted,
            anchor="w"
        )
        lbl_h_sub.pack(anchor="w", pady=(2, 0))
        
        # Right Controls: ปุ่มขยายเต็มจอ + Badge เวอร์ชัน v1.4.5 CLOUD
        badge_box = ctk.CTkFrame(head_inner, fg_color="transparent")
        badge_box.pack(side="right", anchor="e")

        self.btn_maximize = ctk.CTkButton(
            badge_box,
            text="🗖 ขยายเต็มจอ",
            font=ctk.CTkFont(family=self.font_family_bold, size=16, weight="bold"),
            fg_color=("#F1F5F9", "#1E293B"),
            hover_color=("#E2E8F0", "#334155"),
            text_color=self.color_text_primary,
            border_width=1,
            border_color=self.color_border,
            corner_radius=8,
            height=40,
            width=130,
            command=self._toggle_maximize
        )
        self.btn_maximize.pack(side="left", padx=(0, 8))

        badge_v = ctk.CTkLabel(
            badge_box,
            text="v1.6.0 CLOUD",
            font=self.font_body_bold,
            fg_color=("#E0F2FE", "#075985"),
            text_color=self.color_primary,
            corner_radius=8,
            padx=14,
            pady=6
        )
        badge_v.pack(side="left")

        # 3. Footer Action Controls (Pack at bottom FIRST so it is ALWAYS visible)
        footer = ctk.CTkFrame(self, fg_color=self.color_subtle_surface, border_width=1, border_color=self.color_border, corner_radius=0, height=76)
        footer.pack(fill="x", side="bottom")
        
        foot_inner = ctk.CTkFrame(footer, fg_color="transparent")
        foot_inner.pack(fill="both", expand=True, padx=20, pady=12)
        
        # Left close button
        self.btn_close = ctk.CTkButton(
            foot_inner,
            text="ปิดหน้าต่าง",
            font=self.font_body_bold,
            fg_color=("#E2E8F0", "#334155"),
            hover_color=("#CBD5E1", "#475569"),
            text_color=self.color_text_primary,
            height=46,
            width=130,
            corner_radius=8,
            command=self.destroy
        )
        self.btn_close.pack(side="left")
        
        # Right action buttons
        self.btn_apply = ctk.CTkButton(
            foot_inner,
            text="✨ นำข้อมูลเข้าสู่ระบบและเริ่มประมวลผล",
            font=self.font_body_bold,
            fg_color=self.color_emerald,
            hover_color=self.color_emerald_hover,
            height=46,
            corner_radius=8,
            state="disabled",
            command=self._apply_and_close
        )
        self.btn_apply.pack(side="right", padx=(10, 0))
        
        self.btn_sync = ctk.CTkButton(
            foot_inner,
            text="⚡ เริ่มซิงค์ข้อมูลจาก CNTIWEB (Sync Now)",
            font=self.font_section,
            fg_color=self.color_primary,
            hover_color=self.color_primary_hover,
            height=46,
            corner_radius=8,
            command=self._start_sync_thread
        )
        self.btn_sync.pack(side="right")

        # 2. Main Scrollable Container (Bento Grid)
        scroll = ctk.CTkScrollableFrame(self, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=20, pady=(12, 10))
        scroll.grid_columnconfigure(0, weight=1)
        
        # ==============================================================
        # BENTO CARD 1: ข้อมูลความปลอดภัยและการเชื่อมต่อ (CNTIWEB Auth)
        # ==============================================================
        card_auth = ctk.CTkFrame(scroll, fg_color=self.color_card_bg, border_width=1, border_color=self.color_border, corner_radius=12)
        card_auth.pack(fill="x", pady=(0, 12))
        
        c1_head = ctk.CTkFrame(card_auth, fg_color="transparent")
        c1_head.pack(fill="x", padx=16, pady=(12, 8))
        
        lbl_c1_title = ctk.CTkLabel(c1_head, text="🔐 1. ข้อมูลการเข้าสู่ระบบ CNTIWEB (Authentication)", font=self.font_section, text_color=self.color_text_primary)
        lbl_c1_title.pack(side="left")
        
        lbl_c1_net = ctk.CTkLabel(c1_head, text="🟢 พร้อมเชื่อมต่อเครือข่าย", font=self.font_sm, text_color=self.color_emerald)
        lbl_c1_net.pack(side="right")
        
        # Inputs Row
        c1_inputs = ctk.CTkFrame(card_auth, fg_color="transparent")
        c1_inputs.pack(fill="x", padx=16, pady=(0, 12))
        c1_inputs.grid_columnconfigure(0, weight=1)
        c1_inputs.grid_columnconfigure(1, weight=1)
        c1_inputs.grid_columnconfigure(2, weight=0)
        
        # Username
        col_u = ctk.CTkFrame(c1_inputs, fg_color="transparent")
        col_u.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        lbl_u = ctk.CTkLabel(col_u, text="รหัสพนักงาน (Username)", font=self.font_body_bold, text_color=self.color_text_primary, anchor="w")
        lbl_u.pack(anchor="w", pady=(0, 4))
        self.ent_user = ctk.CTkEntry(col_u, font=self.font_body, height=50, corner_radius=8, border_width=1, border_color=self.color_border)
        self.ent_user.pack(fill="x")
        self.ent_user.insert(0, self.saved_creds.get("username", "A04323"))
        
        # Password
        col_p = ctk.CTkFrame(c1_inputs, fg_color="transparent")
        col_p.grid(row=0, column=1, sticky="ew", padx=(10, 0))
        lbl_p = ctk.CTkLabel(col_p, text="รหัสผ่าน (Password)", font=self.font_body_bold, text_color=self.color_text_primary, anchor="w")
        lbl_p.pack(anchor="w", pady=(0, 4))
        
        pwd_box = ctk.CTkFrame(col_p, fg_color="transparent")
        pwd_box.pack(fill="x")
        pwd_box.grid_columnconfigure(0, weight=1)
        pwd_box.grid_columnconfigure(1, weight=0)
        
        self.ent_pass = ctk.CTkEntry(pwd_box, font=self.font_body, height=50, show="*", corner_radius=8, border_width=1, border_color=self.color_border)
        self.ent_pass.grid(row=0, column=0, sticky="ew", padx=(0, 6))
        self.ent_pass.insert(0, self.saved_creds.get("password", ""))
        
        self.btn_eye = ctk.CTkButton(
            pwd_box,
            text="👁️",
            width=50,
            height=50,
            font=ctk.CTkFont(size=22),
            fg_color=("#F1F5F9", "#334155"),
            hover_color=("#E2E8F0", "#475569"),
            text_color=self.color_text_primary,
            corner_radius=8,
            command=self._toggle_password_visibility
        )
        self.btn_eye.grid(row=0, column=1)
        
        # Remember checkbox
        self.var_remember = ctk.BooleanVar(value=self.saved_creds.get("remember", True))
        chk_rem = ctk.CTkCheckBox(
            card_auth,
            text="จดจำรหัสผ่านบนเครื่องนี้ (เข้ารหัสและบันทึกในเครื่องปลอดภัย)",
            variable=self.var_remember,
            font=self.font_body_bold,
            checkbox_width=24,
            checkbox_height=24,
            text_color=self.color_text_muted,
            fg_color=self.color_primary,
            hover_color=self.color_primary_hover
        )
        chk_rem.pack(anchor="w", padx=16, pady=(0, 12))

        # ==============================================================
        # BENTO CARD 2: ข้อมูลโครงการและช่วงเวลางวดงาน (Site & Period)
        # ==============================================================
        card_period = ctk.CTkFrame(scroll, fg_color=self.color_card_bg, border_width=1, border_color=self.color_border, corner_radius=12)
        card_period.pack(fill="x", pady=(0, 12))
        
        c2_head = ctk.CTkFrame(card_period, fg_color="transparent")
        c2_head.pack(fill="x", padx=16, pady=(12, 8))
        lbl_c2_title = ctk.CTkLabel(c2_head, text="🏢 2. กำหนดหน่วยงานและช่วงเวลางวดงาน (Project & Period)", font=self.font_section, text_color=self.color_text_primary)
        lbl_c2_title.pack(side="left")
        
        # ปุ่มดึงรายชื่อหน่วยงานล่าสุดจากเว็บ CNTIWEB
        self.btn_refresh_dept = ctk.CTkButton(
            c2_head,
            text="🔄 ดึงรายชื่อหน่วยงานล่าสุดจากเว็บ",
            font=self.font_sm,
            height=40,
            width=240,
            fg_color=("#E0F2FE", "#075985"),
            hover_color=("#BAE6FD", "#0369A1"),
            text_color=self.color_primary,
            border_width=1,
            border_color=("#38BDF8", "#0284C7"),
            corner_radius=6,
            command=self._refresh_departments_from_web
        )
        self.btn_refresh_dept.pack(side="right")
        
        c2_grid = ctk.CTkFrame(card_period, fg_color="transparent")
        c2_grid.pack(fill="x", padx=16, pady=(0, 10))
        c2_grid.grid_columnconfigure(0, weight=2)
        c2_grid.grid_columnconfigure(1, weight=1)
        c2_grid.grid_columnconfigure(2, weight=1)
        c2_grid.grid_columnconfigure(3, weight=1)
        
        # Dept Dropdown
        col_dept = ctk.CTkFrame(c2_grid, fg_color="transparent")
        col_dept.grid(row=0, column=0, sticky="ew", padx=(0, 10))
        lbl_d = ctk.CTkLabel(col_dept, text="หน่วยงาน / โครงการ (Department)", font=self.font_body_bold, text_color=self.color_text_primary, anchor="w")
        lbl_d.pack(anchor="w", pady=(0, 4))
        
        self.dept_options = [d["name"] for d in DEFAULT_DEPARTMENTS]
        # Match option automatically based on Excel detected dept/project
        initial_dept = match_department_option(self.dept_options, self.detected_dept_code, self.detected_project_name)
        
        self.combo_dept = ctk.CTkComboBox(
            col_dept,
            values=self.dept_options,
            font=self.font_body,
            dropdown_font=self.font_body,
            height=50,
            corner_radius=8,
            border_width=1,
            border_color=self.color_border
        )
        self.combo_dept.pack(fill="x")
        self.combo_dept.set(initial_dept)
        
        # Year
        col_yr = ctk.CTkFrame(c2_grid, fg_color="transparent")
        col_yr.grid(row=0, column=1, sticky="ew", padx=(0, 10))
        lbl_y = ctk.CTkLabel(col_yr, text="ปี ค.ศ. (Year)", font=self.font_body_bold, text_color=self.color_text_primary, anchor="w")
        lbl_y.pack(anchor="w", pady=(0, 4))
        self.combo_year = ctk.CTkComboBox(
            col_yr,
            values=["2026", "2025", "2024", "2023"],
            font=self.font_body,
            dropdown_font=self.font_body,
            height=50,
            corner_radius=8,
            border_width=1,
            border_color=self.color_border
        )
        self.combo_year.pack(fill="x")
        self.combo_year.set(self.detected_year)
        
        # Start Date
        col_d1 = ctk.CTkFrame(c2_grid, fg_color="transparent")
        col_d1.grid(row=0, column=2, sticky="ew", padx=(0, 10))
        lbl_d1 = ctk.CTkLabel(col_d1, text="วันเริ่มต้น (Start)", font=self.font_body_bold, text_color=self.color_text_primary, anchor="w")
        lbl_d1.pack(anchor="w", pady=(0, 4))
        self.ent_d1 = ctk.CTkEntry(col_d1, font=self.font_body, height=50, corner_radius=8, border_width=1, border_color=self.color_border)
        self.ent_d1.pack(fill="x")
        self.ent_d1.insert(0, self.detected_start_date)
        
        # End Date
        col_d2 = ctk.CTkFrame(c2_grid, fg_color="transparent")
        col_d2.grid(row=0, column=3, sticky="ew")
        lbl_d2 = ctk.CTkLabel(col_d2, text="วันสิ้นสุด (End)", font=self.font_body_bold, text_color=self.color_text_primary, anchor="w")
        lbl_d2.pack(anchor="w", pady=(0, 4))
        self.ent_d2 = ctk.CTkEntry(col_d2, font=self.font_body, height=50, corner_radius=8, border_width=1, border_color=self.color_border)
        self.ent_d2.pack(fill="x")
        self.ent_d2.insert(0, self.detected_end_date)
        
        # กล่องแจ้งสถานะการตรวจพบค่างวดงานจาก Excel อัตโนมัติ (ไม่ต้องกดปุ่มดึงข้อมูลใด ๆ)
        if self.is_excel_detected:
            badge_text = f"🎯 ตรวจพบจาก Excel ออโต้: โครงการ {self.detected_project_name or self.detected_dept_code} (รหัส: {self.detected_dept_code}) | งวด {self.detected_start_date} ถึง {self.detected_end_date}"
            badge_fg = ("#DCFCE7", "#14532D")
            badge_tc = self.color_emerald
        else:
            badge_text = f"💡 ใช้ค่าเริ่มต้นมาตรฐาน: {self.detected_start_date} ถึง {self.detected_end_date} (แนะนำให้เลือกไฟล์ STAFF TIME ในหน้าหลักเพื่อตรวจจับออโต้)"
            badge_fg = ("#F1F5F9", "#1E293B")
            badge_tc = self.color_text_muted

        self.box_auto_badge = ctk.CTkFrame(card_period, fg_color=badge_fg, corner_radius=8, height=44)
        self.box_auto_badge.pack(fill="x", padx=16, pady=(0, 8))
        self.box_auto_badge.pack_propagate(False)
        self.lbl_auto_badge = ctk.CTkLabel(
            self.box_auto_badge,
            text=badge_text,
            font=self.font_body_bold,
            text_color=badge_tc,
            anchor="w"
        )
        self.lbl_auto_badge.pack(fill="both", expand=True, padx=12)

        lbl_rule_dept = ctk.CTkLabel(
            card_period,
            text="📌 กฎระบบบริษัท: ค้นหารหัสหน่วยงาน 5 หลัก เช่น 11856 หรือ 11210 ระบบแปลงเป็น 1856 / 1210 ให้ออโต้",
            font=self.font_sm,
            text_color=self.color_warning,
            anchor="w"
        )
        lbl_rule_dept.pack(anchor="w", padx=16, pady=(0, 12))

        # ==============================================================
        # BENTO CARD 3: ตัวเลือกรายการข้อมูลที่ต้องการซิงค์ (Sync Targets)
        # ==============================================================
        card_targets = ctk.CTkFrame(scroll, fg_color=self.color_card_bg, border_width=1, border_color=self.color_border, corner_radius=12)
        card_targets.pack(fill="x", pady=(0, 12))
        
        c3_head = ctk.CTkFrame(card_targets, fg_color="transparent")
        c3_head.pack(fill="x", padx=16, pady=(12, 8))
        lbl_c3_title = ctk.CTkLabel(c3_head, text="📦 3. ข้อมูลที่ต้องการดึงจาก CNTIWEB (Sync Targets)", font=self.font_section, text_color=self.color_text_primary)
        lbl_c3_title.pack(side="left")
        
        c3_boxes = ctk.CTkFrame(card_targets, fg_color="transparent")
        c3_boxes.pack(fill="x", padx=16, pady=(0, 12))
        c3_boxes.grid_columnconfigure(0, weight=1)
        c3_boxes.grid_columnconfigure(1, weight=1)
        
        # Checkbox Leave
        self.var_sync_leave = ctk.BooleanVar(value=True)
        self.var_include_waiting = ctk.BooleanVar(value=True)
        box_l = ctk.CTkFrame(c3_boxes, fg_color=self.color_subtle_surface, border_width=1, border_color=self.color_border, corner_radius=8)
        box_l.grid(row=0, column=0, sticky="nsew", padx=(0, 8), pady=4)
        
        chk_l = ctk.CTkCheckBox(
            box_l,
            text="📅 วันลา (Online Leave System)",
            variable=self.var_sync_leave,
            font=self.font_body_bold,
            checkbox_width=24,
            checkbox_height=24,
            text_color=self.color_text_primary,
            fg_color=self.color_emerald,
            hover_color=self.color_emerald_hover
        )
        chk_l.pack(anchor="w", padx=14, pady=(10, 2))
        lbl_l_desc = ctk.CTkLabel(box_l, text="ดึงทั้งวันลาที่อนุมัติแล้ว (Complete) และรออนุมัติ (Waiting Approve) ไม่รวมรายการยกเลิก", font=self.font_sm, text_color=self.color_text_muted, anchor="w", wraplength=390, justify="left")
        lbl_l_desc.pack(anchor="w", fill="x", padx=(44, 12), pady=(0, 4))

        chk_wait = ctk.CTkCheckBox(
            box_l,
            text="รวมรายการสถานะ 'รออนุมัติ' (Waiting Approve) ด้วย",
            variable=self.var_include_waiting,
            font=self.font_sm,
            checkbox_width=20,
            checkbox_height=20,
            text_color=self.color_emerald,
            fg_color=self.color_emerald,
            hover_color=self.color_emerald_hover
        )
        chk_wait.pack(anchor="w", padx=(44, 12), pady=(0, 10))
        
        # Checkbox Attendance
        self.var_sync_att = ctk.BooleanVar(value=True)
        box_a = ctk.CTkFrame(c3_boxes, fg_color=self.color_subtle_surface, border_width=1, border_color=self.color_border, corner_radius=8)
        box_a.grid(row=0, column=1, sticky="nsew", padx=(8, 0), pady=4)
        
        chk_a = ctk.CTkCheckBox(
            box_a,
            text="⏰ ใบแจ้งเวลาทำงาน / ลืมสแกน (Attendance)",
            variable=self.var_sync_att,
            font=self.font_body_bold,
            checkbox_width=24,
            checkbox_height=24,
            text_color=self.color_text_primary,
            fg_color=self.color_primary,
            hover_color=self.color_primary_hover
        )
        chk_a.pack(anchor="w", padx=14, pady=(10, 2))
        lbl_a_desc = ctk.CTkLabel(box_a, text="ดึงรายการปฏิบัติงานนอกสถานที่และแจ้งลืมสแกนเข้า-ออก (ทั้งอนุมัติแล้วและรออนุมัติ)", font=self.font_sm, text_color=self.color_text_muted, anchor="w", wraplength=390, justify="left")
        lbl_a_desc.pack(anchor="w", fill="x", padx=(44, 12), pady=(0, 10))

        # ==============================================================
        # BENTO CARD 4: สถานะการประมวลผลสด และ KPI Cards
        # ==============================================================
        card_status = ctk.CTkFrame(scroll, fg_color=self.color_card_bg, border_width=1, border_color=self.color_border, corner_radius=12)
        card_status.pack(fill="x", pady=(0, 6))
        
        c4_head = ctk.CTkFrame(card_status, fg_color="transparent")
        c4_head.pack(fill="x", padx=16, pady=(12, 8))
        lbl_c4_title = ctk.CTkLabel(c4_head, text="📊 4. สถานะและสรุปผลการซิงค์ (Live Sync Status & KPI)", font=self.font_section, text_color=self.color_text_primary)
        lbl_c4_title.pack(side="left")
        
        # KPI Row
        kpi_row = ctk.CTkFrame(card_status, fg_color="transparent")
        kpi_row.pack(fill="x", padx=16, pady=(0, 12))
        kpi_row.grid_columnconfigure(0, weight=1)
        kpi_row.grid_columnconfigure(1, weight=1)
        kpi_row.grid_columnconfigure(2, weight=1)
        
        # KPI 1
        kpi_1 = ctk.CTkFrame(kpi_row, fg_color=self.color_subtle_surface, border_width=1, border_color=self.color_border, corner_radius=8, height=86)
        kpi_1.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        kpi_1.pack_propagate(False)
        self.lbl_kpi_leave = ctk.CTkLabel(kpi_1, text="0 รายการ", font=self.font_kpi_val, text_color=self.color_emerald)
        self.lbl_kpi_leave.pack(pady=(12, 0))
        lbl_kpi_1_t = ctk.CTkLabel(kpi_1, text="วันลาอนุมัติ (CNTIWEB)", font=self.font_kpi_lbl, text_color=self.color_text_muted)
        lbl_kpi_1_t.pack()
        
        # KPI 2
        kpi_2 = ctk.CTkFrame(kpi_row, fg_color=self.color_subtle_surface, border_width=1, border_color=self.color_border, corner_radius=8, height=86)
        kpi_2.grid(row=0, column=1, sticky="ew", padx=(4, 4))
        kpi_2.pack_propagate(False)
        self.lbl_kpi_att = ctk.CTkLabel(kpi_2, text="0 ฉบับ", font=self.font_kpi_val, text_color=self.color_primary)
        self.lbl_kpi_att.pack(pady=(12, 0))
        lbl_kpi_2_t = ctk.CTkLabel(kpi_2, text="ใบแจ้งเวลาในงวด", font=self.font_kpi_lbl, text_color=self.color_text_muted)
        lbl_kpi_2_t.pack()
        
        # KPI 3
        kpi_3 = ctk.CTkFrame(kpi_row, fg_color=self.color_subtle_surface, border_width=1, border_color=self.color_border, corner_radius=8, height=86)
        kpi_3.grid(row=0, column=2, sticky="ew", padx=(8, 0))
        kpi_3.pack_propagate(False)
        self.lbl_kpi_status = ctk.CTkLabel(kpi_3, text="พร้อมซิงค์", font=self.font_kpi_val, text_color=self.color_text_primary)
        self.lbl_kpi_status.pack(pady=(12, 0))
        lbl_kpi_3_t = ctk.CTkLabel(kpi_3, text="สถานะการประมวลผล", font=self.font_kpi_lbl, text_color=self.color_text_muted)
        lbl_kpi_3_t.pack()

        # Progress bar
        self.progress_bar = ctk.CTkProgressBar(card_status, height=12, corner_radius=6)
        self.progress_bar.pack(fill="x", padx=16, pady=(4, 8))
        self.progress_bar.set(0)
        self.progress_bar.configure(progress_color=self.color_emerald)
        
        # Status Label
        self.lbl_live_status = ctk.CTkLabel(
            card_status,
            text="พร้อมเชื่อมต่อระบบ — กรุณาตรวจสอบข้อมูลแล้วกดปุ่ม '⚡ เริ่มซิงค์ข้อมูลจาก CNTIWEB' ด้านล่าง",
            font=self.font_body_bold,
            text_color=self.color_text_muted,
            anchor="w",
            wraplength=960,
            justify="left"
        )
        self.lbl_live_status.pack(fill="x", padx=16, pady=(0, 14))



    def _toggle_password_visibility(self):
        """Toggle show/hide password."""
        self.show_password = not self.show_password
        if self.show_password:
            self.ent_pass.configure(show="")
            self.btn_eye.configure(text="🙈")
        else:
            self.ent_pass.configure(show="*")
            self.btn_eye.configure(text="👁️")

    def _refresh_departments_from_web(self):
        """User clicked refresh departments button."""
        username = self.ent_user.get().strip()
        password = self.ent_pass.get()
        if not username or not password:
            self.lbl_live_status.configure(text="⚠️ กรุณากรอกรหัสพนักงานและรหัสผ่านก่อนกดดึงรายชื่อหน่วยงาน", text_color=self.color_danger)
            return

        self.btn_refresh_dept.configure(state="disabled", text="🔄 กำลังดึงรายชื่อ...")
        self.lbl_live_status.configure(text="🔄 กำลังเชื่อมต่อ CNTIWEB เพื่อดึงรายชื่อหน่วยงานล่าสุด...", text_color=self.color_primary)
        threading.Thread(target=self._worker_refresh_departments, args=(username, password), daemon=True).start()

    def _worker_refresh_departments(self, username, password):
        """Background worker to fetch live department list from CNTIWEB."""
        try:
            session = create_session()
            ok_login, msg_login = login_cntiweb(session, username, password)
            if not ok_login:
                def _err():
                    self.btn_refresh_dept.configure(state="normal", text="🔄 ดึงรายชื่อหน่วยงานล่าสุดจากเว็บ")
                    self.lbl_live_status.configure(text=f"❌ เข้าสู่ระบบไม่สำเร็จ: {msg_login}", text_color=self.color_danger)
                self.after(0, _err)
                return

            live_depts = fetch_department_list(session)
            def _ok():
                self.btn_refresh_dept.configure(state="normal", text="🔄 ดึงรายชื่อหน่วยงานล่าสุดจากเว็บ")
                self._update_dept_dropdown(live_depts)
                self.lbl_live_status.configure(
                    text=f"✅ อัปเดตรายชื่อหน่วยงานล่าสุดสำเร็จ ({len(live_depts)} หน่วยงาน) เลือกตรงกับ Excel ออโต้",
                    text_color=self.color_emerald
                )
            self.after(0, _ok)
        except Exception as e:
            def _fail():
                self.btn_refresh_dept.configure(state="normal", text="🔄 ดึงรายชื่อหน่วยงานล่าสุดจากเว็บ")
                self.lbl_live_status.configure(text=f"⚠️ ดึงรายชื่อหน่วยงานล้มเหลว: {str(e)}", text_color=self.color_warning)
            self.after(0, _fail)

    def _auto_fetch_departments_on_init(self):
        """Silently fetch live departments on dialog open if credentials exist."""
        username = self.saved_creds.get("username", "").strip()
        password = self.saved_creds.get("password", "")
        if not username or not password:
            return
        try:
            session = create_session()
            ok, _ = login_cntiweb(session, username, password, timeout=10)
            if ok:
                live_depts = fetch_department_list(session, timeout=10)
                if live_depts:
                    self.after(0, lambda: self._update_dept_dropdown(live_depts))
        except Exception:
            pass

    def _update_dept_dropdown(self, depts):
        """Update combobox with live departments and re-match to Excel."""
        if not depts:
            return
        self.dept_options = [d["name"] for d in depts]
        self.combo_dept.configure(values=self.dept_options)
        
        # Match to Excel detected code or project name
        matched_opt = match_department_option(self.dept_options, self.detected_dept_code, self.detected_project_name)
        if matched_opt:
            self.combo_dept.set(matched_opt)

    def _extract_dept_code(self):
        """Extract dept code from selected combo value or text entry, normalizing 11856/11210 -> 1856/1210."""
        val = self.combo_dept.get().strip()
        return normalize_dept_code(val)

    def _start_sync_thread(self):
        """Validate inputs and launch sync in background thread."""
        if self.is_syncing:
            return
            
        username = self.ent_user.get().strip()
        password = self.ent_pass.get()
        if not username or not password:
            self.lbl_live_status.configure(text="⚠️ กรุณากรอกรหัสพนักงานและรหัสผ่าน CNTIWEB", text_color=self.color_danger)
            return
            
        if not self.var_sync_leave.get() and not self.var_sync_att.get():
            self.lbl_live_status.configure(text="⚠️ กรุณาเลือกอย่างน้อย 1 รายการข้อมูลที่ต้องการดึง", text_color=self.color_danger)
            return

        self.is_syncing = True
        self.btn_sync.configure(state="disabled", text="🔄 กำลังซิงค์ข้อมูล...")
        self.btn_apply.configure(state="disabled")
        self.btn_close.configure(state="disabled")
        self.progress_bar.set(0.1)
        self.lbl_kpi_status.configure(text="กำลังทำงาน...", text_color=self.color_primary)
        
        # Save credentials if remember me
        dept_code = self._extract_dept_code()
        save_credentials(username, password, remember=self.var_remember.get(), last_dept=dept_code)

        thread = threading.Thread(target=self._run_sync_worker, args=(username, password, dept_code), daemon=True)
        thread.start()

    def _run_sync_worker(self, username, password, dept_code):
        """Background worker performing HTTP requests."""
        try:
            # 1. Login
            self._update_status("🔄 [1/4] กำลังเข้าสู่ระบบ CNTIWEB...", 0.2, self.color_primary)
            session = create_session()
            ok_login, msg_login = login_cntiweb(session, username, password)
            if not ok_login:
                self._update_status(f"❌ เข้าสู่ระบบล้มเหลว: {msg_login}", 0.0, self.color_danger)
                self._finish_sync(success=False)
                return

            # ทำงานอัตโนมัติตอนล็อกอิน: อัปเดตรายชื่อหน่วยงานล่าสุดสดจากเซิร์ฟเวอร์
            try:
                live_depts = fetch_department_list(session, timeout=10)
                if live_depts:
                    self.after(0, lambda: self._update_dept_dropdown(live_depts))
            except Exception:
                pass

            self._update_status("✅ [2/4] เข้าสู่ระบบสำเร็จ กำลังดึงข้อมูลจากระบบ...", 0.35, self.color_emerald)
            time.sleep(0.3)

            # Determine storage folder
            base_dir = os.path.dirname(os.path.abspath(self.main_file)) if self.main_file and os.path.exists(self.main_file) else os.getcwd()
            downloads_dir = os.path.join(base_dir, "leave_downloads")
            os.makedirs(downloads_dir, exist_ok=True)
            
            year_val = self.combo_year.get().strip() or "2026"
            d1_val = self.ent_d1.get().strip()
            d2_val = self.ent_d2.get().strip()

            include_wait = bool(self.var_include_waiting.get()) if hasattr(self, "var_include_waiting") else True
            leave_msg_detail = ""

            # 2. Fetch Leave Data
            if self.var_sync_leave.get():
                self._update_status(f"🔄 [3/4] กำลังดึงข้อมูลวันลา ปี {year_val} (รวมสถานะ Waiting Approve)...", 0.55, self.color_primary)
                ok_l, df_l, total_l, msg_l = fetch_leave_data_from_cntiweb(session, year_val, dept_code, include_waiting=include_wait)
                if not ok_l:
                    self._update_status(f"⚠️ ข้อมูลวันลา: {msg_l}", 0.55, self.color_warning)
                else:
                    self.leave_count = total_l
                    leave_msg_detail = msg_l
                    leave_out_file = os.path.join(downloads_dir, f"CNTIWEB_Leave_{year_val}_Dept{dept_code}.xlsx")
                    export_dataframe_to_excel(df_l, leave_out_file)
                    self.downloaded_leave_path = leave_out_file
                    self.after(0, lambda tl=total_l: self.lbl_kpi_leave.configure(text=f"{tl:,} รายการ") if self.winfo_exists() else None)

            # 3. Fetch Attendance Data
            if self.var_sync_att.get():
                self._update_status(f"🔄 [4/4] กำลังดึงใบแจ้งเวลาทำงาน ช่วง {d1_val} ถึง {d2_val}...", 0.8, self.color_primary)
                ok_a, df_a, total_a, msg_a = fetch_attendance_data_from_cntiweb(session, dept_code, d1_val, d2_val, include_waiting=include_wait)
                if not ok_a:
                    self._update_status(f"⚠️ ใบแจ้งเวลา: {msg_a}", 0.8, self.color_warning)
                else:
                    self.att_count = total_a
                    att_out_file = os.path.join(downloads_dir, f"CNTIWEB_Attendance_Dept{dept_code}_{d1_val}_{d2_val}.xlsx")
                    export_dataframe_to_excel(df_a, att_out_file)
                    self.downloaded_att_path = att_out_file
                    self.after(0, lambda ta=total_a: self.lbl_kpi_att.configure(text=f"{ta:,} ฉบับ") if self.winfo_exists() else None)

            # Finish
            detail_part = f" — {leave_msg_detail}" if leave_msg_detail else ""
            self._update_status(
                f"🎉 ซิงค์ข้อมูลสำเร็จครบถ้วน! (วันลา: {self.leave_count:,} รายการ, ใบแจ้งเวลา: {self.att_count:,} ฉบับ){detail_part}",
                1.0,
                self.color_emerald
            )
            self._finish_sync(success=True)

        except Exception as e:
            self._update_status(f"❌ เกิดข้อผิดพลาดไม่คาดคิด: {str(e)}", 0.0, self.color_danger)
            self._finish_sync(success=False)

    def _update_status(self, text, progress, color):
        """Safely update UI labels and progress bar from background thread."""
        def _do():
            self.lbl_live_status.configure(text=text, text_color=color)
            self.progress_bar.set(progress)
        self.after(0, _do)

    def _finish_sync(self, success=True):
        """Enable action buttons when sync finishes."""
        def _do():
            self.is_syncing = False
            self.btn_close.configure(state="normal")
            self.btn_sync.configure(state="normal", text="⚡ ซิงค์ข้อมูลอีกครั้ง (Sync Again)")
            if success:
                self.lbl_kpi_status.configure(text="สำเร็จ 100%", text_color=self.color_emerald)
                self.btn_apply.configure(state="normal")
                # Auto apply to parent if callback available
                self._apply_to_parent()
            else:
                self.lbl_kpi_status.configure(text="ล้มเหลว", text_color=self.color_danger)
        self.after(0, _do)

    def _apply_to_parent(self):
        """Populate downloaded files into parent window entries."""
        applied_items = []
        target = self.app or self.parent
        if self.downloaded_leave_path and os.path.exists(self.downloaded_leave_path):
            if hasattr(target, "txt_appr"):
                target.txt_appr.delete(0, "end")
                target.txt_appr.insert(0, self.downloaded_leave_path)
                applied_items.append("วันลาอนุมัติ")
                
        if self.downloaded_att_path and os.path.exists(self.downloaded_att_path):
            if hasattr(target, "txt_att"):
                target.txt_att.delete(0, "end")
                target.txt_att.insert(0, self.downloaded_att_path)
                applied_items.append("ใบแจ้งเวลาทำงาน")

        if applied_items and hasattr(target, "save_current_settings"):
            target.save_current_settings()
        if applied_items and hasattr(target, "_refresh_file_ui"):
            target._refresh_file_ui()
            
        # Log to parent console
        if applied_items and hasattr(target, "log"):
            now_str = datetime.now().strftime("%H:%M:%S")
            target.log(f"[{now_str}] ☁️ ซิงค์ข้อมูลจาก CNTIWEB สำเร็จ: วันลา {self.leave_count:,} รายการ, ใบแจ้งเวลา {self.att_count:,} ฉบับ")
            target.log(f"[{now_str}] 📁 บันทึกไฟล์แคชไว้ที่: leave_downloads/ เพื่อใช้งานต่อเนื่อง")

        if self.on_success_callback:
            try:
                self.on_success_callback(self.downloaded_leave_path, self.downloaded_att_path)
            except Exception:
                pass

    def _apply_and_close(self):
        """Apply files and close dialog."""
        self._apply_to_parent()
        self.destroy()
