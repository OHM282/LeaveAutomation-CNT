# -*- coding: utf-8 -*-
"""
Fluent Adaptive Bento UI Components for CNT STAFF TIME AUTOMATION
Author: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK)
Design System: Microsoft Fluent 2 × Adaptive Bento × Windows Desktop Experience
Typography: Standard Senior-Friendly Tahoma & Tahoma Bold (Approved Enterprise Standard)
Version: 1.4.3
"""

import os
import re
import shutil
import tkinter as tk
from datetime import datetime
import customtkinter as ctk
from PIL import Image

def get_ui_font():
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

def get_ui_font_bold():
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
    return get_ui_font()

DEFAULT_UI_FONT = get_ui_font()
DEFAULT_UI_FONT_BOLD = get_ui_font_bold()
FONT_TAHOMA = DEFAULT_UI_FONT
FONT_TAHOMA_BOLD = DEFAULT_UI_FONT_BOLD

# -------------------------------------------------------------
# 1. Fluent 2 Semantic Design Tokens
# -------------------------------------------------------------

class FluentDesignTokens:
    """ระบบ Token สีและสไตล์ตามมาตรฐาน Microsoft Fluent 2"""

    LIGHT = {
        "APP_BG": "#F3F5F9",
        "SURFACE": "#FFFFFF",
        "SUBTLE_SURFACE": "#E8EDF5",
        "CARD_BORDER": "#E2E7EF",
        "TEXT_PRIMARY": "#1D2939",
        "TEXT_SECONDARY": "#667085",
        "ACCENT": "#2563EB",
        "ACCENT_HOVER": "#1D4ED8",
        "SUCCESS": "#16865C",
        "SUCCESS_HOVER": "#0E6243",
        "WARNING": "#A96808",
        "WARNING_BG": "#FEF3C7",
        "ERROR": "#C93636",
        "ERROR_BG": "#FEE2E2",
        "CONSOLE_BG": "#0F172A",
        "CONSOLE_TEXT": "#E2E8F0",
        "DROP_BG": "#F8FAFC",
        "DROP_BORDER": "#93C5FD",
        "PROGRESS_BG": "#E2E8F0"
    }

    DARK = {
        "APP_BG": "#171A21",
        "SURFACE": "#222731",
        "SUBTLE_SURFACE": "#2D3542",
        "CARD_BORDER": "#384252",
        "TEXT_PRIMARY": "#F1F5F9",
        "TEXT_SECONDARY": "#AAB4C3",
        "ACCENT": "#3B82F6",
        "ACCENT_HOVER": "#60A5FA",
        "SUCCESS": "#34D399",
        "SUCCESS_HOVER": "#10B981",
        "WARNING": "#FBBF24",
        "WARNING_BG": "#451A03",
        "ERROR": "#F87171",
        "ERROR_BG": "#450A0A",
        "CONSOLE_BG": "#0B0F19",
        "CONSOLE_TEXT": "#CBD5E1",
        "DROP_BG": "#1E2530",
        "DROP_BORDER": "#3B82F6",
        "PROGRESS_BG": "#334155"
    }

    @classmethod
    def get(cls, token_name, is_dark=False):
        table = cls.DARK if is_dark else cls.LIGHT
        return table.get(token_name, "#FFFFFF")


# -------------------------------------------------------------
# 2. Activity History Dialog (แทนที่ Developer Console เดิม)
# -------------------------------------------------------------

class ActivityHistoryDialog(ctk.CTkToplevel):
    """
    หน้าต่างโมดอลบันทึกประวัติการทำงานของระบบ (Activity History Log Viewer)
    ฟอนต์ Tahoma ตัวใหญ่ คมชัด สบายตา ไม่ทำให้ตัวหนังสือเพี้ยน
    """
    def __init__(self, parent, log_entries=None, icon_path=None):
        super().__init__(parent)
        self.parent = parent
        self.log_entries = list(log_entries or [])
        self.filtered_entries = list(self.log_entries)
        self.current_filter = "ALL"

        self.title("📋 ประวัติการทำงานของระบบ (Activity History) - STAFF TIME")
        w, h = 1000, 700
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(860, 560)

        if icon_path and os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self.setup_ui()
        self.lift()
        self.attributes("-topmost", True)
        self.after_idle(lambda: self.attributes("-topmost", False))
        self.grab_set()

    def setup_ui(self):
        # 1. Header Frame
        hdr = ctk.CTkFrame(self, fg_color=("#FFFFFF", "#222731"), corner_radius=0, height=84, border_width=1, border_color=("#E2E7EF", "#384252"))
        hdr.pack(fill="x")
        hdr.grid_columnconfigure(0, weight=1)

        t_box = ctk.CTkFrame(hdr, fg_color="transparent")
        t_box.pack(side="left", padx=22, pady=12)

        lbl_t = ctk.CTkLabel(
            t_box,
            text="📋 บันทึกประวัติการทำงานของระบบ (Activity History)",
            font=ctk.CTkFont(family=FONT_TAHOMA_BOLD, size=24, weight="bold"),
            text_color=("#0F172A", "#F8FAFC")
        )
        lbl_t.pack(anchor="w")

        lbl_sub = ctk.CTkLabel(
            t_box,
            text="บันทึกรายละเอียดขั้นตอนการตรวจสอบ การคัดกรองวันลา และผลลัพธ์การประมวลผลทั้งหมด",
            font=ctk.CTkFont(family=FONT_TAHOMA, size=18),
            text_color=("#64748B", "#94A3B8")
        )
        lbl_sub.pack(anchor="w", pady=(3, 0))

        # 2. Filter & Search Toolbar
        toolbar = ctk.CTkFrame(self, fg_color="transparent")
        toolbar.pack(fill="x", padx=20, pady=(12, 6))

        # Filter Pills
        pill_box = ctk.CTkFrame(toolbar, fg_color=("#E8EDF5", "#2D3542"), corner_radius=8, border_width=1, border_color=("#CBD5E1", "#384252"))
        pill_box.pack(side="left")

        self.btn_all = self._create_filter_btn(pill_box, "ทั้งหมด", "ALL", True)
        self.btn_succ = self._create_filter_btn(pill_box, "✅ สำเร็จ", "SUCCESS", False)
        self.btn_warn = self._create_filter_btn(pill_box, "⚠️ เตือน/ข้าม", "WARNING", False)
        self.btn_err = self._create_filter_btn(pill_box, "❌ ข้อผิดพลาด", "ERROR", False)

        # Search Bar
        self.entry_search = ctk.CTkEntry(
            toolbar,
            placeholder_text="🔍 ค้นหาในประวัติ...",
            font=ctk.CTkFont(family=FONT_TAHOMA, size=18),
            width=280,
            height=40,
            corner_radius=8
        )
        self.entry_search.pack(side="right")
        self.entry_search.bind("<KeyRelease>", lambda e: self.apply_filter())

        # 3. Log Content Textbox
        content_frame = ctk.CTkFrame(self, fg_color=("#FFFFFF", "#1E2530"), corner_radius=12, border_width=1, border_color=("#E2E7EF", "#384252"))
        content_frame.pack(fill="both", expand=True, padx=20, pady=(6, 10))

        self.txt_log = ctk.CTkTextbox(
            content_frame,
            corner_radius=10,
            font=ctk.CTkFont(family=FONT_TAHOMA, size=18),
            fg_color=("#0F172A", "#0B0F19"),
            text_color="#E2E8F0",
            wrap="word",
            border_width=0
        )
        self.txt_log.pack(fill="both", expand=True, padx=8, pady=8)

        # Tags styling
        try:
            tb = self.txt_log._textbox
            tb.tag_configure("tag_succ", foreground="#34D399", font=(FONT_TAHOMA_BOLD, 14, "bold"))
            tb.tag_configure("tag_warn", foreground="#FBBF24", font=(FONT_TAHOMA_BOLD, 14, "bold"))
            tb.tag_configure("tag_err", foreground="#F87171", font=(FONT_TAHOMA_BOLD, 14, "bold"))
            tb.tag_configure("tag_info", foreground="#60A5FA", font=(FONT_TAHOMA, 14))
            tb.tag_configure("tag_norm", foreground="#E2E8F0", font=(FONT_TAHOMA, 14))
        except Exception:
            pass

        # 4. Bottom Actions
        bot_bar = ctk.CTkFrame(self, fg_color="transparent")
        bot_bar.pack(fill="x", padx=20, pady=(0, 14))

        self.lbl_count = ctk.CTkLabel(
            bot_bar,
            text=f"รวมทั้งหมด {len(self.log_entries):,} รายการ",
            font=ctk.CTkFont(family=FONT_TAHOMA, size=18),
            text_color=("#64748B", "#94A3B8")
        )
        self.lbl_count.pack(side="left")

        btn_close = ctk.CTkButton(
            bot_bar,
            text="✕ ปิด",
            font=ctk.CTkFont(family=FONT_TAHOMA_BOLD, size=18, weight="bold"),
            fg_color="#334155",
            hover_color="#1E293B",
            width=100,
            height=42,
            corner_radius=8,
            command=self.destroy
        )
        btn_close.pack(side="right")

        btn_copy = ctk.CTkButton(
            bot_bar,
            text="📋 คัดลอกทั้งหมด",
            font=ctk.CTkFont(family=FONT_TAHOMA_BOLD, size=18),
            fg_color=("#E2E8F0", "#2D3542"),
            hover_color=("#CBD5E1", "#3B4758"),
            text_color=("#0F172A", "#F8FAFC"),
            width=160,
            height=42,
            corner_radius=8,
            command=self.copy_to_clipboard
        )
        btn_copy.pack(side="right", padx=8)

        btn_clear = ctk.CTkButton(
            bot_bar,
            text="🧹 ล้างประวัติ",
            font=ctk.CTkFont(family=FONT_TAHOMA_BOLD, size=18),
            fg_color=("#FEE2E2", "#450A0A"),
            hover_color=("#FECACA", "#5F0E0E"),
            text_color="#B91C1C",
            width=120,
            height=42,
            corner_radius=8,
            command=self.clear_logs
        )
        btn_clear.pack(side="right")

        self.render_logs()

    def _create_filter_btn(self, parent, text, f_val, is_active):
        btn = ctk.CTkButton(
            parent,
            text=text,
            font=ctk.CTkFont(family=FONT_TAHOMA_BOLD, size=17, weight="bold" if is_active else "normal"),
            fg_color="#2563EB" if is_active else "transparent",
            hover_color="#1D4ED8" if is_active else ("#CBD5E1", "#384252"),
            text_color="#FFFFFF" if is_active else ("#334155", "#E2E8F0"),
            height=36,
            corner_radius=6,
            command=lambda: self.set_filter(f_val)
        )
        btn.pack(side="left", padx=2, pady=2)
        return btn

    def set_filter(self, f_val):
        self.current_filter = f_val
        for btn, key in [(self.btn_all, "ALL"), (self.btn_succ, "SUCCESS"), (self.btn_warn, "WARNING"), (self.btn_err, "ERROR")]:
            active = (key == f_val)
            btn.configure(
                fg_color="#2563EB" if active else "transparent",
                text_color="#FFFFFF" if active else ("#334155", "#E2E8F0")
            )
        self.apply_filter()

    def append_log_item(self, ts, level, msg):
        item = (ts, level, msg)
        self.log_entries.append(item)
        self.apply_filter()

    def apply_filter(self):
        query = self.entry_search.get().strip().lower()
        res = []
        for item in self.log_entries:
            ts, lvl, msg = item
            if self.current_filter == "SUCCESS" and lvl != "SUCCESS":
                continue
            if self.current_filter == "WARNING" and lvl != "WARNING":
                continue
            if self.current_filter == "ERROR" and lvl != "ERROR":
                continue
            if query and query not in msg.lower() and query not in str(ts).lower():
                continue
            res.append(item)
        self.filtered_entries = res
        self.render_logs()

    def render_logs(self):
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0", "end")

        for ts, lvl, msg in self.filtered_entries:
            tag = "tag_norm"
            if lvl == "SUCCESS": tag = "tag_succ"
            elif lvl == "WARNING": tag = "tag_warn"
            elif lvl == "ERROR": tag = "tag_err"
            elif lvl == "INFO": tag = "tag_info"

            line_str = f"[{ts}] {msg}\n"
            self.txt_log.insert("end", line_str, tag)

        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")
        self.lbl_count.configure(text=f"แสดง {len(self.filtered_entries):,} จากทั้งหมด {len(self.log_entries):,} รายการ")

    def copy_to_clipboard(self):
        txt = "\n".join([f"[{ts}] {msg}" for ts, lvl, msg in self.filtered_entries])
        self.clipboard_clear()
        self.clipboard_append(txt)

    def clear_logs(self):
        self.log_entries = []
        self.filtered_entries = []
        if hasattr(self.parent, 'log_entries'):
            self.parent.log_entries.clear()
        self.render_logs()


# -------------------------------------------------------------
# 3. Smart File Card Component (ฟอนต์ Tahoma ขนาดใหญ่ ชัดเจน ไม่เพี้ยน)
# -------------------------------------------------------------

class SmartFileCard(ctk.CTkFrame):
    """
    การ์ดไฟล์อัจฉริยะ ออกแบบตาม Modern Upload Component (Microsoft Fluent 2):
    - หัวข้อไฟล์ ชัดเจน ไม่ตกหล่น
    - ไอคอนไฟล์สีเด่น (XLSX, LEAVE, ATT)
    - ชื่อไฟล์ สถานะ และความคืบหน้า (Progress Bar)
    - กล่องวิเคราะห์โครงสร้างไฟล์ Excel (STAFF TIME Smart Analysis)
    """
    def __init__(self, parent, title_label, file_type_badge="XLSX", badge_color="#2563EB", on_browse=None, on_remove=None):
        super().__init__(
            parent,
            fg_color=("#FFFFFF", "#1E2530"),
            corner_radius=12,
            border_width=1.5,
            border_color=("#E2E7EF", "#384252")
        )
        self.title_label = title_label
        self.file_type_badge = file_type_badge
        self.badge_color = badge_color
        self.on_browse = on_browse
        self.on_remove = on_remove
        self.current_filepath = ""

        self.setup_ui()

    def setup_ui(self):
        # 1. แถวบน: หัวข้อการ์ดด้านซ้าย + ปุ่มจัดการด้านขวา
        self.head_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.head_frame.pack(fill="x", padx=14, pady=(10, 4))

        self.lbl_title = ctk.CTkLabel(
            self.head_frame,
            text=self.title_label,
            font=ctk.CTkFont(family=DEFAULT_UI_FONT_BOLD, size=25, weight="bold"),
            text_color=("#0F172A", "#F8FAFC"),
            anchor="w"
        )
        self.lbl_title.pack(side="left", fill="x", expand=True)

        self.btn_box = ctk.CTkFrame(self.head_frame, fg_color="transparent")
        self.btn_box.pack(side="right")

        self.btn_action = ctk.CTkButton(
            self.btn_box,
            text="📂 เลือกไฟล์",
            font=ctk.CTkFont(family=DEFAULT_UI_FONT_BOLD, size=23, weight="bold"),
            fg_color=("#EFF6FF", "#1E293B"),
            hover_color=("#DBEAFE", "#334155"),
            text_color="#2563EB",
            height=36,
            width=100,
            corner_radius=7,
            command=self._on_action_click
        )
        self.btn_action.pack(side="left")

        self.btn_remove = ctk.CTkButton(
            self.btn_box,
            text="✕",
            font=ctk.CTkFont(family=DEFAULT_UI_FONT_BOLD, size=16, weight="bold"),
            fg_color=("#F1F5F9", "#2D3542"),
            hover_color=("#FEE2E2", "#450A0A"),
            text_color=("#64748B", "#F87171"),
            height=36,
            width=36,
            corner_radius=7,
            command=self._on_remove_click
        )

        # 2. แถวกลาง: ไอคอน Badge + ชื่อไฟล์/ขนาด/สถานะ + ติ๊กถูก
        self.detail_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.detail_frame.pack(fill="x", padx=14, pady=(2, 6))

        self.badge_frame = ctk.CTkFrame(
            self.detail_frame,
            fg_color=self.badge_color,
            corner_radius=8,
            width=56,
            height=48
        )
        self.badge_frame.pack(side="left", padx=(0, 10))
        self.badge_frame.pack_propagate(False)

        self.lbl_badge_text = ctk.CTkLabel(
            self.badge_frame,
            text=self.file_type_badge,
            font=ctk.CTkFont(family=DEFAULT_UI_FONT_BOLD, size=16, weight="bold"),
            text_color="#FFFFFF"
        )
        self.lbl_badge_text.place(relx=0.5, rely=0.5, anchor="center")

        # ติ๊กถูกสีฟ้าวงกลม (ตาม reference image)
        self.lbl_check = ctk.CTkLabel(
            self.detail_frame,
            text="✓",
            font=ctk.CTkFont(family=DEFAULT_UI_FONT_BOLD, size=16, weight="bold"),
            fg_color="#2563EB",
            text_color="#FFFFFF",
            corner_radius=14,
            width=28,
            height=28
        )

        self.text_frame = ctk.CTkFrame(self.detail_frame, fg_color="transparent")
        self.text_frame.pack(side="left", fill="x", expand=True)

        self.lbl_filename = ctk.CTkLabel(
            self.text_frame,
            text="คลิกเลือกไฟล์ หรือลากมาวางที่นี่",
            font=ctk.CTkFont(family=DEFAULT_UI_FONT_BOLD, size=21, weight="bold"),
            text_color=("#64748B", "#94A3B8"),
            anchor="w"
        )
        self.lbl_filename.pack(anchor="w", fill="x")

        self.lbl_meta = ctk.CTkLabel(
            self.text_frame,
            text="ยังไม่ได้เลือกไฟล์",
            font=ctk.CTkFont(family=DEFAULT_UI_FONT, size=19),
            text_color=("#94A3B8", "#64748B"),
            anchor="w"
        )
        self.lbl_meta.pack(anchor="w", fill="x", pady=(1, 0))

        # 3. แถวล่าง: Progress Bar สไตล์ Modern Upload (ตาม reference image)
        self.prog_bar = ctk.CTkProgressBar(
            self,
            height=6,
            corner_radius=3,
            fg_color=("#E2E8F0", "#334155"),
            progress_color="#2563EB"
        )
        self.prog_bar.pack(fill="x", padx=14, pady=(2, 10))
        self.prog_bar.set(0.0)

        # 4. กล่องวิเคราะห์โครงสร้างไฟล์ Excel (STAFF TIME Smart Analysis)
        self.analysis_box = ctk.CTkFrame(
            self,
            fg_color=("#F0FDF4", "#0D281E"),
            border_width=1,
            border_color=("#86EFAC", "#1E6545"),
            corner_radius=8
        )
        self.lbl_analysis_title = ctk.CTkLabel(
            self.analysis_box,
            text="📊 ผลการวิเคราะห์โครงสร้างไฟล์ Excel (STAFF TIME Analysis):",
            font=ctk.CTkFont(family=DEFAULT_UI_FONT_BOLD, size=18, weight="bold"),
            text_color=("#16865C", "#34D399"),
            anchor="w"
        )
        self.lbl_analysis_title.pack(anchor="w", padx=12, pady=(8, 2))

        self.lbl_analysis_body = ctk.CTkLabel(
            self.analysis_box,
            text="",
            font=ctk.CTkFont(family=DEFAULT_UI_FONT, size=16),
            text_color=("#0F172A", "#E2E8F0"),
            justify="left",
            anchor="w"
        )
        self.lbl_analysis_body.pack(anchor="w", padx=12, pady=(0, 8))

    def set_file(self, filepath, meta_text=""):
        if not filepath or not os.path.exists(filepath):
            self.clear_file()
            return

        self.current_filepath = filepath
        fname = os.path.basename(filepath)
        fsize = os.path.getsize(filepath) / 1024.0 # KB
        size_str = f"{fsize:,.1f} KB" if fsize < 1024 else f"{(fsize/1024.0):,.2f} MB"

        display_name = fname
        if len(fname) > 34:
            display_name = fname[:20] + "..." + fname[-11:]

        self.lbl_filename.configure(text=display_name, text_color=("#0F172A", "#F8FAFC"))
        sub = f"{size_str} • {meta_text}" if meta_text else f"{size_str} • พร้อมประมวลผล (Completed)"
        self.lbl_meta.configure(text=sub, text_color=("#16865C", "#34D399"))

        self.prog_bar.set(1.0)
        self.lbl_check.pack(side="right", padx=(8, 0))
        self.btn_action.configure(text="🔄 เปลี่ยน")
        self.btn_remove.pack(side="left", padx=(6, 0))
        self.configure(border_color=("#86EFAC", "#10B981"))

    def show_analysis(self, project_name="", dept_code="", cycle_str="", sheet_count=0, work_rule_desc=""):
        lines = []
        if project_name or dept_code:
            dept_part = f"รหัส {dept_code}" if dept_code else ""
            proj_part = project_name.strip().rstrip(' -:') if project_name else ""
            comb = " - ".join(filter(None, [proj_part, dept_part]))
            lines.append(f"• โครงการ / แผนก:  {comb}")
        if cycle_str:
            lines.append(f"• รอบการทำงาน:  {cycle_str}")
        rule_text = work_rule_desc if work_rule_desc else "ตัดรอบสาย 07:30 น. (ตรงเวลา 0 นาที) | เวลาทำงานปกติ 07:30 - 16:30 น."
        lines.append(f"• กฎเวลาเข้างาน:  {rule_text}")
        if sheet_count > 0:
            lines.append(f"• แผ่นงานที่ตรวจพบ:  {sheet_count} ชีตวันทำงาน (พร้อมประมวลผล)")
        
        self.lbl_analysis_body.configure(text="\n".join(lines))
        self.analysis_box.pack(fill="x", padx=14, pady=(2, 10))

    def hide_analysis(self):
        try:
            self.analysis_box.pack_forget()
        except Exception:
            pass

    def clear_file(self):
        self.current_filepath = ""
        self.hide_analysis()
        self.lbl_filename.configure(text="คลิกเลือกไฟล์ หรือลากมาวางที่นี่", text_color=("#64748B", "#94A3B8"))
        self.lbl_meta.configure(text="ยังไม่ได้เลือกไฟล์", text_color=("#94A3B8", "#64748B"))
        self.prog_bar.set(0.0)
        self.lbl_check.pack_forget()
        self.btn_remove.pack_forget()
        self.btn_action.configure(text="📂 เลือกไฟล์")
        self.configure(border_color=("#E2E7EF", "#384252"))

    def _on_action_click(self):
        if self.on_browse:
            self.on_browse()

    def _on_remove_click(self):
        self.clear_file()
        if self.on_remove:
            self.on_remove()


# -------------------------------------------------------------
# 4. Overwrite Confirmation Dialog
# -------------------------------------------------------------

class OverwriteConfirmationDialog(ctk.CTkToplevel):
    """
    หน้าต่างยืนยันความปลอดภัยก่อนทำการบันทึกทับไฟล์เดิมโดยตรง (ไม่สร้าง Backup)
    เน้นฟอนต์ Tahoma ตัวใหญ่ อ่านง่าย สบายตา
    """
    def __init__(self, parent, target_filepath, on_confirm=None, icon_path=None):
        super().__init__(parent)
        self.parent = parent
        self.target_filepath = target_filepath
        self.on_confirm = on_confirm
        self.confirmed = False

        self.title("⚠️ ยืนยันการบันทึกทับไฟล์เดิมโดยตรง (ไม่สร้าง Backup)")
        w, h = 660, 420
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.resizable(False, False)

        if icon_path and os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self.setup_ui()
        self.lift()
        self.attributes("-topmost", True)
        self.grab_set()

    def setup_ui(self):
        # 1. Warning Banner
        banner = ctk.CTkFrame(self, fg_color=("#FEF3C7", "#451A03"), corner_radius=12, border_width=1.5, border_color=("#F59E0B", "#B45309"))
        banner.pack(fill="x", padx=20, pady=(20, 14))

        hdr_row = ctk.CTkFrame(banner, fg_color="transparent")
        hdr_row.pack(anchor="w", padx=16, pady=(14, 6))

        lbl_ico = ctk.CTkLabel(hdr_row, text="⚠️", font=ctk.CTkFont(size=28))
        lbl_ico.pack(side="left", padx=(0, 10))

        lbl_title = ctk.CTkLabel(
            hdr_row,
            text="คำเตือนสำคัญ: บันทึกทับไฟล์เดิม (ไม่สร้าง Backup)",
            font=ctk.CTkFont(family=FONT_TAHOMA_BOLD, size=22, weight="bold"),
            text_color=("#92400E", "#FDE68A")
        )
        lbl_title.pack(side="left")

        msg = (
            "ท่านกำลังเลือกบันทึกผลลัพธ์ทับไฟล์ปลายทางโดยตรง โดย 'ไม่สร้างไฟล์สำรอง (No Backup)'\n"
            "ระบบจะมี Safe Staging ตรวจสอบความถูกต้องก่อนเขียนทับเสมอ"
        )
        lbl_desc = ctk.CTkLabel(
            banner,
            text=msg,
            font=ctk.CTkFont(family=FONT_TAHOMA, size=19),
            text_color=("#78350F", "#FEF3C7"),
            justify="left"
        )
        lbl_desc.pack(anchor="w", padx=16, pady=(0, 14))

        # 2. Target File Card
        file_box = ctk.CTkFrame(self, fg_color=("#FFFFFF", "#222731"), corner_radius=10, border_width=1, border_color=("#E2E7EF", "#384252"))
        file_box.pack(fill="x", padx=20, pady=(0, 18))

        lbl_target_t = ctk.CTkLabel(
            file_box,
            text="🎯 ไฟล์ปลายทางที่จะถูกเขียนทับ:",
            font=ctk.CTkFont(family=FONT_TAHOMA_BOLD, size=19, weight="bold"),
            text_color=("#475569", "#94A3B8")
        )
        lbl_target_t.pack(anchor="w", padx=14, pady=(10, 2))

        lbl_path = ctk.CTkLabel(
            file_box,
            text=self.target_filepath,
            font=ctk.CTkFont(family=FONT_TAHOMA_BOLD, size=20, weight="bold"),
            text_color=("#DC2626", "#F87171"),
            wraplength=600,
            justify="left"
        )
        lbl_path.pack(anchor="w", padx=14, pady=(0, 12))

        # 3. Action Buttons
        btn_bar = ctk.CTkFrame(self, fg_color="transparent")
        btn_bar.pack(fill="x", padx=20, pady=(0, 16))

        btn_cancel = ctk.CTkButton(
            btn_bar,
            text="ยกเลิก (Cancel)",
            font=ctk.CTkFont(family=FONT_TAHOMA_BOLD, size=19, weight="bold"),
            fg_color=("#E2E8F0", "#334155"),
            hover_color=("#CBD5E1", "#1E293B"),
            text_color=("#0F172A", "#F8FAFC"),
            height=48,
            width=180,
            corner_radius=8,
            command=self.destroy
        )
        btn_cancel.pack(side="left")

        btn_confirm = ctk.CTkButton(
            btn_bar,
            text="⚠️ ยืนยันบันทึกทับ (Overwrite)",
            font=ctk.CTkFont(family=FONT_TAHOMA_BOLD, size=19, weight="bold"),
            fg_color="#DC2626",
            hover_color="#B91C1C",
            text_color="#FFFFFF",
            height=48,
            width=280,
            corner_radius=8,
            command=self._confirm_and_close
        )
        btn_confirm.pack(side="right")

    def _confirm_and_close(self):
        self.confirmed = True
        self.destroy()
        if self.on_confirm:
            self.on_confirm()


# -------------------------------------------------------------
# 5. Startup Game Splash Screen (แสดงผลทันที 0ms + อยู่ให้ชื่นชมนาน 3.5 วินาที)
# -------------------------------------------------------------

class GameSplashScreen:
    """
    หน้าต่างเปิดโปรแกรมสไตล์ภาพยนตร์เกมฟอร์มยักษ์ (AAA Game Launch Splash Screen)
    - ปรากฏบนจอทันที (0ms lag) ไม่มีการดีเลย์
    - แสดงภาพอาร์ตเวิร์กเมกะโปรเจกต์ Data Center พร้อมสัญลักษณ์นีออน CNT เรืองแสงสีฟ้าสดใส
    - แสดงผลต่อเนื่อง 3.2 - 3.5 วินาที เพื่อให้ผู้ใช้ได้รับชมอาร์ตเวิร์กอย่างเต็มอิ่ม
    - หลอดความคืบหน้า HUD ตัวอักษร Tahoma ตัวหนา คมชัด
    - คลิกหรือกด Space/Escape เพื่อข้ามได้ทันทีตลอดเวลา
    """
    def __init__(self, root, splash_img_path, on_finish=None):
        self.root = root
        self.splash_img_path = splash_img_path
        self.on_finish = on_finish
        self.finished = False

        self.splash = ctk.CTkToplevel(root)
        self.splash.overrideredirect(True)
        self.splash.attributes("-topmost", True)
        self.splash.attributes("-alpha", 1.0) # แสดงผล 100% ทันที ไม่ต้องรอเฟดช้า

        w, h = 640, 390
        sw = self.splash.winfo_screenwidth()
        sh = self.splash.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.splash.geometry(f"{w}x{h}+{x}+{y}")

        self.setup_ui(w, h)
        # บังคับให้หน้าต่างวาดบนหน้าจอทันทีใน 50ms แรก
        try:
            self.splash.update()
        except Exception:
            pass

        self.run_sequence()

    def setup_ui(self, w, h):
        main_box = ctk.CTkFrame(
            self.splash,
            corner_radius=16,
            fg_color="#0F172A",
            border_width=2,
            border_color="#00E5FF"
        )
        main_box.pack(fill="both", expand=True)

        # ตรวจสอบภาพพรีสเกล 640x390 เพื่อโหลดแบบเร็วกว่า 1ms
        dir_name = os.path.dirname(self.splash_img_path)
        fast_path = os.path.join(dir_name, "splash_game_art_640.jpg")
        img_to_open = fast_path if os.path.exists(fast_path) else self.splash_img_path

        if os.path.exists(img_to_open):
            try:
                raw_img = Image.open(img_to_open)
                ctk_img = ctk.CTkImage(light_image=raw_img, dark_image=raw_img, size=(w - 4, h - 4))
                lbl_img = ctk.CTkLabel(main_box, text="", image=ctk_img, corner_radius=14)
                lbl_img.place(relx=0.5, rely=0.5, anchor="center")
            except Exception:
                pass

        # Bottom HUD Overlay
        hud = ctk.CTkFrame(main_box, fg_color=("#0F172A", "#0B0F19"), corner_radius=10, height=80)
        hud.place(relx=0.5, rely=0.87, anchor="center", relwidth=0.92)

        self.lbl_status = ctk.CTkLabel(
            hud,
            text="INITIALIZING CHRISTIANI & NIELSEN CORE SYSTEMS...",
            font=ctk.CTkFont(family=FONT_TAHOMA_BOLD, size=15, weight="bold"),
            text_color="#00E5FF"
        )
        self.lbl_status.pack(anchor="w", padx=18, pady=(10, 4))

        self.prog = ctk.CTkProgressBar(
            hud,
            height=8,
            corner_radius=4,
            fg_color="#1E293B",
            progress_color="#00E5FF"
        )
        self.prog.pack(fill="x", padx=18, pady=(0, 10))
        self.prog.set(0.10)

        # คลิกเมาส์ หรือกด Space / Esc เพื่อข้ามได้ทันที
        self.splash.bind("<Button-1>", lambda e: self.finish())
        self.splash.bind("<Key>", lambda e: self.finish())

    def run_sequence(self):
        # ลำดับเวลาแสดงผลรวม 3.2 วินาที สวยงาม เต็มอิ่ม
        steps = [
            (600, 0.35, "LOADING 2026 - 2027 COMPANY HOLIDAY RULES (30 DAYS)..."),
            (1400, 0.65, "CONNECTING CNTIWEB UNIVERSAL CLOUD ENGINE..."),
            (2200, 0.88, "PREPARING MICROSOFT FLUENT ADAPTIVE BENTO WORKSPACE..."),
            (3000, 1.00, "SYSTEM READY • LAUNCHING STAFF TIME AUTOMATION..."),
            (3400, 1.00, None)
        ]
        for delay, val, txt in steps:
            if txt:
                self.splash.after(delay, lambda v=val, t=txt: self._update_hud(v, t))
            else:
                self.splash.after(delay, self.finish)

    def _update_hud(self, val, txt):
        if self.finished:
            return
        try:
            self.prog.set(val)
            self.lbl_status.configure(text=txt)
        except Exception:
            pass

    def finish(self):
        if self.finished:
            return
        self.finished = True
        try:
            self.splash.destroy()
        except Exception:
            pass
        if self.on_finish:
            self.on_finish()
