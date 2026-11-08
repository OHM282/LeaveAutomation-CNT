# -*- coding: utf-8 -*-
"""
Fluent Adaptive Bento UI Components for CNT STAFF TIME AUTOMATION
Author: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK)
Design System: Microsoft Fluent 2 × Adaptive Bento × Windows Desktop Experience
Version: 1.4.3
"""

import os
import re
import shutil
import tkinter as tk
from datetime import datetime
import customtkinter as ctk
from PIL import Image

# -------------------------------------------------------------
# 1. Fluent 2 Semantic Design Tokens
# -------------------------------------------------------------

class FluentDesignTokens:
    """ระบบ Token สีและสไตล์ตามมาตรฐาน Microsoft Fluent 2"""

    # Light Theme Tokens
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

    # Dark Theme Tokens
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
    แทนที่กล่องคอนโซลเดิมบนหน้าจอหลัก ทำให้หน้าจอหลักสะอาดตาและเป็นระเบียบ
    """
    def __init__(self, parent, log_entries=None, icon_path=None):
        super().__init__(parent)
        self.parent = parent
        self.log_entries = list(log_entries or [])
        self.filtered_entries = list(self.log_entries)
        self.current_filter = "ALL"

        self.title("📋 ประวัติการทำงานของระบบ (Activity History) - STAFF TIME")
        w, h = 980, 680
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(840, 520)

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
        hdr = ctk.CTkFrame(self, fg_color=("#FFFFFF", "#222731"), corner_radius=0, height=80, border_width=1, border_color=("#E2E7EF", "#384252"))
        hdr.pack(fill="x")
        hdr.grid_columnconfigure(0, weight=1)

        t_box = ctk.CTkFrame(hdr, fg_color="transparent")
        t_box.pack(side="left", padx=20, pady=12)

        lbl_t = ctk.CTkLabel(
            t_box,
            text="📋 บันทึกประวัติการทำงานของระบบ (Activity History)",
            font=ctk.CTkFont(family="Segoe UI", size=22, weight="bold"),
            text_color=("#0F172A", "#F8FAFC")
        )
        lbl_t.pack(anchor="w")

        lbl_sub = ctk.CTkLabel(
            t_box,
            text="บันทึกรายละเอียดขั้นตอนการตรวจสอบ การคัดกรองวันลา และผลลัพธ์การประมวลผลทั้งหมด",
            font=ctk.CTkFont(family="Segoe UI", size=14),
            text_color=("#64748B", "#94A3B8")
        )
        lbl_sub.pack(anchor="w", pady=(2, 0))

        # 2. Filter & Search Toolbar
        toolbar = ctk.CTkFrame(self, fg_color="transparent")
        toolbar.pack(fill="x", padx=18, pady=(12, 6))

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
            font=ctk.CTkFont(family="Segoe UI", size=14),
            width=260,
            height=36,
            corner_radius=8
        )
        self.entry_search.pack(side="right")
        self.entry_search.bind("<KeyRelease>", lambda e: self.apply_filter())

        # 3. Log Content Textbox
        content_frame = ctk.CTkFrame(self, fg_color=("#FFFFFF", "#1E2530"), corner_radius=12, border_width=1, border_color=("#E2E7EF", "#384252"))
        content_frame.pack(fill="both", expand=True, padx=18, pady=(6, 10))

        self.txt_log = ctk.CTkTextbox(
            content_frame,
            corner_radius=10,
            font=ctk.CTkFont(family="Cascadia Code, Consolas, Courier New", size=13),
            fg_color=("#0F172A", "#0B0F19"),
            text_color="#E2E8F0",
            wrap="word",
            border_width=0
        )
        self.txt_log.pack(fill="both", expand=True, padx=8, pady=8)

        # Tags styling
        try:
            tb = self.txt_log._textbox
            tb.tag_configure("tag_succ", foreground="#34D399", font=("Cascadia Code", 11, "bold"))
            tb.tag_configure("tag_warn", foreground="#FBBF24", font=("Cascadia Code", 11, "bold"))
            tb.tag_configure("tag_err", foreground="#F87171", font=("Cascadia Code", 11, "bold"))
            tb.tag_configure("tag_info", foreground="#60A5FA", font=("Cascadia Code", 11))
            tb.tag_configure("tag_norm", foreground="#E2E8F0", font=("Cascadia Code", 11))
        except Exception:
            pass

        # 4. Bottom Actions
        bot_bar = ctk.CTkFrame(self, fg_color="transparent")
        bot_bar.pack(fill="x", padx=18, pady=(0, 14))

        self.lbl_count = ctk.CTkLabel(
            bot_bar,
            text=f"รวมทั้งหมด {len(self.log_entries):,} รายการ",
            font=ctk.CTkFont(family="Segoe UI", size=14),
            text_color=("#64748B", "#94A3B8")
        )
        self.lbl_count.pack(side="left")

        btn_close = ctk.CTkButton(
            bot_bar,
            text="✕ ปิด",
            font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
            fg_color="#334155",
            hover_color="#1E293B",
            width=90,
            height=38,
            corner_radius=8,
            command=self.destroy
        )
        btn_close.pack(side="right")

        btn_copy = ctk.CTkButton(
            bot_bar,
            text="📋 คัดลอกทั้งหมด",
            font=ctk.CTkFont(family="Segoe UI", size=14),
            fg_color=("#E2E8F0", "#2D3542"),
            hover_color=("#CBD5E1", "#3B4758"),
            text_color=("#0F172A", "#F8FAFC"),
            width=130,
            height=38,
            corner_radius=8,
            command=self.copy_to_clipboard
        )
        btn_copy.pack(side="right", padx=8)

        btn_clear = ctk.CTkButton(
            bot_bar,
            text="🧹 ล้างประวัติ",
            font=ctk.CTkFont(family="Segoe UI", size=14),
            fg_color=("#FEE2E2", "#450A0A"),
            hover_color=("#FECACA", "#5F0E0E"),
            text_color="#B91C1C",
            width=100,
            height=38,
            corner_radius=8,
            command=self.clear_logs
        )
        btn_clear.pack(side="right")

        self.render_logs()

    def _create_filter_btn(self, parent, text, f_val, is_active):
        btn = ctk.CTkButton(
            parent,
            text=text,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold" if is_active else "normal"),
            fg_color="#2563EB" if is_active else "transparent",
            hover_color="#1D4ED8" if is_active else ("#CBD5E1", "#384252"),
            text_color="#FFFFFF" if is_active else ("#334155", "#E2E8F0"),
            height=32,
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
# 3. Smart File Card Component (ตามดีไซน์รูปอ้างอิง)
# -------------------------------------------------------------

class SmartFileCard(ctk.CTkFrame):
    """
    การ์ดไฟล์อัจฉริยะ ออกแบบตาม Modern Upload Component:
    - ไอคอนไฟล์สีเด่น (XLSX, CSV)
    - ชื่อไฟล์ขนาดอ่านง่าย ชัดเจน ไม่ถูกตัดจนอ่านไม่ออก
    - ขนาดไฟล์และสถานะตรวจสอบ (Validation Badge)
    - หลอดความคืบหน้า (Progress Bar) 100% สไตล์ Fluent
    - ปุ่มเปลี่ยนไฟล์ (🔄) และปุ่มลบไฟล์ (✕ / 🗑️)
    - รองรับ Drag & Drop โดยตรงลงบนการ์ด
    """
    def __init__(self, parent, title_label, file_type_badge="XLSX", badge_color="#16865C", on_browse=None, on_remove=None):
        super().__init__(
            parent,
            fg_color=("#FFFFFF", "#222731"),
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
        self.grid_columnconfigure(1, weight=1)

        # 1. Left Icon Badge (e.g. DOC / XLS style from image)
        self.badge_frame = ctk.CTkFrame(
            self,
            fg_color=self.badge_color,
            corner_radius=10,
            width=52,
            height=52
        )
        self.badge_frame.grid(row=0, column=0, rowspan=2, padx=(14, 12), pady=12)
        self.badge_frame.grid_propagate(False)

        self.lbl_badge_text = ctk.CTkLabel(
            self.badge_frame,
            text=self.file_type_badge,
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            text_color="#FFFFFF"
        )
        self.lbl_badge_text.place(relx=0.5, rely=0.5, anchor="center")

        # 2. File Title & Name
        info_frame = ctk.CTkFrame(self, fg_color="transparent")
        info_frame.grid(row=0, column=1, sticky="w", pady=(10, 2))

        self.lbl_title = ctk.CTkLabel(
            info_frame,
            text=self.title_label,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=("#475569", "#94A3B8")
        )
        self.lbl_title.pack(anchor="w")

        self.lbl_filename = ctk.CTkLabel(
            info_frame,
            text="ยังไม่ได้เลือกไฟล์ (คลิกเลือกไฟล์ หรือลากไฟล์มาวาง)",
            font=ctk.CTkFont(family="Segoe UI", size=16, weight="bold"),
            text_color=("#94A3B8", "#64748B"),
            anchor="w"
        )
        self.lbl_filename.pack(anchor="w", pady=(1, 2))

        self.lbl_meta = ctk.CTkLabel(
            info_frame,
            text="รอการเลือกไฟล์...",
            font=ctk.CTkFont(family="Segoe UI", size=13),
            text_color=("#64748B", "#94A3B8")
        )
        self.lbl_meta.pack(anchor="w")

        # 3. Right Action Buttons & Status Checkmark
        btn_box = ctk.CTkFrame(self, fg_color="transparent")
        btn_box.grid(row=0, column=2, rowspan=2, padx=(8, 14), pady=10, sticky="e")

        # Checkmark Badge (Blue Circle from image)
        self.lbl_check = ctk.CTkLabel(
            btn_box,
            text="✓",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            fg_color="#2563EB",
            text_color="#FFFFFF",
            corner_radius=12,
            width=26,
            height=26
        )
        self.lbl_check.pack(side="right", padx=(8, 0))
        self.lbl_check.pack_forget() # Initially hidden

        # Browse / Replace Button
        self.btn_action = ctk.CTkButton(
            btn_box,
            text="📂 เลือกไฟล์",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            fg_color=("#EFF6FF", "#1E293B"),
            hover_color=("#DBEAFE", "#334155"),
            text_color="#2563EB",
            height=36,
            width=105,
            corner_radius=8,
            command=self._on_action_click
        )
        self.btn_action.pack(side="right", padx=(4, 0))

        # Remove / Clear Button
        self.btn_remove = ctk.CTkButton(
            btn_box,
            text="✕",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            fg_color=("#F1F5F9", "#2D3542"),
            hover_color=("#FEE2E2", "#450A0A"),
            text_color=("#64748B", "#F87171"),
            height=36,
            width=36,
            corner_radius=8,
            command=self._on_remove_click
        )
        self.btn_remove.pack(side="right")
        self.btn_remove.pack_forget() # Initially hidden

        # 4. Fluent Progress Bar (Matches the blue bar in reference image)
        self.prog_bar = ctk.CTkProgressBar(
            self,
            height=5,
            corner_radius=3,
            fg_color=("#E2E8F0", "#334155"),
            progress_color="#2563EB"
        )
        self.prog_bar.grid(row=2, column=0, columnspan=3, sticky="ew", padx=14, pady=(0, 10))
        self.prog_bar.set(0.0)

    def set_file(self, filepath, meta_text=""):
        if not filepath or not os.path.exists(filepath):
            self.clear_file()
            return

        self.current_filepath = filepath
        fname = os.path.basename(filepath)
        fsize = os.path.getsize(filepath) / 1024.0 # KB
        size_str = f"{fsize:,.1f} KB" if fsize < 1024 else f"{(fsize/1024.0):,.2f} MB"

        self.lbl_filename.configure(text=fname, text_color=("#0F172A", "#F8FAFC"))
        sub = f"{size_str} • {meta_text}" if meta_text else f"{size_str} • พร้อมประมวลผล"
        self.lbl_meta.configure(text=sub, text_color=("#16865C", "#34D399"))

        # Visual state loaded
        self.prog_bar.set(1.0)
        self.lbl_check.pack(side="right", padx=(8, 0))
        self.btn_action.configure(text="🔄 เปลี่ยน")
        self.btn_remove.pack(side="right", padx=(0, 6))
        self.configure(border_color=("#86EFAC", "#10B981"))

    def clear_file(self):
        self.current_filepath = ""
        self.lbl_filename.configure(text="ยังไม่ได้เลือกไฟล์ (คลิกเลือกไฟล์ หรือลากไฟล์มาวาง)", text_color=("#94A3B8", "#64748B"))
        self.lbl_meta.configure(text="รอการเลือกไฟล์...", text_color=("#64748B", "#94A3B8"))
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
# 4. Overwrite Confirmation Dialog (สำหรับ Save Mode ใหม่)
# -------------------------------------------------------------

class OverwriteConfirmationDialog(ctk.CTkToplevel):
    """
    หน้าต่างยืนยันความปลอดภัยก่อนทำการบันทึกทับไฟล์เดิมโดยตรง (ไม่สร้าง Backup)
    เน้นการเตือนภัยด้วยสีส้ม/แดง เพื่อป้องกันความเสียหายของข้อมูลอย่างสูงสุด
    """
    def __init__(self, parent, target_filepath, on_confirm=None, icon_path=None):
        super().__init__(parent)
        self.parent = parent
        self.target_filepath = target_filepath
        self.on_confirm = on_confirm
        self.confirmed = False

        self.title("⚠️ ยืนยันการบันทึกทับไฟล์เดิมโดยตรง (ไม่สร้าง Backup)")
        w, h = 600, 380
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

        lbl_ico = ctk.CTkLabel(hdr_row, text="⚠️", font=ctk.CTkFont(size=26))
        lbl_ico.pack(side="left", padx=(0, 10))

        lbl_title = ctk.CTkLabel(
            hdr_row,
            text="คำเตือนสำคัญ: บันทึกทับไฟล์เดิม (ไม่สร้าง Backup)",
            font=ctk.CTkFont(family="Segoe UI", size=17, weight="bold"),
            text_color=("#92400E", "#FDE68A")
        )
        lbl_title.pack(side="left")

        msg = (
            "ท่านกำลังเลือกบันทึกผลลัพธ์ทับไฟล์ปลายทางโดยตรง โดย 'ไม่สร้างไฟล์สำรอง (No Backup)'\n"
            "หากยืนยัน ข้อมูลเดิมในไฟล์ปลายทางจะถูกเขียนทับทันที และไม่สามารถย้อนคืนได้"
        )
        lbl_desc = ctk.CTkLabel(
            banner,
            text=msg,
            font=ctk.CTkFont(family="Segoe UI", size=14),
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
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=("#475569", "#94A3B8")
        )
        lbl_target_t.pack(anchor="w", padx=14, pady=(10, 2))

        lbl_path = ctk.CTkLabel(
            file_box,
            text=self.target_filepath,
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            text_color=("#DC2626", "#F87171"),
            wraplength=540,
            justify="left"
        )
        lbl_path.pack(anchor="w", padx=14, pady=(0, 10))

        # 3. Action Buttons
        btn_bar = ctk.CTkFrame(self, fg_color="transparent")
        btn_bar.pack(fill="x", padx=20, pady=(0, 16))

        btn_cancel = ctk.CTkButton(
            btn_bar,
            text="ยกเลิก (Cancel)",
            font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
            fg_color=("#E2E8F0", "#334155"),
            hover_color=("#CBD5E1", "#1E293B"),
            text_color=("#0F172A", "#F8FAFC"),
            height=46,
            width=150,
            corner_radius=8,
            command=self.destroy
        )
        btn_cancel.pack(side="left")

        btn_confirm = ctk.CTkButton(
            btn_bar,
            text="⚠️ ยืนยันบันทึกทับ (Overwrite)",
            font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
            fg_color="#DC2626",
            hover_color="#B91C1C",
            text_color="#FFFFFF",
            height=46,
            width=240,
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
# 5. Startup Game Splash Screen
# -------------------------------------------------------------

class GameSplashScreen:
    """
    หน้าต่างเปิดโปรแกรมสไตล์ภาพยนตร์เกมฟอร์มยักษ์ (AAA Game Launch Splash Screen)
    - แสดงภาพอาร์ตเวิร์กเมกะโปรเจกต์ Data Center ยามค่ำคืน
    - โลโก้ Christiani & Nielsen แท้ 100% เรืองแสงนีออนสีฟ้า-ขาว
    - หลอดโหลดความคืบหน้าแบบไหลลื่น พร้อมตัวอักษรบอกสถานะ
    - Smooth Fade-in และ Fade-out ไร้ขอบ ลอยอยู่กึ่งกลางจอ
    """
    def __init__(self, root, splash_img_path, on_finish=None):
        self.root = root
        self.splash_img_path = splash_img_path
        self.on_finish = on_finish
        self.alpha = 0.0

        self.splash = ctk.CTkToplevel(root)
        self.splash.overrideredirect(True)
        self.splash.attributes("-topmost", True)
        self.splash.attributes("-alpha", 0.0)

        w, h = 640, 390
        sw = self.splash.winfo_screenwidth()
        sh = self.splash.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.splash.geometry(f"{w}x{h}+{x}+{y}")

        self.setup_ui(w, h)
        self.fade_in()

    def setup_ui(self, w, h):
        main_box = ctk.CTkFrame(
            self.splash,
            corner_radius=16,
            fg_color="#0F172A",
            border_width=2,
            border_color="#0284C7"
        )
        main_box.pack(fill="both", expand=True)

        if os.path.exists(self.splash_img_path):
            try:
                raw_img = Image.open(self.splash_img_path)
                ctk_img = ctk.CTkImage(light_image=raw_img, dark_image=raw_img, size=(w - 4, h - 4))
                lbl_img = ctk.CTkLabel(main_box, text="", image=ctk_img, corner_radius=14)
                lbl_img.place(relx=0.5, rely=0.5, anchor="center")
            except Exception:
                pass

        # Bottom HUD Overlay
        hud = ctk.CTkFrame(main_box, fg_color=("#0F172A", "#0B0F19"), corner_radius=10, height=76)
        hud.place(relx=0.5, rely=0.88, anchor="center", relwidth=0.92)

        self.lbl_status = ctk.CTkLabel(
            hud,
            text="INITIALIZING SYSTEM SAFEGUARDS...",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color="#38BDF8"
        )
        self.lbl_status.pack(anchor="w", padx=16, pady=(10, 4))

        self.prog = ctk.CTkProgressBar(
            hud,
            height=6,
            corner_radius=3,
            fg_color="#1E293B",
            progress_color="#38BDF8"
        )
        self.prog.pack(fill="x", padx=16, pady=(0, 10))
        self.prog.set(0.1)

        # Allow user to skip immediately with click or escape
        self.splash.bind("<Button-1>", lambda e: self.finish())
        self.splash.bind("<Escape>", lambda e: self.finish())

    def fade_in(self):
        if self.alpha < 1.0:
            self.alpha += 0.08
            if self.alpha > 1.0: self.alpha = 1.0
            self.splash.attributes("-alpha", self.alpha)
            self.splash.after(20, self.fade_in)
        else:
            self.run_sequence()

    def run_sequence(self):
        steps = [
            (250, 0.35, "LOADING 2026 - 2027 COMPANY HOLIDAYS (30 DAYS)..."),
            (550, 0.70, "CONNECTING CNTIWEB UNIVERSAL CLOUD ENGINE..."),
            (850, 0.95, "CONFIGURING FLUENT ADAPTIVE WORKSPACE..."),
            (1150, 1.0, "SYSTEM READY"),
            (1350, 1.0, None)
        ]
        for delay, val, txt in steps:
            if txt:
                self.splash.after(delay, lambda v=val, t=txt: self._update_hud(v, t))
            else:
                self.splash.after(delay, self.fade_out)

    def _update_hud(self, val, txt):
        try:
            self.prog.set(val)
            self.lbl_status.configure(text=txt)
        except Exception:
            pass

    def fade_out(self):
        if self.alpha > 0.0:
            self.alpha -= 0.1
            if self.alpha < 0.0: self.alpha = 0.0
            self.splash.attributes("-alpha", self.alpha)
            self.splash.after(20, self.fade_out)
        else:
            self.finish()

    def finish(self):
        try:
            self.splash.destroy()
        except Exception:
            pass
        if self.on_finish:
            self.on_finish()
