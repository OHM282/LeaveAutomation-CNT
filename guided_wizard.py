# -*- coding: utf-8 -*-
"""
Senior-Friendly Game-Like 6-Stage Guided Wizard ("โหมดง่ายทีละขั้น / โหมดคนแก่")
for CNT STAFF TIME AUTOMATION.
Shows 1 clear stage, 1 clear primary action button, live auto-detected completion status,
and 1-click Skip for any stage already completed.
"""

import os
import threading
from datetime import date, timedelta
import customtkinter as ctk
from tkinter import filedialog, messagebox

from fluent_ui import FluentDesignTokens
from period_engine import (
    SHIFT_OPTIONS,
    GRACE_OPTIONS,
    parse_flexible_date,
    inspect_workbook_workflow_status,
    setup_new_period_in_workbook,
    toggle_audit_highlight_in_workbook,
)


STAGES = [
    {"id": 1, "short": "1. เลือกไฟล์", "title": "เลือกไฟล์ STAFF TIME ประจำงวด", "icon": "📂",
     "desc": "เลือกไฟล์ Excel STAFF TIME ของโครงการที่ต้องการทำงานก่อนเริ่มด่านถัดไป"},
    {"id": 2, "short": "2. ตั้งงวดใหม่", "title": "ตั้งงวดงานใหม่ (Setup Period)", "icon": "🗓️",
     "desc": "สร้างชีตรายวัน 14–21 วัน และตั้งกะทำงานจากในโปรแกรมโดยไม่ต้องเปิด Excel (ถ้าสร้างไว้แล้วกดข้ามได้เลย)"},
    {"id": 3, "short": "3. สแกนนิ้ว", "title": "นำเข้าเวลาสแกนนิ้วมือ", "icon": "👆",
     "desc": "กรอกไฟล์เวลาสแกนนิ้วลงชีตรายวันทั้งหมดให้อัตโนมัติ (ถ้ากรอกไว้แล้วกดข้ามได้)"},
    {"id": 4, "short": "4. ดึงวันลา", "title": "ดึงวันลาและใบแจ้งเวลาออนไลน์", "icon": "☁️",
     "desc": "เชื่อมต่อ CNTIWEB เพื่อดึงข้อมูลวันลาและใบแจ้งเวลาทำงานของงวดนี้เข้าโปรแกรม"},
    {"id": 5, "short": "5. ประมวลผล", "title": "ประมวลผลและบันทึกข้อมูล", "icon": "⚡",
     "desc": "กรอกวันลา, ใบแจ้งเวลา, แก้สูตร Total/DEMO อัตโนมัติ พร้อมสำรองต้นฉบับใน Backup_STAFF_TIME"},
    {"id": 6, "short": "6. ตรวจผล", "title": "ตรวจข้อมูลขาด & เปิดดูไฟล์ผลลัพธ์", "icon": "🏁",
     "desc": "ตรวจสอบรายชื่อที่ลืมสแกน, เปิดไฮไลต์สีบนหน้าแรก และเปิดดูไฟล์ Excel รอบสุดท้าย"},
]


class GuidedWizardFrame(ctk.CTkFrame):
    """
    หน้าจอโหมดง่าย (ทีละขั้นแบบเล่นเกม 6 ด่าน) ออกแบบเฉพาะสำหรับผู้ใหญ่:
    - 1 หน้าจอ = 1 งานใหญ่ = 1 ปุ่มหลักชัดเจน ไม่รกตา
    - ตรวจสถานะไฟล์อัตโนมัติ (Smart Auto-Detect) ขึ้นเครื่องหมาย ✅ ด่านที่ทำไปแล้ว
    - มีปุ่ม 'ข้ามด่านนี้' ชัดเจนทุกด่าน และแถบปุ่มล่างปักหมุดไม่หายในทุกความละเอียดหน้าจอ
    """

    def __init__(self, master, app):
        super().__init__(master, fg_color="transparent")
        self.app = app
        self.current_stage = 1
        self.wb_status = {}
        self._busy = False
        self._step_buttons = {}

        self.font_family = app.font_family
        self.font_family_bold = app.font_family_bold

        self._build_shell()
        self.refresh_status(auto_jump=False)

    def _tok(self, name):
        is_dark = (ctk.get_appearance_mode().lower() == "dark")
        return FluentDesignTokens.get(name, is_dark)

    def _get_main_file(self):
        return self.app.txt_main.get().strip() if hasattr(self.app, "txt_main") else ""

    def _get_appr_file(self):
        return self.app.txt_appr.get().strip() if hasattr(self.app, "txt_appr") else ""

    def _get_att_file(self):
        return self.app.txt_att.get().strip() if hasattr(self.app, "txt_att") else ""

    def _set_app_entry(self, entry_attr, value):
        ent = getattr(self.app, entry_attr, None)
        if ent is not None:
            ent.delete(0, "end")
            if value:
                ent.insert(0, value)

    def _build_shell(self):
        # 1. แถบ Stepper 6 ด่าน (ด้านบน)
        self.stepper_bar = ctk.CTkFrame(
            self,
            fg_color=self._tok("SURFACE"),
            border_width=1,
            border_color=self._tok("CARD_BORDER"),
            corner_radius=12,
        )
        self.stepper_bar.pack(side="top", fill="x", padx=18, pady=(10, 6))

        step_grid = ctk.CTkFrame(self.stepper_bar, fg_color="transparent")
        step_grid.pack(fill="x", padx=12, pady=10)
        for idx, st in enumerate(STAGES):
            step_grid.grid_columnconfigure(idx, weight=1)
            btn = ctk.CTkButton(
                step_grid,
                text=f"{st['icon']} {st['short']}",
                font=ctk.CTkFont(family=self.font_family_bold, size=16),
                height=42,
                corner_radius=10,
                command=lambda sid=st["id"]: self.go_to_stage(sid),
            )
            btn.grid(row=0, column=idx, padx=4, sticky="ew")
            self._step_buttons[st["id"]] = btn

        # 2. แถบปุ่มนำทางด้านล่าง (ปักหมุด side="bottom" ก่อนพื้นที่ Scroll เพื่อไม่ให้ปุ่มหลุดจอ)
        self.nav_bar = ctk.CTkFrame(
            self,
            fg_color=self._tok("SURFACE"),
            border_width=1,
            border_color=self._tok("CARD_BORDER"),
            corner_radius=12,
        )
        self.nav_bar.pack(side="bottom", fill="x", padx=18, pady=(6, 12))

        nav_inner = ctk.CTkFrame(self.nav_bar, fg_color="transparent")
        nav_inner.pack(fill="x", padx=16, pady=10)

        self.btn_prev = ctk.CTkButton(
            nav_inner,
            text="◀ ย้อนกลับ",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            height=46,
            width=155,
            corner_radius=10,
            fg_color=self._tok("SUBTLE_SURFACE"),
            hover_color=self._tok("CARD_BORDER"),
            text_color=self._tok("TEXT_PRIMARY"),
            command=self._on_prev,
        )
        self.btn_prev.pack(side="left")

        self.lbl_nav_progress = ctk.CTkLabel(
            nav_inner,
            text="ด่านที่ 1 จาก 6",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            text_color=self._tok("TEXT_SECONDARY"),
        )
        self.lbl_nav_progress.pack(side="left", expand=True)

        self.btn_refresh = ctk.CTkButton(
            nav_inner,
            text="🔄 ตรวจสถานะใหม่",
            font=ctk.CTkFont(family=self.font_family_bold, size=16),
            height=46,
            width=165,
            corner_radius=10,
            fg_color=self._tok("SUBTLE_SURFACE"),
            hover_color=self._tok("CARD_BORDER"),
            text_color=self._tok("TEXT_PRIMARY"),
            command=lambda: self.refresh_status(auto_jump=False),
        )
        self.btn_refresh.pack(side="right", padx=(8, 0))

        self.btn_next = ctk.CTkButton(
            nav_inner,
            text="ข้ามไปด่านถัดไป ⏭",
            font=ctk.CTkFont(family=self.font_family_bold, size=18),
            height=46,
            width=220,
            corner_radius=10,
            fg_color=self._tok("ACCENT"),
            hover_color=self._tok("ACCENT_HOVER"),
            text_color="#FFFFFF",
            command=self._on_next,
        )
        self.btn_next.pack(side="right")

        # 3. พื้นที่กลางแสดงการ์ดด่านปัจจุบัน (Scrollable)
        self.stage_scroll = ctk.CTkScrollableFrame(self, fg_color="transparent")
        self.stage_scroll.pack(side="top", fill="both", expand=True, padx=18, pady=4)

        self.stage_card = ctk.CTkFrame(
            self.stage_scroll,
            fg_color=self._tok("SURFACE"),
            border_width=1.5,
            border_color=self._tok("CARD_BORDER"),
            corner_radius=16,
        )
        self.stage_card.pack(fill="x", padx=24, pady=10)

    def apply_theme(self):
        """อัปเดตสีเมื่อผู้ใช้สลับโหมด สว่าง / มืด"""
        try:
            self.stepper_bar.configure(fg_color=self._tok("SURFACE"), border_color=self._tok("CARD_BORDER"))
            self.nav_bar.configure(fg_color=self._tok("SURFACE"), border_color=self._tok("CARD_BORDER"))
            self.stage_card.configure(fg_color=self._tok("SURFACE"), border_color=self._tok("CARD_BORDER"))
            self.btn_prev.configure(fg_color=self._tok("SUBTLE_SURFACE"), hover_color=self._tok("CARD_BORDER"), text_color=self._tok("TEXT_PRIMARY"))
            self.btn_refresh.configure(fg_color=self._tok("SUBTLE_SURFACE"), hover_color=self._tok("CARD_BORDER"), text_color=self._tok("TEXT_PRIMARY"))
            self.lbl_nav_progress.configure(text_color=self._tok("TEXT_SECONDARY"))
            self._render_current_stage()
        except Exception:
            pass

    def _is_stage_done(self, sid):
        st = self.wb_status or {}
        mf = self._get_main_file()
        af = self._get_appr_file()
        tf = self._get_att_file()
        main_ok = bool(mf and os.path.exists(mf))
        if sid == 1:
            return main_ok
        if sid == 2:
            return main_ok and st.get("daily_sheet_count", 0) > 0
        if sid == 3:
            return main_ok and bool(st.get("has_fingerprint_data", False))
        if sid == 4:
            has_loaded = bool((af and os.path.exists(af)) or (tf and os.path.exists(tf)))
            return has_loaded or bool(st.get("has_leave_or_slip_data", False))
        if sid == 5:
            return main_ok and bool(st.get("has_leave_or_slip_data", False))
        if sid == 6:
            return main_ok and (bool(st.get("has_unrecorded_sheet", False)) or bool(st.get("audit_highlight_on", False)))
        return False

    def refresh_status(self, auto_jump=False):
        """สแกนไฟล์ STAFF TIME เพื่ออัปเดตสถานะทั้ง 6 ด่านอัตโนมัติ"""
        fp = self._get_main_file()
        if fp and os.path.exists(fp):
            self.wb_status = inspect_workbook_workflow_status(fp)
        else:
            self.wb_status = {}

        if auto_jump and self._is_stage_done(1) and self.current_stage == 1:
            self.current_stage = 2

        self._update_stepper_visuals()
        self._render_current_stage()

    def _update_stepper_visuals(self):
        for st in STAGES:
            sid = st["id"]
            btn = self._step_buttons[sid]
            done = self._is_stage_done(sid)
            is_cur = (sid == self.current_stage)
            prefix = "✅ " if done else f"{st['icon']} "
            if is_cur:
                btn.configure(
                    text=f"● {st['short']}",
                    fg_color=self._tok("ACCENT"),
                    hover_color=self._tok("ACCENT_HOVER"),
                    text_color="#FFFFFF",
                )
            elif done:
                btn.configure(
                    text=f"{prefix}{st['short']}",
                    fg_color=("#DCFCE7", "#14532D"),
                    hover_color=("#BBF7D0", "#166534"),
                    text_color=("#15803D", "#86EFAC"),
                )
            else:
                btn.configure(
                    text=f"{prefix}{st['short']}",
                    fg_color=self._tok("SUBTLE_SURFACE"),
                    hover_color=self._tok("CARD_BORDER"),
                    text_color=self._tok("TEXT_PRIMARY"),
                )

        self.lbl_nav_progress.configure(text=f"ด่านที่ {self.current_stage} จาก 6")
        self.btn_prev.configure(state="normal" if self.current_stage > 1 else "disabled")

        if self.current_stage >= 6:
            self.btn_next.configure(
                text="🏠 กลับด่านที่ 1",
                fg_color=self._tok("SUCCESS"),
                hover_color=self._tok("SUCCESS_HOVER"),
            )
        else:
            cur_done = self._is_stage_done(self.current_stage)
            if cur_done:
                self.btn_next.configure(
                    text="ไปด่านถัดไป ▶",
                    fg_color=self._tok("SUCCESS"),
                    hover_color=self._tok("SUCCESS_HOVER"),
                )
            else:
                self.btn_next.configure(
                    text="ข้ามด่านนี้ ⏭",
                    fg_color=self._tok("ACCENT"),
                    hover_color=self._tok("ACCENT_HOVER"),
                )

    def go_to_stage(self, sid):
        if self._busy:
            return
        mf = self._get_main_file()
        if sid > 1 and not (mf and os.path.exists(mf)):
            messagebox.showwarning("ยังไม่ได้เลือกไฟล์", "กรุณาเลือกไฟล์ STAFF TIME ในด่านที่ 1 ก่อนครับ")
            self.current_stage = 1
        else:
            self.current_stage = max(1, min(6, sid))
        self._update_stepper_visuals()
        self._render_current_stage()

    def _on_prev(self):
        if self.current_stage > 1:
            self.go_to_stage(self.current_stage - 1)

    def _on_next(self):
        if self.current_stage >= 6:
            self.go_to_stage(1)
        else:
            self.go_to_stage(self.current_stage + 1)

    def _clear_stage_card(self):
        for w in self.stage_card.winfo_children():
            w.destroy()

    def _build_stage_header(self, stage_meta, status_text, is_done):
        hdr = ctk.CTkFrame(self.stage_card, fg_color="transparent")
        hdr.pack(fill="x", padx=28, pady=(24, 10))

        top_row = ctk.CTkFrame(hdr, fg_color="transparent")
        top_row.pack(fill="x")

        ctk.CTkLabel(
            top_row,
            text=f"  ด่านที่ {stage_meta['id']} / 6  ",
            font=ctk.CTkFont(family=self.font_family_bold, size=17),
            fg_color=self._tok("ACCENT"),
            text_color="#FFFFFF",
            corner_radius=8,
            height=34,
        ).pack(side="left")

        pill_bg = ("#DCFCE7", "#14532D") if is_done else ("#FEF3C7", "#451A03")
        pill_fg = ("#15803D", "#86EFAC") if is_done else ("#B45309", "#FCD34D")
        ctk.CTkLabel(
            top_row,
            text=f"  {status_text}  ",
            font=ctk.CTkFont(family=self.font_family_bold, size=16),
            fg_color=pill_bg,
            text_color=pill_fg,
            corner_radius=8,
            height=34,
        ).pack(side="right")

        ctk.CTkLabel(
            hdr,
            text=f"{stage_meta['icon']}  {stage_meta['title']}",
            font=ctk.CTkFont(family=self.font_family_bold, size=26),
            text_color=self._tok("TEXT_PRIMARY"),
            anchor="w",
        ).pack(fill="x", pady=(14, 4))

        ctk.CTkLabel(
            hdr,
            text=stage_meta["desc"],
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color=self._tok("TEXT_SECONDARY"),
            anchor="w",
            wraplength=920,
            justify="left",
        ).pack(fill="x")

        # เส้นคั่นนุ่ม
        ctk.CTkFrame(self.stage_card, height=1, fg_color=self._tok("CARD_BORDER")).pack(fill="x", padx=28, pady=(8, 16))

    def _render_current_stage(self):
        self._clear_stage_card()
        meta = STAGES[self.current_stage - 1]
        done = self._is_stage_done(self.current_stage)

        if self.current_stage == 1:
            self._render_stage_1(meta, done)
        elif self.current_stage == 2:
            self._render_stage_2(meta, done)
        elif self.current_stage == 3:
            self._render_stage_3(meta, done)
        elif self.current_stage == 4:
            self._render_stage_4(meta, done)
        elif self.current_stage == 5:
            self._render_stage_5(meta, done)
        elif self.current_stage == 6:
            self._render_stage_6(meta, done)

    # ---------------------------------------------------------
    # ด่านที่ 1: เลือกไฟล์ STAFF TIME
    # ---------------------------------------------------------
    def _render_stage_1(self, meta, done):
        st = self.wb_status
        status_txt = f"✅ เลือกไฟล์แล้ว ({st.get('filename', '')})" if done else "⏳ รอเลือกไฟล์ STAFF TIME"
        self._build_stage_header(meta, status_txt, done)

        body = ctk.CTkFrame(self.stage_card, fg_color="transparent")
        body.pack(fill="x", padx=28, pady=(0, 26))

        info_box = ctk.CTkFrame(body, fg_color=self._tok("SUBTLE_SURFACE"), corner_radius=12)
        info_box.pack(fill="x", pady=(0, 18))

        if done:
            summary = (
                f"📄 ไฟล์ที่เลือก: {st.get('filename', os.path.basename(self._get_main_file()))}\n"
                f"🗓️ งวดปัจจุบันในไฟล์: {st.get('period_text', '-')} ({st.get('daily_sheet_count', 0)} วัน)  |  "
                f"กะ: {st.get('shift_text', '-')}\n"
                f"👆 สแกนนิ้ว: {st.get('scan_rows_count', 0)} แถว  |  "
                f"📋 วันลา/ใบแจ้งฯ: {st.get('leave_rows_count', 0)} รายการ"
            )
        else:
            summary = "ยังไม่ได้เลือกไฟล์ STAFF TIME — กดปุ่มสีน้ำเงินด้านล่างเพื่อเลือกไฟล์ .xlsm หรือ .xlsx ของโครงการครับ"

        ctk.CTkLabel(
            info_box,
            text=summary,
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color=self._tok("TEXT_PRIMARY"),
            justify="left",
            wraplength=900,
        ).pack(anchor="w", padx=20, pady=16)

        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(fill="x")

        ctk.CTkButton(
            btn_row,
            text="📂 เลือกไฟล์ STAFF TIME (.xlsm / .xlsx)",
            font=ctk.CTkFont(family=self.font_family_bold, size=22),
            height=58,
            corner_radius=12,
            fg_color=self._tok("ACCENT"),
            hover_color=self._tok("ACCENT_HOVER"),
            text_color="#FFFFFF",
            command=self._pick_main_file,
        ).pack(fill="x")

    def _pick_main_file(self):
        fp = filedialog.askopenfilename(
            title="เลือกไฟล์ STAFF TIME (.xlsm / .xlsx)",
            filetypes=[("Excel Files", "*.xlsm *.xlsx"), ("All Files", "*.*")],
        )
        if fp:
            self._set_app_entry("txt_main", fp)
            try:
                self.app._auto_detect_columns_from_file(fp)
                self.app._refresh_file_ui()
                self.app.save_current_settings()
            except Exception:
                pass
            self.app.show_toast(f"เลือกไฟล์ {os.path.basename(fp)} เรียบร้อย", "success")
            self.refresh_status(auto_jump=False)

    # ---------------------------------------------------------
    # ด่านที่ 2: ตั้งงวดงานใหม่ (Pure Python SetupNewPeriod)
    # ---------------------------------------------------------
    def _render_stage_2(self, meta, done):
        st = self.wb_status
        status_txt = f"✅ มีชีตรายวันแล้ว ({st.get('period_text', '-')} : {st.get('daily_sheet_count', 0)} วัน)" if done else "⏳ ยังไม่มีชีตรายวัน"
        self._build_stage_header(meta, status_txt, done)

        body = ctk.CTkFrame(self.stage_card, fg_color="transparent")
        body.pack(fill="x", padx=28, pady=(0, 24))

        # คำนวณวันที่เริ่มต้นแนะนำ (วันถัดจากงวดเดิม 1 วัน หรือวันนี้)
        if st.get("period_end"):
            next_start = st["period_end"] + timedelta(days=1)
        else:
            next_start = date.today()
        next_end_14 = next_start + timedelta(days=13)

        form = ctk.CTkFrame(body, fg_color=self._tok("SUBTLE_SURFACE"), corner_radius=12)
        form.pack(fill="x", pady=(0, 14))

        # แถววันที่ + ปุ่มลัด 14 วัน / 21 วัน
        r1 = ctk.CTkFrame(form, fg_color="transparent")
        r1.pack(fill="x", padx=18, pady=(16, 8))

        ctk.CTkLabel(r1, text="📅 วันเริ่มงวด (วว/ดด/คศ):", font=ctk.CTkFont(family=self.font_family_bold, size=18), text_color=self._tok("TEXT_PRIMARY")).pack(side="left")
        self.ent_start = ctk.CTkEntry(r1, width=160, height=42, font=ctk.CTkFont(family=self.font_family_bold, size=18), justify="center")
        self.ent_start.insert(0, next_start.strftime("%d/%m/%Y"))
        self.ent_start.pack(side="left", padx=(10, 18))

        ctk.CTkLabel(r1, text="ถึงวันที่:", font=ctk.CTkFont(family=self.font_family_bold, size=18), text_color=self._tok("TEXT_PRIMARY")).pack(side="left")
        self.ent_end = ctk.CTkEntry(r1, width=160, height=42, font=ctk.CTkFont(family=self.font_family_bold, size=18), justify="center")
        self.ent_end.insert(0, next_end_14.strftime("%d/%m/%Y"))
        self.ent_end.pack(side="left", padx=(10, 14))

        def _set_span(days):
            s_d = parse_flexible_date(self.ent_start.get()) or date.today()
            e_d = s_d + timedelta(days=days - 1)
            self.ent_end.delete(0, "end")
            self.ent_end.insert(0, e_d.strftime("%d/%m/%Y"))

        ctk.CTkButton(
            r1, text="+14 วัน (2 วีค)", width=130, height=40,
            font=ctk.CTkFont(family=self.font_family_bold, size=15),
            fg_color=("#E0F2FE", "#075985"), hover_color=("#BAE6FD", "#0369A1"),
            text_color=("#0369A1", "#E0F2FE"), command=lambda: _set_span(14)
        ).pack(side="left", padx=4)

        ctk.CTkButton(
            r1, text="+21 วัน (3 วีค)", width=130, height=40,
            font=ctk.CTkFont(family=self.font_family_bold, size=15),
            fg_color=("#E0F2FE", "#075985"), hover_color=("#BAE6FD", "#0369A1"),
            text_color=("#0369A1", "#E0F2FE"), command=lambda: _set_span(21)
        ).pack(side="left", padx=4)

        # แถวกะทำงาน + ผ่อนผัน
        r2 = ctk.CTkFrame(form, fg_color="transparent")
        r2.pack(fill="x", padx=18, pady=(6, 16))

        ctk.CTkLabel(r2, text="⏰ กะทำงาน:", font=ctk.CTkFont(family=self.font_family_bold, size=18), text_color=self._tok("TEXT_PRIMARY")).pack(side="left")
        cur_shift = st.get("shift_text", SHIFT_OPTIONS[0])
        shift_vals = list(SHIFT_OPTIONS)
        if cur_shift and cur_shift not in shift_vals:
            shift_vals.insert(0, cur_shift)
        self.opt_shift = ctk.CTkOptionMenu(
            r2, values=shift_vals, width=260, height=42,
            font=ctk.CTkFont(family=self.font_family_bold, size=17),
            dropdown_font=ctk.CTkFont(family=self.font_family, size=17),
        )
        self.opt_shift.set(cur_shift)
        self.opt_shift.pack(side="left", padx=(10, 22))

        ctk.CTkLabel(r2, text="⏳ ผ่อนผันสาย:", font=ctk.CTkFont(family=self.font_family_bold, size=18), text_color=self._tok("TEXT_PRIMARY")).pack(side="left")
        cur_grace = st.get("grace_text", GRACE_OPTIONS[0])
        grace_vals = list(GRACE_OPTIONS)
        if cur_grace and cur_grace not in grace_vals:
            grace_vals.insert(0, cur_grace)
        self.opt_grace = ctk.CTkOptionMenu(
            r2, values=grace_vals, width=210, height=42,
            font=ctk.CTkFont(family=self.font_family_bold, size=17),
            dropdown_font=ctk.CTkFont(family=self.font_family, size=17),
        )
        self.opt_grace.set(cur_grace)
        self.opt_grace.pack(side="left", padx=(10, 0))

        self.lbl_s2_msg = ctk.CTkLabel(
            body,
            text="💡 หากไฟล์นี้ตั้งงวดไว้แล้ว ({}) ให้กดปุ่ม 'ไปด่านถัดไป ▶' ด้านล่างได้เลย ไม่ต้องสร้างซ้ำ".format(st.get("period_text", "-")),
            font=ctk.CTkFont(family=self.font_family, size=16),
            text_color=self._tok("TEXT_SECONDARY"),
            anchor="w",
            wraplength=900,
            justify="left",
        )
        self.lbl_s2_msg.pack(fill="x", pady=(0, 12))

        self.btn_run_setup = ctk.CTkButton(
            body,
            text="🚀 สร้างงวดงานใหม่ทันที (Setup Period)",
            font=ctk.CTkFont(family=self.font_family_bold, size=22),
            height=58,
            corner_radius=12,
            fg_color=self._tok("ACCENT"),
            hover_color=self._tok("ACCENT_HOVER"),
            text_color="#FFFFFF",
            command=self._run_setup_period,
        )
        self.btn_run_setup.pack(fill="x")

    def _run_setup_period(self):
        if self._busy:
            return
        s_txt = self.ent_start.get().strip()
        e_txt = self.ent_end.get().strip()
        s_dt = parse_flexible_date(s_txt)
        e_dt = parse_flexible_date(e_txt)
        if not s_dt or not e_dt or s_dt > e_dt:
            messagebox.showwarning("วันที่ไม่ถูกต้อง", "กรุณากรอกวันเริ่มงวดและวันสิ้นสุดงวดให้ถูกต้อง (เช่น 29/11/2026 ถึง 12/12/2026)")
            return

        shift = self.opt_shift.get()
        grace = self.opt_grace.get()
        days = (e_dt - s_dt).days + 1
        if not messagebox.askyesno(
            "ยืนยันสร้างงวดงานใหม่",
            f"สร้างชีตรายวันใหม่จำนวน {days} วัน?\n"
            f"• ช่วงวันที่: {s_dt.strftime('%d/%m/%Y')} ถึง {e_dt.strftime('%d/%m/%Y')}\n"
            f"• กะทำงาน: {shift}\n"
            f"• ระยะผ่อนผัน: {grace}\n\n"
            f"ระบบจะสำรองไฟล์ต้นฉบับเก็บไว้ใน Backup_STAFF_TIME\\ ให้อัตโนมัติครับ",
        ):
            return

        self._busy = True
        self.btn_run_setup.configure(state="disabled", text="⏳ กำลังสร้างงวดใหม่... กรุณารอสักครู่")
        self.lbl_s2_msg.configure(text="⏳ กำลังสร้างชีตรายวันและอัปเดตสูตรทั้งหมด...")

        main_fp = self._get_main_file()

        def _worker():
            res = setup_new_period_in_workbook(
                main_fp, s_dt, e_dt, shift_text=shift, grace_text=grace, log_callback=self.app.log
            )

            def _done():
                self._busy = False
                if res.get("success"):
                    self.app.show_toast(f"✅ สร้างงวดใหม่สำเร็จ {res['days_count']} วัน!", "success")
                    self.refresh_status(auto_jump=False)
                    self.lbl_s2_msg.configure(
                        text=f"✅ สร้างงวด {res['period_text']} ({res['days_count']} วัน) เรียบร้อยแล้ว! กด 'ไปด่านถัดไป ▶' ได้เลย",
                        text_color=self._tok("SUCCESS"),
                    )
                else:
                    self.btn_run_setup.configure(state="normal", text="🚀 สร้างงวดงานใหม่ทันที (Setup Period)")
                    self.lbl_s2_msg.configure(text=f"❌ {res.get('error', 'เกิดข้อผิดพลาด')}", text_color=self._tok("ERROR"))
                    messagebox.showerror("สร้างงวดไม่สำเร็จ", res.get("error", "เกิดข้อผิดพลาด"))

            self.after(0, _done)

        threading.Thread(target=_worker, daemon=True).start()

    # ---------------------------------------------------------
    # ด่านที่ 3: นำเข้าเวลาสแกนนิ้ว
    # ---------------------------------------------------------
    def _render_stage_3(self, meta, done):
        st = self.wb_status
        status_txt = f"✅ มีข้อมูลสแกนนิ้วแล้ว ({st.get('scan_rows_count', 0)} แถว)" if done else "⏳ ยังไม่พบข้อมูลสแกนนิ้ว"
        self._build_stage_header(meta, status_txt, done)

        body = ctk.CTkFrame(self.stage_card, fg_color="transparent")
        body.pack(fill="x", padx=28, pady=(0, 26))

        box = ctk.CTkFrame(body, fg_color=self._tok("SUBTLE_SURFACE"), corner_radius=12)
        box.pack(fill="x", pady=(0, 18))
        ctk.CTkLabel(
            box,
            text=(
                f"📄 ไฟล์เป้าหมาย: {st.get('filename', '-')}\n"
                f"🗓️ ช่วงวันที่ในไฟล์: {st.get('period_text', '-')} ({st.get('daily_sheet_count', 0)} วัน)\n"
                f"👆 จำนวนแถวที่มีเวลาสแกนแล้ว: {st.get('scan_rows_count', 0):,} แถว"
            ),
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color=self._tok("TEXT_PRIMARY"),
            justify="left",
        ).pack(anchor="w", padx=20, pady=16)

        ctk.CTkButton(
            body,
            text="👆 เปิดหน้าต่างนำเข้าไฟล์สแกนนิ้วมือ",
            font=ctk.CTkFont(family=self.font_family_bold, size=22),
            height=58,
            corner_radius=12,
            fg_color="#0D9488",
            hover_color="#0F766E",
            text_color="#FFFFFF",
            command=self._open_fingerprint,
        ).pack(fill="x")

    def _open_fingerprint(self):
        self.app.open_fingerprint_importer()

    # ---------------------------------------------------------
    # ด่านที่ 4: ดึงวันลาและใบแจ้งเวลา (CNTIWEB ออนไลน์ หรือ ไฟล์ Excel)
    # ---------------------------------------------------------
    def _render_stage_4(self, meta, done):
        af = self._get_appr_file()
        tf = self._get_att_file()
        appr_name = os.path.basename(af) if (af and os.path.exists(af)) else "ยังไม่ได้ดึง/เลือก"
        att_name = os.path.basename(tf) if (tf and os.path.exists(tf)) else "ยังไม่ได้ดึง/เลือก"
        status_txt = "✅ มีข้อมูลวันลา/ใบแจ้งฯ พร้อมแล้ว" if done else "⏳ รอดึงข้อมูลวันลา / ใบแจ้งเวลา"
        self._build_stage_header(meta, status_txt, done)

        body = ctk.CTkFrame(self.stage_card, fg_color="transparent")
        body.pack(fill="x", padx=28, pady=(0, 26))

        box = ctk.CTkFrame(body, fg_color=self._tok("SUBTLE_SURFACE"), corner_radius=12)
        box.pack(fill="x", pady=(0, 18))
        ctk.CTkLabel(
            box,
            text=f"🏖️ ไฟล์วันลาอนุมัติ: {appr_name}\n⏰ ไฟล์ใบแจ้งเวลาทำงาน: {att_name}",
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color=self._tok("TEXT_PRIMARY"),
            justify="left",
            wraplength=900,
        ).pack(anchor="w", padx=20, pady=16)

        ctk.CTkButton(
            body,
            text="☁️ ดึงข้อมูลวันลาและใบแจ้งเวลาจาก CNTIWEB อัตโนมัติ",
            font=ctk.CTkFont(family=self.font_family_bold, size=22),
            height=58,
            corner_radius=12,
            fg_color=self._tok("ACCENT"),
            hover_color=self._tok("ACCENT_HOVER"),
            text_color="#FFFFFF",
            command=self._open_cntiweb,
        ).pack(fill="x", pady=(0, 10))

        alt = ctk.CTkFrame(body, fg_color="transparent")
        alt.pack(fill="x")
        ctk.CTkButton(
            alt,
            text="📁 เลือกไฟล์วันลาจากเครื่อง (สำรอง)",
            font=ctk.CTkFont(family=self.font_family_bold, size=16),
            height=42,
            fg_color=self._tok("SUBTLE_SURFACE"),
            hover_color=self._tok("CARD_BORDER"),
            text_color=self._tok("TEXT_PRIMARY"),
            command=self._pick_appr_file,
        ).pack(side="left", expand=True, fill="x", padx=(0, 6))

        ctk.CTkButton(
            alt,
            text="📁 เลือกไฟล์ใบแจ้งเวลาจากเครื่อง (สำรอง)",
            font=ctk.CTkFont(family=self.font_family_bold, size=16),
            height=42,
            fg_color=self._tok("SUBTLE_SURFACE"),
            hover_color=self._tok("CARD_BORDER"),
            text_color=self._tok("TEXT_PRIMARY"),
            command=self._pick_att_file,
        ).pack(side="left", expand=True, fill="x", padx=(6, 0))

    def _open_cntiweb(self):
        self.app.open_cntiweb_sync_dialog()

    def _pick_appr_file(self):
        fp = filedialog.askopenfilename(title="เลือกไฟล์วันลาอนุมัติ (.xlsx / .xls)", filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")])
        if fp:
            self._set_app_entry("txt_appr", fp)
            self.app._refresh_file_ui()
            self.app.save_current_settings()
            self.refresh_status(auto_jump=False)

    def _pick_att_file(self):
        fp = filedialog.askopenfilename(title="เลือกไฟล์ใบแจ้งการมาทำงาน (.xlsx / .xls)", filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")])
        if fp:
            self._set_app_entry("txt_att", fp)
            self.app._refresh_file_ui()
            self.app.save_current_settings()
            self.refresh_status(auto_jump=False)

    # ---------------------------------------------------------
    # ด่านที่ 5: ประมวลผลและบันทึกข้อมูล
    # ---------------------------------------------------------
    def _render_stage_5(self, meta, done):
        st = self.wb_status
        af = self._get_appr_file()
        tf = self._get_att_file()
        status_txt = f"✅ มีรายการวันลา/ใบแจ้งฯ ในไฟล์แล้ว ({st.get('leave_rows_count', 0)} รายการ)" if done else "⏳ พร้อมประมวลผลและบันทึก"
        self._build_stage_header(meta, status_txt, done)

        body = ctk.CTkFrame(self.stage_card, fg_color="transparent")
        body.pack(fill="x", padx=28, pady=(0, 26))

        has_inputs = bool((af and os.path.exists(af)) or (tf and os.path.exists(tf)))

        box = ctk.CTkFrame(body, fg_color=self._tok("SUBTLE_SURFACE"), corner_radius=12)
        box.pack(fill="x", pady=(0, 18))
        ctk.CTkLabel(
            box,
            text=(
                f"📄 ไฟล์หลัก: {st.get('filename', '-')}\n"
                f"🏖️ ไฟล์วันลา: {os.path.basename(af) if af else '(ไม่ได้เลือก)'}\n"
                f"⏰ ไฟล์ใบแจ้งเวลา: {os.path.basename(tf) if tf else '(ไม่ได้เลือก)'}\n"
                f"💾 โหมดบันทึก: บันทึกชื่อเดิม + สำรองไฟล์ต้นฉบับแยกใน Backup_STAFF_TIME\\ อัตโนมัติ"
            ),
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color=self._tok("TEXT_PRIMARY"),
            justify="left",
            wraplength=900,
        ).pack(anchor="w", padx=20, pady=16)

        ctk.CTkButton(
            body,
            text="⚡ เริ่มประมวลผลและบันทึกข้อมูลลง STAFF TIME",
            font=ctk.CTkFont(family=self.font_family_bold, size=22),
            height=60,
            corner_radius=12,
            fg_color=self._tok("SUCCESS"),
            hover_color=self._tok("SUCCESS_HOVER"),
            text_color="#FFFFFF",
            state="normal" if has_inputs else "disabled",
            command=self._run_process,
        ).pack(fill="x", pady=(0, 10))

        if not has_inputs:
            ctk.CTkLabel(
                body,
                text="⚠️ กรุณาดึงข้อมูลวันลาหรือใบแจ้งเวลาใน 'ด่านที่ 4' ก่อนเริ่มประมวลผลครับ",
                font=ctk.CTkFont(family=self.font_family_bold, size=17),
                text_color=self._tok("WARNING"),
            ).pack(anchor="w")
        else:
            ctk.CTkButton(
                body,
                text="🔍 ดูตัวอย่างรายการที่จะแก้ไขก่อนบันทึกจริง (Preview)",
                font=ctk.CTkFont(family=self.font_family_bold, size=17),
                height=44,
                corner_radius=10,
                fg_color=self._tok("SUBTLE_SURFACE"),
                hover_color=self._tok("CARD_BORDER"),
                text_color=self._tok("TEXT_PRIMARY"),
                command=self.app.open_preview,
            ).pack(fill="x")

    def _run_process(self):
        self.app.start_processing_thread()

    # ---------------------------------------------------------
    # ด่านที่ 6: ตรวจผล, ไฮไลต์ช่องขาด (Audit) & เปิดไฟล์ Excel
    # ---------------------------------------------------------
    def _render_stage_6(self, meta, done):
        st = self.wb_status
        hl_on = bool(st.get("audit_highlight_on", False))
        status_txt = "🏆 พร้อมตรวจสรุปและส่งงาน!" if done else "🔍 ตรวจสอบความครบถ้วนก่อนส่งงาน"
        self._build_stage_header(meta, status_txt, done)

        body = ctk.CTkFrame(self.stage_card, fg_color="transparent")
        body.pack(fill="x", padx=28, pady=(0, 26))

        self.lbl_s6_info = ctk.CTkLabel(
            body,
            text=(
                f"📄 ไฟล์ผลลัพธ์: {st.get('filename', '-')}\n"
                f"📋 ชีต 'ไม่มีแจ้งในระบบ': {'✅ มีในไฟล์แล้ว' if st.get('has_unrecorded_sheet') else '⏳ ยังไม่ได้สร้าง'}   |   "
                f"🟡 ไฮไลต์ตรวจช่องขาด (Audit): {'เปิดอยู่ (ON)' if hl_on else 'ปิดอยู่ (OFF)'}"
            ),
            font=ctk.CTkFont(family=self.font_family, size=18),
            text_color=self._tok("TEXT_PRIMARY"),
            fg_color=self._tok("SUBTLE_SURFACE"),
            corner_radius=12,
            padx=20,
            pady=14,
            justify="left",
            anchor="w",
        )
        self.lbl_s6_info.pack(fill="x", pady=(0, 16))

        ctk.CTkButton(
            body,
            text="📋 1. ตรวจสอบรายชื่อลืมสแกน / สร้างชีต 'ไม่มีแจ้งในระบบ'",
            font=ctk.CTkFont(family=self.font_family_bold, size=20),
            height=54,
            corner_radius=12,
            fg_color="#D97706",
            hover_color="#B45309",
            text_color="#FFFFFF",
            command=self.app.open_anomaly_dialog,
        ).pack(fill="x", pady=(0, 10))

        audit_btn_txt = (
            "🧹 2. ปิดไฮไลต์สีเหลือง/ฟ้าบนหน้าแรก (คืนสีปกติ)"
            if hl_on else
            "🟡 2. เปิดไฮไลต์ช่องขาดสแกน (สีเหลือง) / HO (สีฟ้า) บนหน้าแรก"
        )
        self.btn_audit_hl = ctk.CTkButton(
            body,
            text=audit_btn_txt,
            font=ctk.CTkFont(family=self.font_family_bold, size=20),
            height=54,
            corner_radius=12,
            fg_color=self._tok("ACCENT"),
            hover_color=self._tok("ACCENT_HOVER"),
            text_color="#FFFFFF",
            command=self._toggle_audit_hl,
        ).pack(fill="x", pady=(0, 10))

        ctk.CTkButton(
            body,
            text="📂 3. เปิดดูไฟล์ STAFF TIME ใน Microsoft Excel",
            font=ctk.CTkFont(family=self.font_family_bold, size=20),
            height=54,
            corner_radius=12,
            fg_color=self._tok("SUCCESS"),
            hover_color=self._tok("SUCCESS_HOVER"),
            text_color="#FFFFFF",
            command=self._open_excel_file,
        ).pack(fill="x")

    def _toggle_audit_hl(self):
        main_fp = self._get_main_file()
        if self._busy or not main_fp:
            return
        self._busy = True
        self.btn_audit_hl.configure(state="disabled", text="⏳ กำลังปรับไฮไลต์บนหน้าแรก...")

        def _worker():
            res = toggle_audit_highlight_in_workbook(main_fp, mode="toggle", log_callback=self.app.log)

            def _done():
                self._busy = False
                if res.get("success"):
                    if res.get("state") == "on":
                        self.app.show_toast(
                            f"🟡 เปิดไฮไลต์ตรวจสอบแล้ว: ขาดสแกน {res['missing_count']} ช่อง | HO {res['ho_count']} ช่อง",
                            "success",
                        )
                    else:
                        self.app.show_toast("🧹 ปิดไฮไลต์ตรวจสอบและคืนสีตารางปกติแล้ว", "info")
                    self.refresh_status(auto_jump=False)
                else:
                    self.btn_audit_hl.configure(state="normal")
                    messagebox.showerror("ปรับไฮไลต์ไม่สำเร็จ", res.get("error", "เกิดข้อผิดพลาด"))

            self.after(0, _done)

        threading.Thread(target=_worker, daemon=True).start()

    def _open_excel_file(self):
        fp = getattr(self.app, "output_file", None) or self._get_main_file()
        if fp and os.path.exists(fp):
            try:
                os.startfile(fp)
            except Exception as e:
                messagebox.showerror("เปิดไฟล์ไม่สำเร็จ", str(e))
        else:
            messagebox.showwarning("ไม่พบไฟล์", "ยังไม่มีไฟล์ STAFF TIME ที่พร้อมเปิดครับ")
