# สถาปัตยกรรมระบบ (System Architecture)
## โครงการ: CNT STAFF TIME AUTOMATION v1.2.9
### บริษัท คริสเตียนีและนีลเส็น (ไทย) จำกัด (มหาชน) — Christiani & Nielsen (Thai) PCL.
### ผู้พัฒนาหลัก: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK) | ติดต่อ: 063-960-4230

---

## 1. ภาพรวมสถาปัตยกรรม (High-Level Architecture)

โปรแกรมเป็น Standalone Desktop GUI Application พัฒนาด้วยภาษา **Python 3** ผสานกับเฟรมเวิร์ก **CustomTkinter** และเครื่องมือประมวลผลสเปรดชีต **Openpyxl** โดยมีโครงสร้างหลัก 3 เลเยอร์:

```mermaid
flowchart TD
    subgraph UI_Layer["1. Presentation & Interaction Layer (Main Thread)"]
        App[ModernCustomTkinterApp]
        Header[Light Frosted Glass Header]
        Stepper[Segmented Workflow Stepper]
        FileHub[Smart File Hub 3-Col Grid]
        Settings[Save Mode & Column Mapping]
        Console[Graphite Developer Console]
        Dialogs[PreviewDialog / ManualDialog / UpdateDialog]
        Tooltip[ModernToolTip Hover Engine]
    end

    subgraph Service_Layer["2. Worker & Service Layer (Background Threads)"]
        ThreadManager[threading.Thread daemon=True]
        PreCheckWorker[Pre-Check Simulation Worker]
        ProcessWorker[Excel Attendance Processing Worker]
        UpdateWorker[In-App Auto-Update Worker]
    end

    subgraph Core_Engine["3. Business Logic & Data Engine"]
        TimeCalc[Time & Half-Hour Rounding Engine]
        HolidayCalc[Sunday / Holiday 15:00 Shift Engine]
        LeaveMatcher[CNTIWEB Leave Parser & Fuzzy Matcher]
        ExcelIO[Openpyxl Reader / Backup / Writer]
        SettingsIO[JSON Settings & Column Registry]
    end

    App --> ThreadManager
    ThreadManager --> PreCheckWorker
    ThreadManager --> ProcessWorker
    ThreadManager --> UpdateWorker

    PreCheckWorker --> Core_Engine
    ProcessWorker --> Core_Engine
    
    Service_Layer -.->|root.after Thread-Safe Updates| Console
    Service_Layer -.->|root.after Progress & Completion| Stepper
```

---

## 2. โมเดลการทำงานของเธรด (Threading & Concurrency Model)

เพื่อป้องกันปัญหาหน้าจอค้าง Not Responding ระหว่างการอ่านและประมวลผลไฟล์ Excel ขนาดใหญ่ โปรแกรมแยกเธรดการทำงานอย่างเด็ดขาด:

1. **Main UI Thread**:
   - ควบคุม Tkinter Event Loop, การเรนเดอร์กราฟิก, การตรวจจับเมาส์, การลากวางไฟล์ (Drag & Drop), และ Tooltip
   - ห้ามประมวลผล I/O หรือรันลูปที่ใช้เวลาเกิน 16ms บนเธรดนี้
2. **Worker Daemon Threads**:
   - สร้างขึ้นเมื่อผู้ใช้กดปุ่ม **Pre-Check Preview** หรือ **เริ่มประมวลผลทันที**
   - รันในโหมด `daemon=True` เพื่อให้ปิดโปรแกรมได้ทันทีหากผู้ใช้ปิดหน้าต่าง
   - ส่งข้อมูลความคืบหน้า (Log messages, Step highlights, Progress bar percentages) กลับมายัง Main Thread ผ่านคำสั่ง:
     ```python
     self.root.after(0, self.update_console, message, tag)
     self.root.after(0, self.update_stepper, step_index)
     ```

---

## 3. ไปป์ไลน์การประมวลผลข้อมูล Excel (Excel Processing Pipeline)

```mermaid
sequenceDiagram
    autonumber
    actor User as HR Officer
    participant UI as Main GUI
    participant Worker as Worker Thread
    participant Openpyxl as Excel Engine
    participant Backup as Backup System

    User->>UI: ลากไฟล์วาง (STAFF TIME, CNTIWEB Leave, Time Scan)
    UI->>UI: ตรวจสอบความถูกต้องและแสดงชิปไฟล์ (3-Col Grid)
    User->>UI: คลิก "เริ่มประมวลผล"
    UI->>Worker: Spawn Thread(daemon=True)
    Worker->>Backup: สำรองไฟล์เดิมเป็น _backup_YYYYMMDD_HHMMSS.xlsx
    Worker->>Openpyxl: โหลดแผ่นงานหลัก STAFF TIME (.xlsx)
    Worker->>Openpyxl: โหลดและจับคู่ข้อมูลการลาจาก CNTIWEB
    Worker->>Worker: คำนวณเวลาเข้า-ออก, ปัดรอบ 30 นาที
    Worker->>Worker: ตรวจจับสแกนวันหยุด/อาทิตย์ (15:00 น.)
    Worker->>Openpyxl: บันทึกข้อมูลลงชีทและคืนค่าสูตรผลรวม
    Worker->>Backup: บันทึกไฟล์ใหม่เป็น _updated_YYYYMMDD_HHMMSS.xlsx
    Worker-->>UI: root.after(0, on_process_complete)
    UI-->>User: แสดงกล่องแจ้งเตือนความสำเร็จและปลดล็อคปุ่ม
```

---

## 4. แผนผังคลาสและฟังก์ชันสำคัญ (Class & Function Map)

- **`ModernCustomTkinterApp`**: คลาสหลักควบคุมหน้าต่างโปรแกรม ขนาดเริ่มต้น 1120x860 รองรับการย่อขยาย
- **`ModernToolTip`**: คลาสจัดการกล่องข้อความช่วยเหลือเมื่อนำเมาส์ไปชี้ พร้อมระบบหน่วงเวลา 350ms
- **`PreviewDialog`**: หน้าต่างสรุปผลการตรวจสอบข้อมูลก่อนประมวลผลจริง (Pre-Check 100%)
- **`ManualDialog`**: หน้าต่างคู่มือการใช้งาน ระบุข้อมูลบริษัท และผู้พัฒนา **คุณวีรวัช ธำรงดุลภาค (063-960-4230)**
- **`format_display_filename`**: ฟังก์ชันตัดทอนชื่อไฟล์แบบ Smart Middle Ellipsis ป้องกัน Text Overflow
- **`round_to_half_hour`**: ตรรกะปัดเวลาตามนโยบายองค์กร (08:00, 08:30, 09:00, 17:00, 17:30, 18:00)
- **`calculate_holiday_checkout_time`**: ตรรกะบันทึกเวลาออก 15:00 น. วันหยุด/อาทิตย์
