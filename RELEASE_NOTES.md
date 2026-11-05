# Release Notes: CNT STAFF TIME AUTOMATION

## เวอร์ชัน 1.2.8 (Universal Edition — Microsoft Fluent Premium Adaptive Redesign)
**วันที่ปล่อยอัปเดต:** 5 พฤศจิกายน 2026  
**ชื่อไฟล์เผยแพร่:** `LeaveAutomation.exe` | `LeaveAutomation.zip`  
**GitHub Repository:** `OHM282/LeaveAutomation-CNT`  
**ผู้พัฒนาหลัก:** คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK) | ติดต่อแจ้งปัญหา: 063-960-4230  
**สถานะการทดสอบ:** ผ่านการทดสอบระดับระบบ (Regression Test) 100% ครบทุกโมดูล (14/14 Suites)

---

### 🌟 ไฮไลต์สำคัญในเวอร์ชัน 1.2.8 (Microsoft Fluent 2 Redesign)

#### 1. ยกระดับ Visual Language เป็น Microsoft Fluent 2 Adaptive (Windows 11 Mica / Acrylic Inspired)
- **ระบบธีมปรับตัวอัจฉริยะ 3 โหมด (Adaptive Theme Engine):**
  - **🖥️ ระบบ (System Default):** ซิงค์ตามธีม Windows 11 อัตโนมัติ (ตรวจจับผ่าน `darkdetect`)
  - **☀️ สว่าง (Fluent Light Mode):** พื้นหลัง `#F3F5F9`, การ์ดลอยตัว `#FFFFFF`, เส้นขอบ Fluent `#E2E7EF`, สีฟ้า Accent `#2563EB`, ตัวหนังสือคมชัด `#1D2939`
  - **🌙 มืด (Fluent Dark Mode):** พื้นหลัง `#171A21`, การ์ดมืดสุขุม `#222731`, พื้นผิวรอง `#2D3542`, เส้นขอบ `#384252`, สีฟ้า Accent `#3B82F6`, ตัวหนังสืออ่านสบายตา `#F1F5F9`
  - **การจดจำถาวร:** บันทึกสถานะธีมลงใน `settings.json` และกู้คืนธีมเดิมทันทีเมื่อเปิดโปรแกรมใหม่
- **Native Windows 11 Titlebar DWM Auto-Sync:**
  - สลับไตเติลบาร์ของ Windows 11 ให้เป็นโหมดมืดหรือสว่างตามธีมที่เลือกอย่างสมบูรณ์แบบ ผ่าน Windows DWM API (`DwmSetWindowAttribute`)

#### 2. ฝังชุดฟอนต์พรีเมียมในตัว (Embedded Dynamic Font Engine)
- **แก้ปัญหาฟอนต์เก่ากระด้าง (Tahoma):** ฝังชุดฟอนต์โมเดิร์นมาตรฐานสากลเข้าตัวโปรแกรมโดยตรง ได้แก่ **`Prompt` (โดย คัดสรร ดีมาก / Cadson Demak — สไตล์ไทยไร้หัวแบบเดียวกับ Apple/Windows 11)**, **`SF Pro Display`**, และ **`IBM Plex Sans Thai`**
- **เทคโนโลยี Windows GDI Private Resource:** เรียกใช้ `AddFontResourceExW` โหลดฟอนต์เข้าหน่วยความจำประจำ Session ทันที **ไม่ต้องติดตั้งฟอนต์ลงใน Windows และไม่ต้องใช้สิทธิ์ Admin** ทุกเครื่องเปิดมาจะเห็นตัวหนังสือคมกริบ สวยงามระดับแอปพลิเคชันเชิงพาณิชย์มืออาชีพ

#### 3. ปรับปรุง Developer Activity Console & Toolbar
- **แท็บคัดกรองสถานะข้อความ (Status Filters):** กรองดูเฉพาะ `ทั้งหมด`, `✓ สำเร็จ`, `ℹ️ ข้อมูล`, หรือ `⚠️ เตือน/ผิดพลาด` ได้ทันที
- **ปุ่มอำนวยความสะดวก:** ปุ่มคัดลอก Log ทั้งหมดลง Clipboard และปุ่มล้างหน้าจอ
- **Monospace Font:** ตัวอักษรแสดงผลเรียงตรงบรรทัด อ่านง่าย พร้อม Timestamp ทุกแถว

#### 4. ป้องกัน Layout Overflow & ปุ่มล้างหาย 100%
- **3-Column Grid File Chips:** ล็อคปุ่ม "เปลี่ยน..." และ "ล้าง" ติดขอบขวาเสมอ (`sticky="e"`) ไม่ว่าชื่อไฟล์จะยาวเพียงใด
- **Smart Middle Ellipsis:** ตัดทอนชื่อไฟล์ยาวให้อยู่ในกรอบ พร้อมแสดง Tooltip ชื่อเต็มและโฟลเดอร์เมื่อนำเมาส์ไปชี้

#### 5. ตรรกะคำนวณและประมวลผล 100% ปลอดภัย (Zero Regression)
- กฎปัดเศษเวลา 30 นาที, เวลาออกวันอาทิตย์/วันหยุด 15:00 น., และการจับคู่วันลา CNTIWEB ผ่านชุดทดสอบ [test_rules.py](file:///C:/Users/ohm_2/.gemini/antigravity/scratch/leave_automation/test_rules.py) ครบ 100%

---

### 📦 ไฟล์สำหรับติดตั้งและอัปเดต
| ไฟล์ | รายละเอียด | ขนาด | ตำแหน่งเผยแพร่ |
| :--- | :--- | :--- | :--- |
| **`LeaveAutomation.exe`** | ไฟล์โปรแกรมหลักสำหรับเปิดใช้งานบน Windows (Standalone) | ~130 MB | `D:\WRT\Downloads\CHROME\LeaveAutomation.exe` |
| **`LeaveAutomation.zip`** | ไฟล์บีบอัดสำหรับดาวน์โหลดหรือส่งต่อผ่านระบบเครือข่าย/อีเมล | ~129 MB | `D:\WRT\Downloads\CHROME\LeaveAutomation.zip` |

---

### 🛠️ วิธีการเปิดใช้งาน
ดับเบิลคลิกเปิดไฟล์ `LeaveAutomation.exe` ใช้งานได้ทันทีบน Windows 10 และ Windows 11 โดยไม่ต้องติดตั้ง Python หรือโปรแกรมเสริมใดๆ ทั้งสิ้น
