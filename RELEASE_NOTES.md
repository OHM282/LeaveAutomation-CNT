# Release Notes: CNT STAFF TIME AUTOMATION

## เวอร์ชัน 1.2.9 (Universal Edition — Senior-Friendly Typography & Anti-Clipping Architecture)
**วันที่ปล่อยอัปเดต:** 5 พฤศจิกายน 2026  
**ชื่อไฟล์เผยแพร่:** `LeaveAutomation.exe` | `LeaveAutomation.zip`  
**GitHub Repository:** `OHM282/LeaveAutomation-CNT`  
**ผู้พัฒนาหลัก:** คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK) | ติดต่อแจ้งปัญหา: 063-960-4230  
**สถานะการทดสอบ:** ผ่านการทดสอบระดับระบบ (Regression Test) 100% ครบทุกโมดูล (14/14 Suites)

---

### 🌟 ไฮไลต์สำคัญในเวอร์ชัน 1.2.9 (Senior-Friendly & Layout Harmony)

#### 1. ยกระดับขนาดตัวอักษรให้อ่านง่าย สบายตา ชัดเจนระดับ Retina (Senior-Friendly Boosted Baseline)
- **ปรับสเกลขนาดตัวอักษรเริ่มต้น (100% Boosted Baseline):** 
  - หัวเรื่องหลัก (Title): ขยายเป็น `35px`
  - หัวข้อย่อย (H2): ขยายเป็น `22px`
  - ข้อความเนื้อหา (Body): ขยายเป็น `20px`
  - ปุ่มกด (Buttons): ขยายเป็น `20px`
  - ปุ่มดำเนินการหลัก (Primary CTA): ขยายเป็น `24px`
  - คอนโซลระบบ (Activity Log): ปรับขนาดเป็น `18px` ทั้งข้อความปกติและข้อความเน้นสถานะ
  - ขนาดหน้าต่างเริ่มต้น: ขยายเป็น `1280x880` (รองรับจอความละเอียดสูง)
- **แก้ปัญหาสระภาษาไทยกลายเป็นกล่องสี่เหลี่ยมด้วย Native True Vector Bold:**
  - จับคู่ `DB Airy Std Rounded Bd` สำหรับข้อความหนา และ `DB Airy Std Rounded Med` สำหรับข้อความปกติ
  - ป้องกันปัญหา Windows GDI Synthetic Bolding ทับซ้อนตัวอักษร ทำให้สระแอ (`แ`) และวรรณยุกต์ไทยทุกตัวแสดงผลคมชัด 100%

#### 2. แก้ปัญหาข้อความล้นกรอบและการตัดตก 100% (Anti-Clipping Architecture)
- **Workflow Stepper แบบ 2 แถวแนวตั้ง (Stacked 2-Row Layout):** 
  - ปรับการ์ดขั้นตอนทั้ง 6 ขั้นตอนให้แยกหัวข้อ (`lbl_t`) และสถานะ (`lbl_sub`) ออกเป็นคนละแถวแนวตั้ง ความสูงการ์ด `54px`
  - ขจัดปัญหาข้อความสถานะด้านขวาโดนตัดตก แสดงผลได้เต็มคำ `✓ พร้อมใช้งาน`, `✓ กำหนดแล้ว` อย่างสวยงามทุกสเกล
- **ขยายพื้นที่ Command Bar และ Utility Header:**
  - เพิ่มความสูง Header เป็น `68px`
  - ปรับความกว้างปุ่มสลับธีม (`seg_theme`) เป็น `220px` และปุ่มสเกลตัวอักษร (`seg_font`) เป็น `210px`
  - ขยายปุ่มนำทางด้านบน (`📖 คู่มือ`, `📊 สถิติ`, `⚠️ ตรวจผิดปกติ`, `ตรวจรายคน`) เป็นความสูง `38px`
- **ขยายกล่องข้อความและปุ่มฝั่ง Source Files Hub:**
  - กล่อง Input กรอก Path ไฟล์ (`txt_main`, `txt_appr`, `txt_att`): ปรับความสูงเป็น `44px`
  - ปุ่มเลือกไฟล์ (`เลือกไฟล์`): ปรับขนาดเป็น `110x44px`
  - ชิปไฟล์ (`chip_main`, `chip_appr`, `chip_att`): ปรับความสูงเป็น `54px` พร้อมปุ่มเปลี่ยนไฟล์ (`95x36px`) และปุ่มล้าง (`54x36px`)
  - ปุ่ม Pre-Check Preview ขยายเป็น `240x52px` และปุ่มเริ่มประมวลผลทันที ขยายเป็น `260x52px`

#### 3. พัฒนาระบบ Activity Log ให้ปรับขนาดตาม Theme และ Scaler อัตโนมัติ
- ปรับ Textbox Tags (`tag_success`, `tag_skip`, `tag_warn`, `tag_info`, `tag_normal`) ให้ผูกกับตัวแปร Named CTkFont
- เมื่อสลับขนาดฟอนต์ (100% ➔ 115% ➔ 125%) หรือสลับโหมดธีม (Light ↔ Dark) ข้อความใน Terminal จะปรับสเกลขนาดและสีสันอย่างถูกต้อง ไม่ถูกบังคับกลับไปเป็นขนาด 12px

#### 4. ตรรกะคำนวณและประมวลผลปลอดภัย 100% (Strict Business Logic Preservation)
- กฎการปัดเศษ 30 นาที, เวลาสแกนออกวันอาทิตย์ 15:00 น., การแปลงข้อมูล Excel openpyxl และการจับคู่วันลา CNTIWEB ผ่านการทดสอบระดับ Regression Test ครบถ้วน 100% (14/14 Suites)

---

### 📦 ไฟล์สำหรับติดตั้งและอัปเดต
| ไฟล์ | รายละเอียด | ขนาด | ตำแหน่งเผยแพร่ |
| :--- | :--- | :--- | :--- |
| **`LeaveAutomation.exe`** | ไฟล์โปรแกรมหลักสำหรับเปิดใช้งานบน Windows (Standalone) | ~130 MB | `D:\WRT\Downloads\CHROME\LeaveAutomation.exe` |
| **`LeaveAutomation.zip`** | ไฟล์บีบอัดสำหรับดาวน์โหลดหรือส่งต่อผ่านระบบเครือข่าย/อีเมล | ~129 MB | `D:\WRT\Downloads\CHROME\LeaveAutomation.zip` |

---

### 🛠️ วิธีการเปิดใช้งาน
ดับเบิลคลิกเปิดไฟล์ `LeaveAutomation.exe` ใช้งานได้ทันทีบน Windows 10 และ Windows 11 โดยไม่ต้องติดตั้ง Python หรือโปรแกรมเสริมใดๆ ทั้งสิ้น
