# คู่มือระบบการออกแบบ (Design System Specification)
## สไตล์: Apple Liquid Glass — Soft Light Premium Edition
### โครงการ: CNT STAFF TIME AUTOMATION v1.2.9
### บริษัท คริสเตียนีและนีลเส็น (ไทย) จำกัด (มหาชน) — Christiani & Nielsen (Thai) PCL.

---

## 1. ปรัชญาการออกแบบ (Design Philosophy)

แรงบันดาลใจจาก **Apple macOS Tahoe และ iPadOS Liquid Glass**:
- **ความนุ่มนวลและโปร่งเบา (Soft Light & Translucency):** ละทิ้งพื้นหลังมืดทึบ สีนีออน และเส้นขอบสีฟ้าหนาเตอะ หันมาใช้พื้นผิวสีขาวนวลและเทาอ่อนที่สบายตา
- **การแบ่ง 2 เลเยอร์ชัดเจน (Two-Layer Model):**
  - **Functional Layer (Glass/Navigation):** ส่วนหัว ส่วนควบคุมขั้นตอน แถบนำทาง ใช้พื้นผิวกระจกฝ้าโปร่งแสง (`#FFFFFF` + Divider `#E5E7EB`)
  - **Content Layer (Solid Surface):** ส่วนแสดงข้อมูล การ์ดไฟล์ และช่องกรอกข้อมูล ใช้พื้นผิวทึบสีขาวบริสุทธิ์ (`#FFFFFF`) เพื่อความคมชัดสูงสุดของการอ่าน
- **ความประณีตของการพิมพ์ (Refined Thai Typography):** สระ วรรณยุกต์ ไม่ถูกตัดทอน ไม่ซ้อนทับ และอ่านง่ายสบายตาทุกระดับสายตา

---

## 2. ตารางโทนสีมาตรฐาน (Color Palette & Tokens)

| Token Name | Hex Code | ความหมายและการใช้งาน |
| :--- | :--- | :--- |
| `COLOR_BG` | `#F5F6FA` | พื้นหลังหลักของโปรแกรม (Neutral Canvas นุ่มตา) |
| `COLOR_CARD` | `#FFFFFF` | พื้นผิวการ์ดเนื้อหา (Elevated Solid White) |
| `COLOR_BORDER` | `#D8DCE3` | เส้นขอบบาง 1px ให้มิติการลอยตัวอย่างแนบเนียน |
| `COLOR_HEADER_BG` | `#FFFFFF` | พื้นหลังส่วนหัว (Frosted Light Glass) |
| `COLOR_HEADER_DIV`| `#E5E7EB` | เส้นคั่นส่วนหัวกับพื้นที่ทำงาน |
| `COLOR_TEXT_PRIMARY` | `#1D1D1F` | ข้อความหลัก ตัวเลข และหัวเรื่อง (คอนทราสต์คมชัด) |
| `COLOR_TEXT_MUTED`   | `#6E6E73` | ข้อความรอง คำอธิบาย ขนาดไฟล์ และสถานะทั่วไป |
| `COLOR_ACCENT_BLUE`  | `#007AFF` | Apple Blue สำหรับปุ่มหลัก, ไฮไลต์ active stepper |
| `COLOR_SUCCESS`      | `#30A46C` | Soft Emerald สำหรับสถานะเสร็จสมบูรณ์, ปุ่มเริ่มประมวลผล |
| `COLOR_WARNING`      | `#D99A24` | Amber นุ่มนวล สำหรับการแจ้งเตือนและการรอคอย |
| `COLOR_DANGER`       | `#E5484D` | Soft Red สำหรับข้อผิดพลาด และปุ่มล้างไฟล์ |
| `COLOR_CONSOLE_BG`   | `#1D1D1F` | สีกราไฟต์เข้มระดับพรีเมียมสำหรับ Developer Console |
| `COLOR_CONSOLE_TEXT` | `#E5E5EA` | ตัวอักษรสีเทานวลบนคอนโซล สบายตา ไม่สว่างจ้าเกินไป |

---

## 3. ระบบฟอนต์และตัวอักษรภาษาไทย (Typography Scale & Font Hierarchy)

### ลำดับการเรียกใช้ฟอนต์ (Font Family Priority):
1. `Noto Sans Thai` (ฟอนต์มาตรฐานสากล สระวรรณยุกต์สมบูรณ์แบบ)
2. `IBM Plex Sans Thai` (ฟอนต์สไตล์โมเดิร์นเทคโนโลยี)
3. `Tahoma` (ฟอนต์มาตรฐานระบบ Windows ที่เรนเดอร์ภาษาไทยได้แม่นยำ)
4. `Segoe UI` (ฟอนต์หลักประจำระบบ Windows)

### มาตราส่วนขนาดตัวอักษร (Type Scale):
- **App Title (Header):** 24pt Bold (`#1D1D1F`)
- **Section Heading:** 16pt Bold (`#1D1D1F`)
- **Card Title / File Title:** 14pt Bold (`#1D1D1F`)
- **Body Text / Primary Info:** 13pt Regular (`#1D1D1F`)
- **Secondary / Hints / Metadata:** 11–12pt Regular (`#6E6E73`)
- **Terminal Console Log:** 11–12pt Monospace (`Consolas` / `Segoe UI`)

---

## 4. มาตรฐานคอมโพเนนต์ (Component Specifications)

### 4.1 แถบส่วนหัว (Light Frosted Header)
- ความสูง: ประมาณ 68px
- โลโก้: โลโก้ Christiani & Nielsen (CN) แบบโปร่งใส ไม่มีกรอบสี่เหลี่ยมสีขาวครอบ
- หัวข้อ: `STAFF TIME` สีเข้ม `#1D1D1F` พร้อม Badge รุ่น `v1.2.8` พื้นหลัง `#EBF5FF` ตัวอักษร `#007AFF`
- ด้านขวา: Segmented Control ปรับขนาดฟอนต์ (100%, 115%, 125%) ล็อคความกว้าง 220px และปุ่มตรวจสอบอัปเดตสไตล์ Glass Pill

### 4.2 เวิร์กโฟลว์สเต็ปเปอร์ (Workflow Stepper)
- แสดง 6 ขั้นตอน:
  1. โหลดข้อมูล (Load Files)
  2. เลือกรหัส (Select IDs)
  3. ตั้งค่า (Config)
  4. ตรวจสอบ (Pre-Check)
  5. บันทึก (Process & Save)
  6. สำเร็จ (Complete)
- ขั้นตอนที่ผ่านแล้ว: กรอบและข้อความสี Soft Emerald `#30A46C`
- ขั้นตอนปัจจุบัน: ไฮไลต์สี Apple Blue `#007AFF`
- ขั้นตอนถัดไป: สีเทากลาง `#9CA3AF`

### 4.3 ชิปแสดงไฟล์อัจฉริยะ (Smart File Chips — 3-Column Grid)
- **คอลัมน์ 0 (Icon):** ไอคอนประเภทไฟล์ (XLSX, LEAVE, ATT)
- **คอลัมน์ 1 (Info):** ชื่อไฟล์ตัดทอนด้วย Smart Middle Ellipsis พร้อมขนาดไฟล์และสถานะ
- **คอลัมน์ 2 (Actions):** ปุ่ม "เปลี่ยน..." และ "ล้าง" ล็อคติดขอบขวา (`sticky="e"`) รับประกันปุ่มไม่หลุดขอบจอ 100%

### 4.4 คอนโซลระบบ (Graphite Developer Console)
- พื้นหลังสีกราไฟต์ `#1D1D1F` ตัดมุมมน `corner_radius=12`
- แสดง Timestamp ทุกบรรทัด พร้อมจำแนกสีตามระดับความสำคัญ:
  - `[INFO]`: ฟ้า `#60A5FA`
  - `[SUCCESS]`: เขียว `#4ADE80`
  - `[WARN]`: ส้ม `#FBBF24`
  - `[ERROR]`: แดง `#F87171`
