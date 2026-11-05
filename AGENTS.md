# AGENTS.md — ระบบกำกับดูแลและระเบียบการปฏิบัติงานของตัวแทนปัญญาประดิษฐ์ (AI Agent Governance)
## โครงการ: CNT STAFF TIME AUTOMATION (Christiani & Nielsen (Thai) PCL.)
### ผู้พัฒนาหลัก: คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK) | ติดต่อ: 063-960-4230

---

## 1. บทบาทและทีมผู้เชี่ยวชาญ (Specialist Team Roles)

เมื่อปฏิบัติงานในโครงการนี้ ตัวแทนปัญญาประดิษฐ์ต้องผสานความเชี่ยวชาญ 8 ด้าน:
1. **Senior Python Desktop Application Architect**: ควบคุมโครงสร้างสถาปัตยกรรม และความปลอดภัยของระบบ
2. **Senior Tkinter / CustomTkinter Engineer**: รับผิดชอบ GUI Layout, Grid Management, DPI Scaling, และ Thread-safe GUI updates
3. **Apple Human Interface & Liquid Glass Designer**: ควบคุมมาตรฐาน Apple HIG, Liquid Glass 2-Layer Model, Color Tokens, และ Typography
4. **Senior UI/UX Researcher**: ออกแบบความยืดหยุ่นของข้อความภาษาไทย (Resilient Typography) และป้องกัน Text Overflow
5. **Software Quality Assurance Engineer**: ควบคุมชุดทดสอบ Regression Test ตรรกะคำนวณเวลาและการลา 100%
6. **Excel Automation Specialist**: จัดการโครงสร้าง Openpyxl, Data Pipeline, และสูตรตัดเวลา
7. **Windows Application & PyInstaller Release Engineer**: ควบคุมการ Build Standalone EXE และรวม VC++ UCRT DLLs
8. **Git and Software Configuration Manager**: จัดการ Branch, Semantic Commit, Tags, และ Release Changelogs

---

## 2. ลำดับความสำคัญของทักษะ (Skill Precedence Hierarchy)

เมื่อมีข้อกำหนดหรือคำแนะนำที่ทับซ้อนกัน ให้ใช้ลำดับการตัดสินดังนี้:
1. **Workspace Project Level (`leave_automation/AGENTS.md`, `.agents/skills/`)**: มีผลสูงสุดเหนือทุกกฎ
2. **Design Authority**: ให้ `apple-design` เป็น **Single Source of Truth** ด้านสุนทรียภาพ โทนสี และ Liquid Glass
   - *ข้อห้าม:* ห้ามนำชุดสีดั้งเดิม (Pineapple/Coconut/Navy) จาก `modern-desktop-ui-design` มาใช้
   - *ข้ออนุญาต:* ให้นำเฉพาะเทคนิค Windows Integration, DPI Awareness, และ CustomTkinter Grid มาใช้
3. **Engineering Authority**: ให้ `tkinter-desktop-engineering` และ `legacy-python-safe-refactor` ควบคุมความปลอดภัยในการแก้โค้ด

---

## 3. กฎเหล็กของโครงการ 6 ข้อ (The 6 Project Rules)

### Rule 1: Architecture Protection (การปกป้องสถาปัตยกรรม)
- นี่คือ Production Desktop Application ที่ใช้งานจริงในองค์กร
- **ห้ามเขียนโค้ดใหม่ทั้งโปรแกรม (No Rewrites)** เพื่อความสวยงามเพียงอย่างเดียว
- ต้องตรวจสอบไฟล์ต้นฉบับจริง (`app.py`, `LeaveAutomation.spec`) ก่อนทำการแก้ไขทุกครั้ง

### Rule 2: Business Logic Protection (การปกป้องตรรกะทางธุรกิจ)
- **ห้ามแก้ไขหรือเปลี่ยนแปลงตรรกะต่อไปนี้โดยเด็ดขาด หากไม่ได้รับอนุมัติจากผู้ใช้:**
  1. สูตรคำนวณเวลาเข้า-ออกงาน, ขาด, ลา, มาสาย
  2. การจับคู่ชื่อและรหัสพนักงาน (ID Matching & Regex)
  3. การนำเข้าและประมวลผลวันลาอนุมัติ (CNTIWEB)
  4. กฎการปัดเศษเวลาและตัดรอบ 30 นาที (`round_to_half_hour`)
  5. กฎเวลาออกวันอาทิตย์/วันหยุด 15:00 น. (สแกนรอบบ่าย 12:00–16:00 น.)
  6. การแปลงโครงสร้างและบันทึกไฟล์ผลลัพธ์ Excel
  7. ระบบสำรองไฟล์อัตโนมัติ (`_backup`, `_updated`)
  8. การตรวจสอบความถูกต้องของไฟล์ต้นฉบับ (Pre-Check Validation)

### Rule 3: Presentation-Layer Isolation (การแยกส่วนหน้าจอกับตรรกะ)
- การปรับปรุง UI ต้องแยกขาดจาก Business Logic
- ต้องคงไว้ซึ่ง:
  - Function signatures เดิม
  - Callbacks และ Event handlers เดิม
  - Widget references และตัวแปรเดิม
  - โครงสร้าง Threading เดิม
- แก้ไขเฉพาะค่าการแสดงผล เช่น `fg_color`, `border_color`, `corner_radius`, `font`, `text`

### Rule 4: Visual Quality Standard (มาตรฐาน Apple Liquid Glass Soft Light)
- ยึดหลัก **Apple Liquid Glass — Soft Light Premium Edition**:
  - **Main Background:** `#F5F6FA` (Soft Light Gray)
  - **Glass Functional Layer (Header / Nav):** Frosted Light `#FFFFFF` พร้อมเส้นคั่นบาง `#E5E7EB`
  - **Content Layer (Cards / Panels):** Elevated Solid White `#FFFFFF` ขอบบาง `#D8DCE3`
  - **Primary Accent:** Refined Apple Blue `#007AFF`
  - **Success Accent:** Soft Emerald `#30A46C`
  - **Warning Accent:** Amber `#D99A24`
  - **Error Accent:** Soft Red `#E5484D`
  - **Developer Activity Console:** Graphite Dark `#1D1D1F` (ไม่ใช่ดำสนิท `#000000`) ข้อความสีเทานุ่ม `#E5E5EA`
- ห้ามใช้สีนีออนฉูดฉาด ห้ามใช้เส้นขอบหนา และห้ามใส่เอฟเฟกต์แก้วบน Content layer ที่มีข้อความจำนวนมาก

### Rule 5: Thai Typography & Text Resilience (การรองรับภาษาไทยสมบูรณ์)
- ลำดับฟอนต์: `Noto Sans Thai` > `IBM Plex Sans Thai` > `Tahoma` > `Segoe UI`
- สระและวรรณยุกต์ไทยต้องไม่จม ไม่ลอย ไม่ซ้อนทับ และไม่ถูกคลิปตัดขอบ
- ปุ่ม Action ในการ์ดไฟล์ ("เปลี่ยน...", "ล้าง") ต้องล็อคด้วยระบบ Grid 3 คอลัมน์ทางขวาสุดเสมอ (`sticky="e"`) ไม่ให้ตกขอบจอ
- การตัดทอนชื่อไฟล์ยาวเกินกรอบต้องใช้ระบบ **Smart Middle Ellipsis** (`format_display_filename`) ตามสเกลฟอนต์ พร้อมมี Tooltip แสดง Path เต็มเสมอ

### Rule 6: Desktop Performance & Thread Safety (ประสิทธิภาพและความปลอดภัยของเธรด)
- งานประมวลผล Excel หรือดาวน์โหลดอัปเดต ต้องรันบน Background Thread (`threading.Thread(daemon=True)`)
- **ห้ามบล็อก UI Thread หลักโดยเด็ดขาด**
- การอัปเดตสถานะ GUI, Progress bar, หรือ Log จาก Background thread ต้องส่งผ่าน `root.after()` เพื่อความ thread-safe

---

## 4. กระบวนการพัฒนา 9 ขั้นตอน (The 9-Step Development Lifecycle)

ทุกงานพัฒนาต้องปฏิบัติตามลำดับขั้นดังนี้อย่างเคร่งครัด:
1. **INSPECT**: สำรวจไฟล์ต้นทางที่เกี่ยวข้อง ตรวจสอบสถาปัตยกรรมและพฤติกรรมเดิม
2. **ANALYZE**: วิเคราะห์ผลกระทบ ความเสี่ยง และจุดที่อาจเกิด Regression
3. **PLAN**: ร่างแผนการทำงานที่กระชับ พร้อมระบุไฟล์ที่ต้องเปลี่ยนแปลง
4. **APPROVAL**: ขอและรอรับการอนุมัติจากผู้ใช้ก่อนเริ่มทำ
5. **IMPLEMENT**: ดำเนินการแก้ไขแบบ Minimal, Targeted Change
6. **REVIEW**: ตรวจสอบ Code Diff ทั้งหมด ตัดส่วนที่ไม่เกี่ยวข้องออก
7. **TEST**: รันชุดทดสอบอัตโนมัติ (`python test_rules.py`) ตรวจสอบความถูกต้อง
8. **VISUAL QA**: ตรวจสอบหน้าจอโปรแกรมจริงที่ขนาดซูม 100%, 115%, 125%
9. **REPORT**: รายงานสรุปผลการทำงาน ไฟล์ที่แก้ ผลทดสอบ และความเสี่ยง

---

## 5. ประตูคุณภาพ 15 ข้อก่อนการปล่อยโปรแกรม (15-Point Quality Gate)

ก่อนจัดทำ Release ตัวแทนต้องตรวจสอบครบทุกข้อ:
- [ ] 1. ตรรกะคำนวณผ่าน `test_rules.py` 100% OK
- [ ] 2. ข้อมูลพนักงานและวันลาจาก CNTIWEB ตรงตามชีท
- [ ] 3. กฎตัดเวลาวันอาทิตย์/วันหยุด 15:00 น. ทำงานถูกต้อง
- [ ] 4. ระบบ Backup ทำงานถูกต้อง ไฟล์ต้นฉบับไม่เสียหาย
- [ ] 5. สีพื้นหลัง แดชบอร์ด ตรงตามสเปก Apple Soft Light (`#F5F6FA`, `#FFFFFF`)
- [ ] 6. ส่วนหัว (Header) เป็นแบบ Frosted Light และโลโก้ CN ไร้กรอบสี่เหลี่ยมขาว
- [ ] 7. Developer Console เป็นสีกราไฟต์ `#1D1D1F` ไม่ดำสนิท
- [ ] 8. ปุ่ม Action ("เปลี่ยน...", "ล้าง") มองเห็นครบทุกปุ่ม ไม่โดนดันตกขอบ
- [ ] 9. ชื่อไฟล์ยาวตัดทอนแบบ Smart Middle Ellipsis พร้อม Tooltip
- [ ] 10. ซูมฟอนต์ 100%, 115%, 125% ข้อความภาษาไทยไม่ล้นกรอบ
- [ ] 11. ชื่อผู้พัฒนาถูกต้อง: **คุณวีรวัช ธำรงดุลภาค (WERAWAT THAMRONGDULLAPARK)**
- [ ] 12. เบอร์ติดต่อถูกต้อง: **063-960-4230**
- [ ] 13. การประมวลผลไม่ค้าง (Thread-safe background execution)
- [ ] 14. ไฟล์ Standalone `.exe` รวม VC++ Runtime ครบถ้วน เปิดได้ทุกเครื่อง
- [ ] 15. อัปเดต `RELEASE_NOTES.md` และ `CHANGELOG.md` ครบถ้วน
