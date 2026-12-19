# ระบบสร้างสไลด์รายงานประจำเดือน MLPR อัตโนมัติ (Google Sheets -> Auto-PPTX)

ระบบเว็บแอปสำหรับดึงข้อมูลจากฐานข้อมูล Google Sheets (`MLPR_Template_กรอกข้อมูลง่าย`) มาแสดงผลเป็น Dashboard ตรวจสอบข้อมูล และส่งออกเป็นไฟล์ PowerPoint (`.pptx`) รูปแบบเดียวกับ **`MLPR_Sample_Presentation.pptx`** ได้อัตโนมัติ

## ความสามารถหลัก
- **เชื่อมต่อ Google Sheets โดยตรง** (ผ่านลิงก์ Sheet URL หรือ ID) และรองรับการอัปโหลดไฟล์ `.xlsx` สำรอง
- **เลือกเดือนอัตโนมัติ** จากแท็บ `YYYY-MM` (ข้ามแท็บ `T7_ต้นแบบ` อัตโนมัติ)
- **รองรับการย้ายทีมและลาพักงาน** อ้างอิงสถานะจริงจากชีต `1B_ประวัติการย้ายทีม` ณ สิ้นเดือนนั้น (เช่น `ทีม 1–5`, `ทีม QC`, `พักงาน / ลา`, `ลาออก`, `ทีมอื่น`)
- **ครบทุกหมวดสไลด์**:
  1. หน้าปก & สารบัญ (6 หัวข้อ)
  2. `T+7` และ `R1–R10`: กราฟรายวันพร้อมเส้นเป้าหมาย + **ระบุวันที่ Min/Max ชัดเจน** + เปรียบเทียบย้อนหลัง 3 เดือน + หน้าใส่ภาพตัวอย่าง QC
  3. ทีมหลัก (`ทีม 1–5`): การ์ด KPI + ตารางสมาชิก + กราฟ Donut สัดส่วนงาน
  4. ทีม `Temp`: แบ่งกลุ่มวันทำงาน (`20–31`, `10–19`, `1–9` วัน)
  5. `Top Performance & QC`: จัดอันดับทีม `Temp` และ `ทีม 1–5` พร้อมเปรียบเทียบอันดับกับเดือนก่อน
  6. `มูลค่าที่ตรวจสอบได้` (`T+7`, `R1-R7`, `SLA` เทียบ `Avg. 2568`) และ `สรุปผลงานและสัดส่วน Product/Day (ทีม QC)`
  7. หน้าปิดท้าย (Thank You)

---

## วิธีใช้งานบนเครื่องคอมพิวเตอร์ (Windows — ดับเบิลคลิกเดียว)
1. ติดตั้ง **Python 3.10 ขึ้นไป** (ติ๊ก `Add Python to PATH`)
2. แตกไฟล์ `MLPR_Slide_System.zip`
3. ดับเบิลคลิกไฟล์ **`run_app.bat`**
4. วางลิงก์ Google Sheets (ตั้งแชร์เป็น **ทุกคนที่มีลิงก์อ่านได้**) หรืออัปโหลดไฟล์ `.xlsx` → เลือกเดือน → กด **ดาวน์โหลด PowerPoint (.pptx)**

### สำหรับ Mac / Linux
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

---

## วิธีนำขึ้น GitHub และเปิดใช้เว็บฟรี (Streamlit Community Cloud)
1. สร้าง Repository ใหม่บน GitHub (Public หรือ Private ก็ได้)
2. อัปโหลดไฟล์ทั้งหมดในโฟลเดอร์ `MLPR_Slide_System/` ขึ้นไป (`app.py`, `data_loader.py`, `pptx_engine.py`, `requirements.txt`, `run_app.bat`, `README.md`)
3. ไปที่ [share.streamlit.io](https://share.streamlit.io) → เชื่อมต่อบัญชี GitHub → เลือก Repository และไฟล์ `app.py` → กด **Deploy**
4. นำลิงก์ Google Sheets ของคุณมาวางในแถบซ้าย (ตั้งสิทธิ์แชร์แบบ **Viewer / ทุกคนที่มีลิงก์ดูได้**) ก็ใช้งานผ่านเบราว์เซอร์ได้จากทุกเครื่องทันทีครับ

---

## โครงสร้างไฟล์
- `app.py` — หน้าเว็บ Dashboard (Streamlit) สำหรับพรีวิวข้อมูลและกดส่งออก `.pptx`
- `data_loader.py` — ตัวอ่านข้อมูลจาก Google Sheets / `.xlsx` รองรับทุกชีตในเทมเพลต MLPR
- `pptx_engine.py` — ตัวสร้างสไลด์ PowerPoint (`.pptx`) และกราฟ Matplotlib ความละเอียดสูง
- `requirements.txt` — รายการไลบรารี Python ที่ต้องใช้
- `run_app.bat` — สคริปต์เปิดโปรแกรมแบบคลิกเดียวบน Windows
