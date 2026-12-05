# Construction Timeline Tracker — Web App + OneDrive

Web App สำหรับกรอก/อัปเดตข้อมูล **Construction Timeline Tracker** (ตามไฟล์ template `Construction_timeline_tracker_Template_BIC.xlsx`)
โดยบันทึกข้อมูลลงไฟล์ Excel บน **OneDrive** ซึ่งทำหน้าที่เป็น database

```
เบราว์เซอร์ (Web App)  ──login Microsoft (MSAL)──►  Microsoft Graph API  ──►  OneDrive / ConstructionTimelineDB.xlsx
                                                                              └─ ชีต Data, Excel Table "Projects"
```

- เป็นเว็บแบบ static (HTML/CSS/JS ล้วน) ไม่มีเซิร์ฟเวอร์และไม่ต้อง build — โฮสต์บน GitHub Pages ได้ฟรี
- ผู้ใช้ login ด้วยบัญชี Microsoft ของตัวเอง แอปอ่าน/เขียนไฟล์ด้วยสิทธิ์ของผู้ใช้นั้น
- ข้อมูล 1 แถว = 1 สาขา (หรือ 1 phase) มีครบทุกคอลัมน์ตาม template: ข้อมูลทั่วไป, CAPEX, %Progress, ทุก milestone (Target / Plan / Actual), Pre-RWA, RAW 1-2, GO และ Remark
- คำนวณสูตรเหมือน template อัตโนมัติ: **Status, Target GO, Approve ?, Approved CAPEX, Actual CAPEX, Final Layout / Perspective Target (+30 วัน), Phasing Target (+15 วัน)** และค่าแนะนำ Pre-RWA / RAW 1 / RAW 2 (GO −30 / −21 / −7 วัน, แก้ไขได้)
- ทุกช่องวันที่/ตัวเลขกด **N/A** ได้ (ตามข้อ 4 ในวิธีการกรอก)
- แสดงสถานะ milestone: เลยกำหนด / รอดำเนินการ / เสร็จตามแผน / เสร็จล่าช้า, ตัวกรองตามสถานะ / PM / งานล่าช้า, ค้นหา, Export CSV
- ป้องกันการบันทึกทับกัน: ถ้ามีคนอื่นแก้รายการเดียวกันหลังจากคุณเปิดฟอร์ม แอปจะเตือนก่อนบันทึก
- บันทึกผู้แก้ไขและเวลาแก้ไขล่าสุดทุกครั้ง (คอลัมน์ Updated By / Updated At) และกู้ข้อมูลย้อนหลังได้จาก Version history ของ OneDrive

## โครงสร้างไฟล์

| ไฟล์ | หน้าที่ |
|---|---|
| `web/index.html`, `web/css/style.css`, `web/js/app.js` | หน้าเว็บ |
| `web/js/config.js` | **ค่าตั้งค่า** (Client ID, ที่อยู่ไฟล์ OneDrive) |
| `web/schema.json` | นิยามทุกฟิลด์ / หัวคอลัมน์ใน database |
| `web/js/compute.js` | สูตรคำนวณ (เหมือนสูตรใน template) |
| `web/js/store-graph.js` | อ่าน/เขียน Excel บน OneDrive ผ่าน Microsoft Graph |
| `web/js/store-local.js` | โหมดทดลอง (เก็บในเบราว์เซอร์) |
| `web/db/ConstructionTimelineDB.xlsx` | ไฟล์ database เปล่า (แอปอัปโหลดไป OneDrive ให้อัตโนมัติ) |
| `tools/build_db.py` | สร้างไฟล์ database / นำข้อมูลเดิมจาก template เข้า database |
| `tests/graph-store.test.js` | ทดสอบการอ่าน/เขียนกับ Graph จำลอง |

## ขั้นตอนติดตั้ง

### 1) ลงทะเบียนแอปใน Microsoft Entra ID (Azure) — ทำครั้งเดียว

1. เข้า <https://entra.microsoft.com> (หรือ portal.azure.com) → **App registrations** → **New registration**
2. Name: `Construction Timeline Tracker`
3. Supported account types:
   - ใช้ OneDrive ขององค์กร (Microsoft 365) อย่างเดียว → *Accounts in this organizational directory only*
   - ใช้ OneDrive ส่วนตัวด้วย → *Accounts in any organizational directory and personal Microsoft accounts*
4. Redirect URI: เลือก **Single-page application (SPA)** แล้วใส่ URL ของเว็บ เช่น
   - `https://natakornap.github.io/nata/` (GitHub Pages)
   - `http://localhost:8000/` (ทดสอบในเครื่อง)
5. กด Register แล้วคัดลอก **Application (client) ID**
6. เมนู **API permissions** → Add a permission → Microsoft Graph → *Delegated* → เพิ่ม `User.Read`, `Files.ReadWrite`
   และ `Files.ReadWrite.All` (ใช้เมื่อเปิดไฟล์ที่คนอื่นแชร์ให้)
   หากองค์กรบังคับให้ admin อนุมัติ ให้ IT กด *Grant admin consent*

> ถ้าเป็นบัญชีองค์กรแล้วไม่มีสิทธิ์ลงทะเบียนแอป ให้ขอฝ่าย IT ทำขั้นตอนนี้และส่ง Client ID ให้

### 2) ตั้งค่าแอป

แก้ `web/js/config.js` ใส่ `clientId` (และ `tenant` ถ้าใช้เฉพาะบัญชีองค์กร)
หรือเปิดเว็บแล้วกดไอคอน ⚙️ ตั้งค่า (ค่าที่ตั้งในหน้าเว็บเก็บเฉพาะเบราว์เซอร์นั้น)

### 3) เตรียมไฟล์ database บน OneDrive

เลือกอย่างใดอย่างหนึ่ง

- **เริ่มจากไฟล์เปล่า**: เปิดเว็บแล้ว login — ถ้ายังไม่มีไฟล์ แอปจะถามและสร้าง `/ConstructionTracker/ConstructionTimelineDB.xlsx` ให้
- **นำข้อมูลเดิมจาก template เข้า**:
  ```bash
  pip install openpyxl
  ```
  ```bash
  python3 tools/build_db.py --template Construction_timeline_tracker_Template_BIC.xlsx --out ConstructionTimelineDB_seed.xlsx
  ```
  แล้วอัปโหลดไฟล์ที่ได้ไปที่ OneDrive โดยตั้งชื่อ/ตำแหน่งให้ตรงกับ `filePath` (ค่าเริ่มต้น `ConstructionTracker/ConstructionTimelineDB.xlsx`)

> ⚠️ repo นี้เป็น **public** — ห้าม commit ไฟล์ database ที่มีข้อมูลจริง (`.gitignore` กันไฟล์ `*_seed.xlsx` ไว้แล้ว)

### 4) ใช้ไฟล์เดียวกันทั้งทีม (p'Natakorn, p'Beer, PM)

1. เจ้าของไฟล์เปิด OneDrive → คลิกขวาไฟล์ database → **Share** → ให้สิทธิ์ *Can edit* กับสมาชิกทีม → **Copy link**
2. ใส่ลิงก์นั้นใน `shareUrl` ใน `web/js/config.js` (หรือในหน้าตั้งค่า)
3. ทุกคน login ด้วยบัญชีของตัวเอง แอปจะใช้ไฟล์ที่แชร์นี้แทน OneDrive ส่วนตัว

### 5) เผยแพร่เว็บด้วย GitHub Pages

1. Merge โค้ดเข้า branch `main`
2. GitHub repo → **Settings → Pages → Source: GitHub Actions**
3. workflow `.github/workflows/pages.yml` จะ deploy โฟลเดอร์ `web/` ให้อัตโนมัติ → เว็บอยู่ที่ `https://natakornap.github.io/nata/`

## ทดสอบในเครื่อง

```bash
cd web && python3 -m http.server 8000
```

เปิด <http://localhost:8000/> — ถ้ายังไม่ใส่ Client ID แอปจะทำงานใน **โหมดทดลอง** (เก็บข้อมูลในเบราว์เซอร์) เพื่อทดลองใช้งานหน้าจอได้ทันที

```bash
node tests/graph-store.test.js
```

## หมายเหตุเกี่ยวกับไฟล์ database

- ห้ามเปลี่ยนชื่อชีต `Data`, ชื่อตาราง `Projects`, หรือหัวคอลัมน์ (แอปจับคู่ข้อมูลด้วยชื่อหัวคอลัมน์) และห้ามแก้คอลัมน์ `ID`
- เรียงลำดับ / Filter / เพิ่มคอลัมน์ของตัวเองต่อท้ายตารางได้ (แอปจะไม่แตะคอลัมน์ที่ไม่รู้จัก)
- คอลัมน์ที่เป็นสูตรจะถูกคำนวณใหม่ทุกครั้งที่บันทึกจากเว็บ ถ้าแก้ข้อมูลใน Excel โดยตรง ค่าสูตรจะอัปเดตเมื่อมีการบันทึกรายการนั้นจากเว็บครั้งถัดไป
- การคำนวณ Status ใช้เฉพาะช่องที่เป็นวันที่จริง (ช่อง N/A ไม่นับว่าเกิดขึ้นแล้ว)
