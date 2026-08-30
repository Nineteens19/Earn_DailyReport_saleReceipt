# Daily Sales Receipt to ExcelGLJNL Converter

โปรแกรมแปลงข้อมูลใบเสร็จรับเงินรายวัน (Receipt Files รหัสภาษาไทย CP874 / Windows-874) ให้อยู่ในรูปแบบ GL Journal Voucher ทั้งไฟล์ **Excel (`RV/ExcelGLJNL.xlsx`)** และไฟล์ **Text รายงานบัญชี (`RV/GLJNL.TXT`)** พร้อมระบบ Mapping ผังบัญชีอัตโนมัติจาก **`Ref/MasterRef.xlsx`**

---

## 📁 โครงสร้างโฟลเดอร์ (Folder Structure)

```
DailyReport_saleReceipt/
│
├── Receipt/                   # โฟลเดอร์สำหรับวางไฟล์ใบเสร็จ (.TXT)
│   ├── 046.TXT
│   ├── 047.TXT
│   └── ...
│
├── Ref/                       # โฟลเดอร์เก็บไฟล์ Master Mapping
│   └── MasterRef.xlsx         # ตาราง Map Reference Type -> A/C Code และชื่อบัญชี
│
├── RV/                        # โฟลเดอร์ผลลัพธ์ (Output)
│   ├── ExcelGLJNL.xlsx        # ไฟล์ Excel GL Journal รูปแบบ Column1
│   └── GLJNL.TXT              # ไฟล์ Text Voucher รหัส CP874 ตามมาตรฐานระบบบัญชี
│
├── convert_receipts.py        # โค้ดหลัก Python สำหรับแปลงข้อมูล
├── run.sh                     # Runfile สำหรับ Mac / Linux (รันผ่าน Terminal หรือดับเบิ้ลคลิก)
├── runfile                    # Executable Runfile สำหรับ Mac / Linux
├── run.bat                    # Batch Script สำหรับ Windows (ดับเบิ้ลคลิกเพื่อรัน)
└── README.md                  # คู่มือการใช้งาน
```

---

## 🚀 วิธีการใช้งาน (How to Run)

### สำหรับ Mac / Linux
เปิด Terminal ในโฟลเดอร์นี้ แล้วพิมพ์คำสั่ง:
```bash
./run.sh
# หรือ
./runfile
```

### สำหรับ Windows
- ดับเบิ้ลคลิกที่ไฟล์ **`run.bat`** ได้ทันที

---

## 📦 สำหรับเครื่องปลายทางที่ "ไม่มี Python" ติดตั้งในเครื่อง

สามารถเลือกทำได้ **2 วิธี** ที่สะดวกที่สุดดังนี้:

### วิธีที่ 1: Pack เป็นไฟล์ `.exe` ตัวเดียวจบ (PyInstaller)
เหมาะสำหรับการแจกจ่ายไฟล์เดียว ไม่ต้องติดตั้งอะไรเพิ่ม:
1. บนเครื่องที่มี Python ให้รันคำสั่ง:
   ```bash
   pip install pyinstaller
   pyinstaller --onefile --name convert_receipts convert_receipts.py
   ```
2. นำไฟล์ `dist\convert_receipts.exe` ที่ได้มาวางไว้ที่โฟลเดอร์โปรเจกต์คู่กับ `run.bat`
3. เครื่องปลายทางสามารถดับเบิ้ลคลิก `run.bat` หรือ `convert_receipts.exe` ใช้งานได้ทันที 100%

### วิธีที่ 2: ใช้ Python Embeddable Runtime (พกพาโฟลเดอร์ Python ไปด้วย)
เหมาะสำหรับองค์กรที่ไม่ต้องการให้ Antivirus บล็อกไฟล์ `.exe` และยังแก้ไขโค้ดได้:
1. ดาวน์โหลด **Windows embeddable package (64-bit)** จาก [python.org](https://www.python.org/downloads/windows/) (เช่น `python-3.11.x-embed-amd64.zip`)
2. แตกไฟล์ zip ลงในโฟลเดอร์โปรเจกต์นี้ ตั้งชื่อโฟลเดอร์ว่า **`python`** (จะมีไฟล์ `python\python.exe`)
3. นำ library `openpyxl` และ `et_xmlfile` มาวางไว้ในโฟลเดอร์ `python\`
4. สคริปต์ `run.bat` ได้ถูกเขียนให้ตรวจพบโฟลเดอร์ `python\` อัตโนมัติและรันได้ทันทีโดยไม่ต้องติดตั้ง Python ลงในเครื่อง Windows

---

## ⚙️ การตั้งค่าและ Mapping (`Ref/MasterRef.xlsx`)

ในไฟล์ `Ref/MasterRef.xlsx` คุณสามารถกำหนดค่าผังบัญชีได้ตามต้องการ:

| Reference Type | Value | Account Name (ทางเลือก) |
| :--- | :--- | :--- |
| `credit card` | `01000B#TTB` | `TTB-GISB(C/C)#838-2-00367-4` |
| `t/f` | `01001TTB09` | `TTB-GISB(S/A)#838-2-00367-4` |
| `cash` | `01001TTB09` | `TTB-GISB(S/A)#838-2-00367-4` |

---

## 📋 ตัวเลือกเพิ่มเติม (Command-line Options)

คุณสามารถระบุตัวเลือกเพิ่มเติมได้เมื่อรันผ่าน Python:
```bash
python3 convert_receipts.py --receipt-dir ./Receipt --ref-file ./Ref/MasterRef.xlsx --output-dir ./RV --rv-no RVB2608045 --rv-date 28/08/26
```

- `--receipt-dir`: ระบุโฟลเดอร์ที่เก็บไฟล์ใบเสร็จ (ค่าเริ่มต้น: `./Receipt`)
- `--ref-file`: ระบุที่อยู่ไฟล์ MasterRef (ค่าเริ่มต้น: `./Ref/MasterRef.xlsx`)
- `--output-dir`: ระบุโฟลเดอร์สำหรับบันทึกผลลัพธ์ (ค่าเริ่มต้น: `./RV`)
- `--rv-no`: ระบุเลขที่ RV Voucher เอง (หากไม่ระบุจะคำนวณให้อัตโนมัติ)
- `--rv-date`: ระบุวันที่ของ Voucher (หากไม่ระบุจะใช้วันที่จากใบเสร็จล่าสุด)
