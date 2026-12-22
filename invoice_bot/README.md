# invoice_bot — D365 Invoice → PDF  ✅

อ่านรายการ Invoice (จากไฟล์ Excel หรือพิมพ์เอง) → Filter ใน D365 (Invoice journal) →
View Invoice Form → Export เป็น PDF ลงเครื่อง ทำได้ทีละหลายใบในครั้งเดียว

## ไฟล์ในโฟลเดอร์นี้
| ไฟล์ | หน้าที่ |
|------|---------|
| `bot.py` | คลาส `D365InvoiceBot` (flow หลัก สืบทอด `BasePlaywrightBot`) |
| `run.py` | รันแบบ command line (อ่าน config จาก `.env` ที่ repo root) |
| `ui.py` | หน้าจอ Desktop (Tkinter) สำหรับผู้ใช้ทั่วไป |
| `run_ui.bat` | เปิด UI จาก source |
| `version.py` | เลขเวอร์ชัน — ขยับก่อน build ทุกครั้ง |
| `build.spec` / `build.bat` | build เป็น `dist/InvoiceBot_v<เวอร์ชัน>.exe` |
| `Source/invoice_data.xlsx` | ไฟล์ข้อมูลตัวอย่าง (คอลัมน์ `InvoiceNumber`) |
| `docs/` | คู่มือผู้ใช้ (PDF) + สคริปต์สร้างคู่มือ |

## วิธีใช้

### A) Desktop UI (แนะนำ) — `run_ui.bat` หรือ `python ui.py`
- ใส่ **D365 URL** ได้เอง · เลือกแหล่ง Invoice (**Excel** หรือ **พิมพ์เลขที่เอง**)
- เลือก **โฟลเดอร์ปลายทาง** · ปุ่ม Run/Stop + progress + log สด
- ตัวเลือกขั้นสูง: Menu item, เบราว์เซอร์, Headless, จำ session

**Build .exe:** ขยับเลขใน `version.py` → ดับเบิลคลิก `build.bat` → ได้ `dist/InvoiceBot_v<เวอร์ชัน>.exe`
(ชื่อไฟล์มีเวอร์ชันเพื่อกันการรันไฟล์เก่า · เวอร์ชันโชว์ที่หัวหน้าต่างและบรรทัดแรกของ log)
นำไปวางเครื่องที่มี **Microsoft Edge** ได้เลย (ไม่ต้องติดตั้งอะไร)
> ⚠️ ใน .exe เลือกเบราว์เซอร์ได้เฉพาะ **Edge / Chrome** (ไม่ใช่ Chromium) ·
> ตรวจสุขภาพ: `InvoiceBot.exe --selftest`

### B) Command line — `python run.py`
1. เตรียม `Source/invoice_data.xlsx` (คอลัมน์ `InvoiceNumber` เช่น `SI24000001`)
2. สร้าง `.env` ที่ **repo root** (ดูตารางด้านล่าง)
3. `..\.venv\Scripts\python.exe run.py`
4. ครั้งแรกยืนยัน MFA → session ถูกบันทึกที่ `invoice_bot/auth_state.json` รอบถัดไปข้ามให้
5. ไฟล์ PDF ออกที่ `invoice_bot/Downloads/Invoices/<เลขที่>.pdf`

## `.env` (วางที่ repo root)
| ตัวแปร | ค่าปริยาย | ความหมาย |
|--------|-----------|----------|
| `D365_URL` · `USER_EMAIL` · `USER_PASSWORD` | — | จำเป็น |
| `D365_COMPANY` | `gi` | บริษัท (cmp) |
| `INVOICE_MENU_ITEM` | `CustInvoiceJournal` | Menu item ของ List page |
| `INVOICE_COLUMN` | `InvoiceNumber` | คอลัมน์เลขที่ Invoice ใน Excel |
| `FILTER_FIELD` | `Invoice` | คอลัมน์ที่ใช้ Quick Filter |
| `DOWNLOAD_DIR` | `invoice_bot/Downloads/Invoices` | โฟลเดอร์เก็บ PDF |
| `AUTH_STATE` | `invoice_bot/auth_state.json` | ไฟล์ session (ตั้ง `""` เพื่อปิด) |
| `DEBUG` | `1` | เก็บ screenshot/HTML ที่ `Downloads/Invoices/_debug` |

> ฟอร์มที่พิมพ์ถูกล็อกเป็น `Invoice/Receipt V2 (GI)` เท่านั้น (ค่าคงที่ `VIEW_OPTION` ใน `bot.py`)

## flow (verify แล้วกับ UAT)
อ่านเลขที่ → Login (หรือ session เดิม) → เปิด `?cmp=gi&mi=CustInvoiceJournal` →
แต่ละใบ: Quick Filter → เลือกแถว → **Invoice** tab → **View** → **Invoice/Receipt V2 (GI)** →
รอ "Processing operation" → SSRS viewer กด **Export → PDF** → ดักด้วย `context.on("download")`

## หมายเหตุทางเทคนิค
- D365 render grid cell เป็น `<input>` → จับด้วย control name `CustInvoiceJour_InvoiceNum_Grid` + อ่าน `value` (`get_by_text` ใช้ไม่ได้)
- Headless **ใช้กับขั้น Export ไม่ได้** (SSRS viewer render ไม่ครบ) — ต้องเปิดหน้าต่างเบราว์เซอร์

## คู่มือผู้ใช้ (ภาษาไทย)
`docs/InvoiceBot_UserGuide_TH.pdf` — สร้างใหม่ได้ด้วย:
`python docs/capture_ui.py` → `python docs/annotate_ui.py` → `python docs/build_manual.py`
