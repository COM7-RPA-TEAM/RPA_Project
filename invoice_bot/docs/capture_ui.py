# -*- coding: utf-8 -*-
"""เปิดหน้าจอ InvoiceBot ใส่ข้อมูลตัวอย่าง แล้วแคปเป็นภาพ ui_screenshot.png
รันจากที่ไหนก็ได้:  python invoice_bot/docs/capture_ui.py
"""
import os
import sys
import time
import ctypes
import tkinter as tk
from PIL import ImageGrab

# ทำงานในโฟลเดอร์ docs/ เสมอ และให้ import ui.py (โฟลเดอร์ bot) + d365_automation (repo root) ได้
_DOCS = os.path.dirname(os.path.abspath(__file__))
_BOT = os.path.dirname(_DOCS)          # invoice_bot/
_ROOT = os.path.dirname(_BOT)          # repo root
os.chdir(_DOCS)
for _p in (_BOT, _ROOT):
    if _p not in sys.path:
        sys.path.insert(0, _p)

# ให้พิกัด winfo ตรงกับพิกเซลจริง (กัน DPI scaling ทำให้ครอปเพี้ยน)
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

import ui as ui

root = tk.Tk()
app = ui.InvoiceBotUI(root)

# ----- ใส่ข้อมูลตัวอย่างให้ภาพดูสมจริง -----
app.url_var.set("https://com7-uat.sandbox.operations.dynamics.com/?cmp=gi")
app.email_var.set("yourname@comseven.com")
app.pwd_var.set("••••••••••")
app.company_var.set("gi")
app.src_var.set("manual")
app._toggle_src()
app.manual_text.insert("1.0", "SI24000001\nSI24000002\nSI24000003")
app.dl_var.set(r"C:\Users\You\Documents\Invoices")
app.channel_var.set("Microsoft Edge (แนะนำ)")

for line in [
    "=== เริ่มการรันระบบ Invoice → PDF Bot ===",
    "📑 พบ Invoice ที่ต้องดาวน์โหลดทั้งหมด 3 รายการ",
    "✅ ใช้ session เดิมเข้าระบบสำเร็จ — ข้าม login/MFA",
    "🌟 (1/3) กำลังประมวลผล Invoice: SI24000001",
    "✅ พบ Invoice SI24000001 ในตารางแล้ว",
    "📥 รับไฟล์ download อัตโนมัติ: SI24000001.pdf",
]:
    app.log.insert("end", line + "\n")
app.prog_var.set("1/3 ใบ")
app.progress.configure(maximum=3, value=1)

root.update_idletasks()
root.update()
root.lift()
root.attributes("-topmost", True)
root.update()
time.sleep(1.2)

x = root.winfo_rootx()
y = root.winfo_rooty()
w = root.winfo_width()
h = root.winfo_height()
img = ImageGrab.grab(bbox=(x, y, x + w, y + h))
img.save("ui_screenshot.png")
root.destroy()
print(f"saved ui_screenshot.png ({w}x{h})")
