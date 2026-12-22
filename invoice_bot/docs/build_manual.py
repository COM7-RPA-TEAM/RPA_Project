# -*- coding: utf-8 -*-
"""สร้างคู่มือใช้งาน Invoice Bot เป็น PDF (ภาษาไทย) ด้วย reportlab + THSarabunNew
รันจากที่ไหนก็ได้ ผลลัพธ์ออกในโฟลเดอร์ docs/ นี้
"""
import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))  # ทำงานในโฟลเดอร์ docs/ เสมอ
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable, KeepTogether, Image
)
from PIL import Image as PILImage

# เลขเวอร์ชันและชื่อฟอร์มอ่านจากโค้ดจริง เพื่อให้คู่มือตรงกับโปรแกรมเสมอ
import re


def _const(path, name):
    src = open(os.path.join("..", path), encoding="utf-8").read()
    return re.search(rf'^{name}\s*=\s*"([^"]+)"', src, re.M).group(1)


VERSION = _const("version.py", "__version__")
FORM = _const("bot.py", "VIEW_OPTION")
EXE = f"InvoiceBot_v{VERSION}.exe"

FONTS = r"C:\Windows\Fonts"
pdfmetrics.registerFont(TTFont("Sarabun", os.path.join(FONTS, "THSarabunNew.ttf")))
pdfmetrics.registerFont(TTFont("Sarabun-Bold", os.path.join(FONTS, "THSarabunNew Bold.ttf")))
# ผูกตัวหนาให้แท็ก <b> ใช้ได้
pdfmetrics.registerFontFamily("Sarabun", normal="Sarabun", bold="Sarabun-Bold",
                              italic="Sarabun", boldItalic="Sarabun-Bold")

# สีหลัก (โทนน้ำเงิน D365)
BLUE = colors.HexColor("#0b5394")
LBLUE = colors.HexColor("#e8f0fe")
GREEN = colors.HexColor("#1e8e3e")
ORANGE = colors.HexColor("#e8710a")
GREY = colors.HexColor("#5f6368")

styles = getSampleStyleSheet()

def S(name, **kw):
    base = dict(fontName="Sarabun", fontSize=16, leading=22, wordWrap="CJK",
                textColor=colors.HexColor("#202124"), spaceAfter=4)
    base.update(kw)
    return ParagraphStyle(name, **base)

st_title   = S("title", fontName="Sarabun-Bold", fontSize=30, leading=34,
               textColor=colors.white, alignment=TA_CENTER)
st_sub     = S("sub", fontSize=17, leading=21, textColor=LBLUE, alignment=TA_CENTER)
st_h       = S("h", fontName="Sarabun-Bold", fontSize=20, leading=26, textColor=BLUE,
               spaceBefore=12, spaceAfter=6)
st_body    = S("body", fontSize=16, leading=23)
st_step    = S("step", fontSize=16, leading=23, leftIndent=8)
st_note    = S("note", fontSize=15, leading=21, textColor=GREY)
st_cellh   = S("cellh", fontName="Sarabun-Bold", fontSize=15, leading=19, textColor=colors.white)
st_cell    = S("cell", fontSize=15, leading=19)


def heading(num, text):
    return Paragraph(f'<font color="#0b5394">{num}.</font>  {text}', st_h)


def bullet(text, color="#0b5394"):
    return Paragraph(f'<font color="{color}">•</font>  {text}', st_body)


def step(n, text):
    return Paragraph(
        f'<font name="Sarabun-Bold" color="#ffffff" backColor="#0b5394"> {n} </font>'
        f'&nbsp;&nbsp;{text}', st_step)


story = []

# ---------- หัวกระดาษ (แถบสีน้ำเงิน) ----------
header_tbl = Table(
    [[Paragraph("คู่มือการใช้งาน Invoice Bot", st_title)],
     [Paragraph(f"โปรแกรมดาวน์โหลด Invoice จาก D365 F&amp;O เป็นไฟล์ PDF อัตโนมัติ &nbsp;|&nbsp; เวอร์ชัน {VERSION}", st_sub)]],
    colWidths=[170 * mm])
header_tbl.setStyle(TableStyle([
    ("BACKGROUND", (0, 0), (-1, -1), BLUE),
    ("TOPPADDING", (0, 0), (-1, 0), 16),
    ("BOTTOMPADDING", (0, -1), (-1, -1), 14),
    ("LEFTPADDING", (0, 0), (-1, -1), 10),
    ("RIGHTPADDING", (0, 0), (-1, -1), 10),
]))
story += [header_tbl, Spacer(1, 14)]

# ---------- 1. โปรแกรมนี้ทำอะไร ----------
story += [heading(1, "โปรแกรมนี้ทำอะไร")]
story += [Paragraph(
    "ช่วยดาวน์โหลด <b>ใบแจ้งหนี้/ใบเสร็จรับเงิน (Invoice/Receipt)</b> จากระบบ Dynamics 365 "
    "ออกมาเป็นไฟล์ PDF ลงเครื่องโดยอัตโนมัติ ทำได้ทีละหลายใบในครั้งเดียว "
    "เพียงระบุเลขที่ Invoice ที่ต้องการ", st_body),
    Paragraph(f"โปรแกรมพิมพ์ฟอร์ม <b>{FORM}</b> เท่านั้น", st_body)]
story += [Spacer(1, 6)]

# ---------- 2. สิ่งที่ต้องมีก่อนใช้งาน ----------
story += [heading(2, "สิ่งที่ต้องเตรียมก่อนใช้งาน")]
story += [bullet(f"ไฟล์โปรแกรม <b>{EXE}</b> &mdash; ถ้ามีไฟล์รุ่นเก่าในเครื่อง ให้ลบทิ้งก่อน"),
          bullet("เครื่องที่มี <b>Microsoft Edge</b> (มีอยู่แล้วในทุกเครื่อง Windows)"),
          bullet("บัญชี (อีเมล + รหัสผ่าน) ที่เข้าใช้งาน D365 ได้ และมือถือสำหรับยืนยัน MFA"),
          bullet("รายการเลขที่ Invoice ที่ต้องการ (เป็นไฟล์ Excel หรือพิมพ์เองก็ได้)")]
story += [Spacer(1, 6)]

# ---------- 3. วิธีเปิดโปรแกรม ----------
story += [heading(3, "วิธีเปิดโปรแกรม")]
story += [Paragraph(f"ดับเบิลคลิกที่ไฟล์ <b>{EXE}</b> แล้วรอสักครู่ (อาจใช้เวลาถึง 1 นาที) "
                    f"โปรแกรมจะเปิดหน้าจอขึ้นมา โดยมีเลขเวอร์ชัน <b>v{VERSION}</b> ที่หัวหน้าต่าง "
                    "(ครั้งแรกอาจมีหน้าต่าง Windows เตือนความปลอดภัย ให้กด "
                    "<b>More info</b> แล้วกด <b>Run anyway</b>)", st_body)]
story += [Spacer(1, 6)]

# ---------- 4. ขั้นตอนการใช้งาน ----------
# ภาพหน้าจอพร้อมหมายเลขกำกับ (ตรงกับขั้นตอน 1-5) — เก็บหัวข้อ+ภาพไว้ด้วยกัน กัน orphan
_shot = "ui_annotated.png"
_cw = 150 * mm
_iw, _ih = PILImage.open(_shot).size
_img = Image(_shot, width=_cw, height=_cw * _ih / _iw)
_cap = Paragraph("รูปที่ 1: หน้าจอโปรแกรม — หมายเลข 1–5 ในภาพ ตรงกับขั้นตอนด้านล่าง",
                 S("cap", fontSize=14, leading=18, textColor=GREY, alignment=TA_CENTER))
story += [KeepTogether([heading(4, "ขั้นตอนการใช้งาน"), Spacer(1, 4),
                        _img, Spacer(1, 3), _cap]), Spacer(1, 8)]

story += [
    step(1, "กรอก <b>D365 URL</b> ของระบบที่ต้องการ (เช่น ระบบทดสอบหรือใช้งานจริง)"),
    step(2, "กรอก <b>Email</b> และ <b>Password</b> ที่ใช้เข้า D365 และตรวจรหัสบริษัทในช่อง <b>Company (cmp)</b>"),
    step(3, "เลือกแหล่งเลขที่ Invoice อย่างใดอย่างหนึ่ง:"),
    Paragraph('&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&ndash; <b>นำเข้าไฟล์ Excel</b> : '
              'กด “เลือกไฟล์…” แล้วเลือกไฟล์ที่มีคอลัมน์ชื่อ <b>InvoiceNumber</b>', st_step),
    Paragraph('&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&ndash; <b>พิมพ์เลขที่เอง</b> : '
              'พิมพ์เลขที่ Invoice ในช่อง บรรทัดละ 1 เลข', st_step),
    step(4, "กด “เลือกโฟลเดอร์…” เพื่อกำหนดที่เก็บไฟล์ PDF ที่ดาวน์โหลด"),
    step(5, "กดปุ่ม <b>“เริ่มดาวน์โหลด”</b> (ใต้กรอบตัวเลือกขั้นสูง)"),
    step(6, "เมื่อเบราว์เซอร์เปิดขึ้น ให้ <b>ยืนยันตัวตน (MFA) ผ่านมือถือ</b> "
            "<font color='#5f6368'>(ครั้งต่อไปจะข้ามให้ จนกว่า session จะหมดอายุ)</font>"),
]
story += [Spacer(1, 4)]
story += [Paragraph("จากนั้นโปรแกรมจะทำงานเอง — ดูความคืบหน้าได้จากแถบด้านล่างและหน้าต่าง Log "
                    "เมื่อเสร็จจะมีข้อความสรุปว่าสำเร็จกี่ใบ ระหว่างทำงานอย่าคลิกหรือเลื่อนเมาส์ในหน้าต่าง "
                    "เบราว์เซอร์ที่โปรแกรมเปิดขึ้นมา", st_note)]
story += [Spacer(1, 6)]

# ---------- 5. ไฟล์ออกที่ไหน ----------
story += [heading(5, "ไฟล์ PDF ที่ได้")]
story += [Paragraph("ไฟล์จะถูกบันทึกในโฟลเดอร์ที่เลือกไว้ ตั้งชื่อตามเลขที่ Invoice เช่น "
                    "<b>SI24000001.pdf</b> &nbsp;(กดปุ่ม “เปิดโฟลเดอร์ปลายทาง” "
                    "เพื่อเปิดดูได้ทันที) ถ้ารันเลขที่เดิมซ้ำ ไฟล์เดิมจะถูกเขียนทับ", st_body)]
story += [Spacer(1, 8)]

# ---------- 6. เคล็ดลับ & ข้อควรระวัง (กล่องสี) ----------
tip_rows = [
    [Paragraph("เคล็ดลับ &amp; ข้อควรระวัง", st_cellh)],
    [Paragraph("• ช่อง “เบราว์เซอร์” ให้เลือก <b>Microsoft Edge</b> (ค่าเริ่มต้น) "
               "หรือ Google Chrome เท่านั้น &mdash; อย่าเลือก Chromium", st_cell)],
    [Paragraph("• <b>อย่าติ๊ก Headless</b> ในการใช้งานปกติ (โหมดซ่อนเบราว์เซอร์ "
               "จะดาวน์โหลด PDF ไม่ได้)", st_cell)],
    [Paragraph("• โปรแกรมจำค่าที่กรอกล่าสุดให้ (ยกเว้นรหัสผ่าน ที่ไม่บันทึกเพื่อความปลอดภัย)", st_cell)],
    [Paragraph("• เก็บไฟล์ PDF อย่างปลอดภัย เพราะมีข้อมูลลูกค้าและการเงิน", st_cell)],
    [Paragraph("• <b>ห้ามส่งไฟล์ auth_state.json</b> (อยู่ข้างไฟล์โปรแกรม) ให้ผู้อื่น เพราะเป็นข้อมูลการเข้าระบบของคุณ "
               "ถ้าจะส่งโปรแกรมต่อ ให้ส่งเฉพาะไฟล์ .exe", st_cell)],
]
tip = Table(tip_rows, colWidths=[170 * mm])
tip.setStyle(TableStyle([
    ("BACKGROUND", (0, 0), (-1, 0), ORANGE),
    ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#fff3e6")),
    ("BOX", (0, 0), (-1, -1), 0.6, ORANGE),
    ("TOPPADDING", (0, 0), (-1, -1), 6),
    ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ("LEFTPADDING", (0, 0), (-1, -1), 10),
    ("RIGHTPADDING", (0, 0), (-1, -1), 10),
]))
story += [KeepTogether(tip), Spacer(1, 10)]

# ---------- 7. ปัญหาที่พบบ่อย ----------
story += [heading(6, "ปัญหาที่พบบ่อย (FAQ)")]
faq = [
    ["อาการ", "วิธีแก้"],
    ["เปิดโปรแกรมแล้วเด้งปิด / error",
     "ตรวจว่ามี Microsoft Edge ในเครื่อง แล้วลองเปิดใหม่ "
     f"(หรือสั่ง {EXE} --selftest เพื่อตรวจสุขภาพ)"],
    ["หา Invoice ไม่เจอ",
     "ตรวจเลขที่ Invoice ให้ตรงกับในระบบ และเลือกบริษัท (Company) ให้ถูก"],
    [f"Log ขึ้นว่าหาเมนู “{FORM}” ไม่เจอ",
     "โปรแกรมจะข้ามใบนั้นและไม่พิมพ์ฟอร์มอื่นแทน ให้ลองเปิดใบนั้นใน D365 "
     "แล้วดูว่ามีฟอร์มนี้ในเมนู View หรือไม่"],
    ["ดาวน์โหลดไม่ได้บางใบ",
     "ดูสรุปท้ายงานว่าใบไหนพลาด แล้วลองรันเฉพาะใบนั้นอีกครั้ง"],
    ["ต้องยืนยัน MFA ทุกครั้ง",
     "ติ๊กช่อง “จำ session (ข้าม MFA รอบถัดไป)” ไว้"],
    ["ทำงานผิดปกติ หรือค้าง",
     "ติ๊กช่อง <b>Debug</b> แล้วรันใบนั้นอีกครั้ง จากนั้นส่งข้อความใน Log และโฟลเดอร์ _debug "
     "(อยู่ในโฟลเดอร์ปลายทาง) ให้ทีม RPA &mdash; ในนั้นมีข้อมูลลูกค้า ให้ส่งเฉพาะภายในทีม"],
]
faq_data = [[Paragraph(faq[0][0], st_cellh), Paragraph(faq[0][1], st_cellh)]]
for a, b in faq[1:]:
    faq_data.append([Paragraph(a, st_cell), Paragraph(b, st_cell)])
faq_tbl = Table(faq_data, colWidths=[55 * mm, 115 * mm])
faq_tbl.setStyle(TableStyle([
    ("BACKGROUND", (0, 0), (-1, 0), BLUE),
    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, LBLUE]),
    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#c5d3e8")),
    ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ("TOPPADDING", (0, 0), (-1, -1), 5),
    ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ("LEFTPADDING", (0, 0), (-1, -1), 8),
    ("RIGHTPADDING", (0, 0), (-1, -1), 8),
]))
story += [faq_tbl, Spacer(1, 12)]

# ---------- ท้ายกระดาษ ----------
story += [HRFlowable(width="100%", thickness=0.8, color=colors.HexColor("#c5d3e8"))]
story += [Paragraph("จัดทำโดยทีม RPA &bull; สำหรับใช้งานภายในองค์กร",
                    S("foot", fontSize=13, leading=16, textColor=GREY, alignment=TA_CENTER))]

OUT = "InvoiceBot_UserGuide_TH.pdf"
doc = SimpleDocTemplate(OUT, pagesize=A4,
                        leftMargin=20 * mm, rightMargin=20 * mm,
                        topMargin=15 * mm, bottomMargin=15 * mm,
                        title="คู่มือการใช้งาน Invoice Bot")
doc.build(story)
print("สร้างไฟล์สำเร็จ:", os.path.abspath(OUT))
