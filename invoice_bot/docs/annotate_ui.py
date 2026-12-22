# -*- coding: utf-8 -*-
"""เพิ่มหมายเลขกำกับ (1-5) ลงบน ui_screenshot.png -> ui_annotated.png"""
import json
import os
os.chdir(os.path.dirname(os.path.abspath(__file__)))  # ทำงานในโฟลเดอร์ docs/ เสมอ
from PIL import Image, ImageDraw, ImageFont

GUT = 46           # ความกว้างแถบซ้ายสำหรับใส่หมายเลข
BLUE = (11, 83, 148)

src = Image.open("ui_screenshot.png").convert("RGB")
w, h = src.size
canvas = Image.new("RGB", (w + GUT, h), "white")
canvas.paste(src, (GUT, 0))
d = ImageDraw.Draw(canvas)

try:
    font = ImageFont.truetype(r"C:\Windows\Fonts\tahomabd.ttf", 20)
except Exception:
    font = ImageFont.load_default()

# (หมายเลข, ตำแหน่ง y กึ่งกลางของแถวที่ต้องการชี้)
# อ่านจาก ui_marks.json ที่ capture_ui.py วัดจากหน้าจอจริง
with open("ui_marks.json", encoding="utf-8") as f:
    badges = [(int(k), v) for k, v in json.load(f).items()]
os.remove("ui_marks.json")
R = 15
cx = GUT // 2
for num, cy in badges:
    d.ellipse([cx - R, cy - R, cx + R, cy + R], fill=BLUE)
    txt = str(num)
    bb = d.textbbox((0, 0), txt, font=font)
    tw, th = bb[2] - bb[0], bb[3] - bb[1]
    d.text((cx - tw / 2 - bb[0], cy - th / 2 - bb[1]), txt, fill="white", font=font)
    # ลูกศรเล็กๆ ชี้เข้าหา field
    d.line([cx + R, cy, GUT - 1, cy], fill=BLUE, width=2)

# กรอบบางๆ รอบภาพหน้าจอให้ดูเป็นสัดส่วน
d.rectangle([GUT, 0, w + GUT - 1, h - 1], outline=(180, 190, 205), width=1)
canvas.save("ui_annotated.png")
print(f"saved ui_annotated.png ({canvas.size[0]}x{canvas.size[1]})")
