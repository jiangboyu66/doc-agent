"""生成测试夹具 scan-photo-points.pdf 与 scan-photo-points.truth.json：用手机拍的一页商业登记摘录（虚构内容），与
scan-photo-register.pdf 同样拍法（灰度照片按 RGB 存、没有分辨率，页面按 72 dpi 是 27.5×38.6 英寸），换了两处：
  - 页眉右栏是转移登记："Transfer CH-000.111.222-3" / "from: CH-000.111.222-3/a" / "to:"，"to:" 正好在下面表格
    "Ref"一栏编号的上方，中间隔着表头、相距四十多磅；
  - 备注里的金额、股数、日期带小数点、千分位逗号。
字母是深灰，标点（. , : /）印得浅：拍糊后最深处 190 上下、纸色 242，比墨迹的分界浅（2026-12-11 会话 6efe8934，ABB 登记
摘录上的小数点、斜杠、冒号都是这样）。
易错点：
  - "Ref"一栏的编号上下排成一长条，被当成竖排的字整列去掉；整组的上下范围把远处的"to:"也包进去，"to:"跟着去掉，留在底图上；
  - 块图只画灰度低于 128 的墨迹：浅的标点整个不在块图里，只看块图识别时"CHF 2.50"读成"CHF 2 50"，"…-3/a"读成"…-3 a"。
标准答案（truth.json 给出各个浅标点在页面上的位置，pt，A4 纸面）："to:"在某个块里，底图上没有它；每个浅标点都落在某个块里，
        块图上这个位置有比纸色深的笔画。
用法：python scan-photo-points.py [输出路径]（需要 Pillow、numpy 与 reportlab；字体用 DejaVu Sans）"""
import io
import json
import os
import sys

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

PW, PH = 1980, 2777
A4W = 595.28
PX = PW / A4W  # 每 pt（按 A4 纸面）的像素
out = sys.argv[1] if len(sys.argv) > 1 else "scan-photo-points.pdf"
truth_path = os.path.splitext(out)[0] + ".truth.json"
SANS = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
LIGHT = "/usr/share/fonts/truetype/dejavu/DejaVuSans-ExtraLight.ttf"
PAPER, FAINT, INK, RULE, POINT = 242, 105, 70, 95, 200


def font(path: str, size_pt: float) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(path, int(round(size_pt * PX)))


at = lambda x, y: (int(round(x * PX)), int(round(y * PX)))
page = Image.new("L", (PW, PH), PAPER)
d = ImageDraw.Draw(page)
label, body, title = font(LIGHT, 8), font(SANS, 8.5), font(LIGHT, 14)
points: list[dict] = []


def rule(x0: float, y0: float, x1: float, y1: float) -> None:
    d.line([at(x0, y0), at(x1, y1)], fill=RULE, width=3)


def text(x: float, y: float, s: str, f: ImageFont.FreeTypeFont = body) -> None:
    """一行字：字母深灰，标点浅灰；记下每个浅标点墨迹的范围（pt）"""
    cx = x * PX
    for ch in s:
        if ch in ".,:/":
            box = d.textbbox((cx, y * PX), ch, font=f)
            d.text((cx, y * PX), ch, font=f, fill=POINT)
            points.append({"char": ch, "box": [round(v / PX, 2) for v in box]})
        else:
            d.text((cx, y * PX), ch, font=f, fill=INK)
        cx += f.getlength(ch)


d.text(at(150, 40), "Commercial register of canton Testland", font=title, fill=FAINT)
# 页眉：三栏，浅灰的标签、深灰的值；右栏是转移登记
rule(40, 70, 555, 70)
rule(40, 128, 555, 128)
for x in (40, 230, 400, 555):
    rule(x, 70, x, 128)
for x, name, value in ((46, "Identification number", "CHE-000.111.222 since 2011"), (236, "Legal status", "Limited company (Ltd)")):
    d.text(at(x, 76), name, font=label, fill=FAINT)
    d.text(at(x, 94), value, font=body, fill=INK)
text(406, 76, "Transfer CH-000.111.222-3")
text(406, 89, "from: CH-000.111.222-3/a")
text(406, 112, "to:")
# 表格：In | Del | Remarks || Ref | Date of entry
TOP, HEAD, BOTTOM = 146, 162, 536
rule(40, TOP, 555, TOP)
rule(40, HEAD, 555, HEAD)
rule(40, BOTTOM, 555, BOTTOM)
for x in (40, 60, 80, 392, 414, 555):
    rule(x, TOP, x, BOTTOM)
for x, name in ((44, "In"), (63, "Del"), (84, "Remarks"), (396, "Ref"), (418, "Date of entry")):
    d.text(at(x, 149), name, font=label, fill=FAINT)
PITCH = 12.5
entries = [
    ("1", ["Nordwind Holding Ltd, in Testville, limited company."]),
    ("3", ["The nominal value of the 2,316,015,102 registered shares",
           "is reduced from CHF 2.50 to CHF 2.02 and CHF 0.48 per",
           "share is repaid; public deed dated 22.07.2008."]),
    ("5", ["Registered office moved from Testville to Lakeside (canton)"]),
    ("7", ["In the course of the capital reduction of 30.04.2015 the",
           "shares are repaid at CHF 0.17 per share."]),
    ("9", ["Signature rights of the former directors are deleted."]),
]
y = 168
for number, lines in entries:
    d.text(at(56 - 4.6 * len(number), y), number, font=body, fill=INK)
    for k, line in enumerate(lines):
        text(84, y + k * PITCH, line)
    y += len(lines) * PITCH
dates = ["TR Journal 102 of 04 May 1990", "TR Journal 233 of 17 Sept 1991", "TR Journal 481 of 2 Feb 1994",
         "TR Journal 516 of 21 June 1996", "TR Journal 640 of 11 Nov 1999", "TR Journal 702 of 8 March 2001",
         "TR Journal 845 of 15 June 2004", "TR Journal 911 of 3 May 2006"]
for k, line in enumerate(dates):
    yy = 168 + k * PITCH
    number = str(k + 1)
    d.text(at(410 - 4.6 * len(number), yy), number, font=body, fill=INK)
    d.text(at(418, yy), line, font=body, fill=INK)
d.text(at(44, 556), "Testville, 1 December 2026", font=body, fill=INK)

# 拍照：轻微模糊、噪点、JPEG；灰度照片按 RGB 存（手机照片）
page = page.filter(ImageFilter.GaussianBlur(0.7))
rng = np.random.default_rng(7)
a = np.asarray(page).astype(np.float32) + rng.normal(0, 3, (PH, PW))
rgb = np.clip(np.stack([a + 2, a, a - 3], axis=-1), 0, 255).astype(np.uint8)
jpeg = io.BytesIO()
Image.fromarray(rgb, "RGB").save(jpeg, "JPEG", quality=60)
jpeg.seek(0)

c = canvas.Canvas(out, pagesize=(PW, PH), pageCompression=1, invariant=1)
c.setCreator("doc-agent test fixture")
c.drawImage(ImageReader(jpeg), 0, 0, width=PW, height=PH)
c.showPage()
c.save()
with open(truth_path, "w", encoding="utf-8") as fh:
    json.dump({"to": [406, 112], "points": points}, fh, ensure_ascii=False, indent=1)
