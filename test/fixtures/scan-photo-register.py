"""生成测试夹具 scan-photo-register.pdf：用手机拍的一页商业登记摘录（虚构内容），存成没有分辨率的照片。
  一页，没有文字层：一张 RGB JPEG（1980×2777 像素），按每英寸 72 像素放进 PDF，页面成了 27.5×38.6 英寸（按纸面是 A4、
  约 240 dpi）。纸色约 242、带噪点；页眉、表头的标签是细体字，拍糊后笔画只有 150–180 的浅灰（在灰度 128 处断成碎点），
  正文是深灰字；
  上面是标题“Commercial register of canton Testland”和三栏页眉（Identification number / Legal status / Entry）；
  下面一张表：左边“In”栏是每条记录的编号，“Del”栏空着，“Remarks”栏是记录（一到三行），右边“Ref”栏是编号、“Date of
  entry”栏是一行一条的登记日期；各栏之间隔着竖线，各条记录之间没有横线。
易错点（2026-12-09 会话 60464e6d，ABB 登记摘录）：
  - 页面按 72 dpi 算有 27.5 英寸宽，标题的字有四十多磅高，长宽超过 30 pt 的连通块算图形，标题留在底图上；
  - 浅灰的笔画在灰度 128 处断成碎点，碎点当噪点丢掉，表头标签不进块；
  - 表格里没有横线、也没有空行隔开各条记录，备注一栏的几条并成一块，日期一栏的各行并成一块，译文对不上左边的编号。
标准答案：分块模式下整页等比缩到 A4（rescaled.paper 为 "A4"）；浅笔画加深后拆块（faintInk 有值）；不算表单；标题一行是一块；
        页眉的三个浅灰标签各在块里；备注一栏每条记录一块（块的首行与编号同一基线，行数与记录的行数相同）；日期一栏每行一块。
用法：python scan-photo-register.py [输出路径]（需要 Pillow、numpy 与 reportlab；字体用 DejaVu Sans）"""
import io
import sys

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

PW, PH = 1980, 2777
A4W = 595.28
PX = PW / A4W  # 每 pt（按 A4 纸面）的像素
out = sys.argv[1] if len(sys.argv) > 1 else "scan-photo-register.pdf"
SANS = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
LIGHT = "/usr/share/fonts/truetype/dejavu/DejaVuSans-ExtraLight.ttf"
PAPER, FAINT, INK, RULE = 242, 105, 70, 95


def font(path: str, size_pt: float) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(path, int(round(size_pt * PX)))


at = lambda x, y: (int(round(x * PX)), int(round(y * PX)))
page = Image.new("L", (PW, PH), PAPER)
d = ImageDraw.Draw(page)
label, body, title = font(LIGHT, 8), font(SANS, 8.5), font(LIGHT, 14)


def rule(x0: float, y0: float, x1: float, y1: float) -> None:
    d.line([at(x0, y0), at(x1, y1)], fill=RULE, width=3)


d.text(at(150, 40), "Commercial register of canton Testland", font=title, fill=FAINT)
# 页眉：三栏，浅灰的标签、深灰的值
rule(40, 70, 555, 70)
rule(40, 112, 555, 112)
for x in (40, 230, 400, 555):
    rule(x, 70, x, 112)
for x, name, value in ((46, "Identification number", "CHE-000.111.222 since 2011"), (236, "Legal status", "Limited company (Ltd)"),
                       (406, "Entry", "12.03.1988 in Testville")):
    d.text(at(x, 76), name, font=label, fill=FAINT)
    d.text(at(x, 94), value, font=body, fill=INK)
# 表格：In | Del | Remarks || Ref | Date of entry
TOP, HEAD, BOTTOM = 130, 146, 520
rule(40, TOP, 555, TOP)
rule(40, HEAD, 555, HEAD)
rule(40, BOTTOM, 555, BOTTOM)
for x in (40, 60, 80, 392, 414, 555):
    rule(x, TOP, x, BOTTOM)
for x, name in ((44, "In"), (63, "Del"), (84, "Remarks"), (396, "Ref"), (418, "Date of entry")):
    d.text(at(x, 133), name, font=label, fill=FAINT)
PITCH = 12.5
entries = [
    ("1", ["Nordwind Holding Ltd, in Testville, limited company."]),
    ("3", ["The share capital of CHF 1 000 000 is increased by a",
           "resolution of the general meeting to CHF 2 500 000."]),
    ("5", ["Registered office moved from Testville to Lakeside (canton)"]),
    ("7", ["The articles of association were amended on 14 May",
           "1996; the purpose of the company now includes the",
           "holding of participations in other companies."]),
    ("9", ["Signature rights of the former directors are deleted."]),
    ("12", ["The company is merged into the parent company by",
            "public deed of 3 June 2004."]),
]
y = 152
for number, lines in entries:
    d.text(at(56 - 4.6 * len(number), y), number, font=body, fill=INK)
    for k, line in enumerate(lines):
        d.text(at(84, y + k * PITCH), line, font=body, fill=INK)
    y += len(lines) * PITCH
dates = ["TR Journal 102 of 04.05.1990", "TR Journal 233 of 17.09.1991", "TR Journal 481 of 02.02.1994",
         "TR Journal 516 of 21.06.1996", "TR Journal 640 of 11.11.1999", "TR Journal 702 of 08.03.2001",
         "TR Journal 845 of 15.06.2004"]
for k, line in enumerate(dates):
    yy = 152 + k * PITCH
    number = str(k + 1)
    d.text(at(410 - 4.6 * len(number), yy), number, font=body, fill=INK)
    d.text(at(418, yy), line, font=body, fill=INK)
d.text(at(44, 540), "Testville, 1 December 2026", font=body, fill=INK)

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
