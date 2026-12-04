"""生成测试夹具 colour-signature.pdf：彩色扫描的签署页（虚构内容），A4 两页。
  第 1 页：普通文字页（PDF 里有文字层），一段协议正文。
  第 2 页：没有文字层的彩色扫描签署页（一张铺满页面的 RGB JPEG，150 dpi）：淡紫色的纸，黑色印刷的
          “IN WITNESS WHEREOF …”两行（首行缩进）、右半页三个签署栏（公司名、By:、Name:、Title:），第二、三栏的公司名上
          压着红色的圆形印章（外圈、五角星、外圈里一圈红字），每栏一个蓝黑色的手写签名，页底居中的斜体
          “[signature page to Subscription Agreement]”；整页歪着扫了 1.2°（字行往右上斜）。
易错点（2026-12-03 Series B 认购协议第 33、34 页）：
  - 引擎只拆单通道的扫描图，彩色的整页图保留成一张、标成 unknown，调用方识别后整页换成段落，签名、印章只剩
    “〔手写签名：无法辨认〕”；
  - 歪了 1.2°，“IN WITNESS WHEREOF …”首行的左右两半连不成一行，拆成两块；
  - 底图按灰度抹字时红色印章也算墨迹，压在印章上的公司名连着印章一起抹掉或一起留下。
标准答案：分块模式下第 2 页按原位置分块（scanPages.blocks 含 2，不在 unknown 里），转正约 1.2°；“IN WITNESS WHEREOF”两行
        是一块；底图是彩色的，印章的红、签名的蓝留着，印刷的黑字抹掉；逐行一致模式下照旧整页保留（unknown 含 2）。
用法：python colour-signature.py [输出路径]（需要 Pillow 与 reportlab；字体用 DejaVu Serif）"""
import io
import math
import sys

from PIL import Image, ImageDraw, ImageFont
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

W, H = 595.0, 842.0
DPI = 150
PX = DPI / 72.0
out = sys.argv[1] if len(sys.argv) > 1 else "colour-signature.pdf"
SERIF = "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"
BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf"
ITALIC = "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Italic.ttf"
PAPER, INK, RED, PEN = (246, 234, 255), (24, 24, 30), (226, 52, 60), (30, 36, 110)


def font(path: str, size_pt: float) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(path, int(round(size_pt * PX)))


at = lambda x, y: (int(round(x * PX)), int(round(y * PX)))
pw, ph = int(W * PX), int(H * PX)
page = Image.new("RGB", (pw, ph), PAPER)
d = ImageDraw.Draw(page)
reg, bold = font(SERIF, 11), font(BOLD, 11)
d.text(at(108, 70), "IN WITNESS WHEREOF,", font=bold, fill=INK)
d.text(at(258, 70), "each of the Parties hereto has duly executed this Agreement", font=reg, fill=INK)
d.text(at(72, 84), "as of the day and year first above written.", font=reg, fill=INK)
blocks = [(120, "NIT EDUCATION GROUP LIMITED", None), (300, "AOZHAN EDUCATION SERVICES LTD.", "AOZHAN EDUCATION SERVICES"),
          (480, "SHANGHAI AOZHAN INVESTMENT CO., LTD.", "SHANGHAI AOZHAN INVESTMENT")]
seals = []
for y, name, seal in blocks:
    d.text(at(290, y), name, font=bold, fill=INK)
    d.text(at(290, y + 50), "By:", font=reg, fill=INK)
    d.line([at(312, y + 62), at(470, y + 62)], fill=INK, width=2)
    d.text(at(312, y + 66), "Name:", font=reg, fill=INK)
    d.text(at(312, y + 80), "Title:", font=reg, fill=INK)
    if seal:
        seals.append((370, y + 30, seal))
d.text(at(190, 740), "[signature page to Subscription Agreement]", font=font(ITALIC, 10), fill=INK)
# 印章：外圈、五角星、外圈里一圈字（红色，压在公司名和签署栏上）
for cx, cy, rim in seals:
    r = 58
    d.ellipse([at(cx - r, cy - r), at(cx + r, cy + r)], outline=RED, width=int(3 * PX))
    star = [at(cx + 16 * math.cos(math.pi / 2 + k * 4 * math.pi / 5), cy - 16 * math.sin(math.pi / 2 + k * 4 * math.pi / 5)) for k in range(5)]
    d.polygon(star, fill=RED)
    small = font(BOLD, 8)
    for k, ch in enumerate(rim):
        a = math.pi * (1.05 - 1.1 * k / max(1, len(rim) - 1))
        x, y = cx + (r - 11) * math.cos(a), cy - (r - 11) * math.sin(a)
        d.text(at(x - 3, y - 4), ch, font=small, fill=RED)
# 签名：蓝黑色的笔画，从签名线上方划过
for y, _, _ in blocks:
    pts = [(330, y + 58), (350, y + 40), (360, y + 60), (378, y + 38), (392, y + 58), (420, y + 46), (455, y + 50)]
    d.line([at(px, py) for px, py in pts], fill=PEN, width=3)
# 歪着扫：整页转 1.2°（字行往右上斜），转出去的角填纸色
page = page.rotate(1.2, resample=Image.BICUBIC, fillcolor=PAPER)
jpeg = io.BytesIO()
page.save(jpeg, "JPEG", quality=85)
jpeg.seek(0)

c = canvas.Canvas(out, pagesize=(W, H), pageCompression=1, invariant=1)
c.setCreator("doc-agent test fixture")
c.setFont("Times-Roman", 11)
for k, line in enumerate(["14.10. Transfer; Assignment: The Company shall not assign this Agreement or any of its",
                          "rights or duties hereunder to any Person without the prior written consent of the Investors.",
                          "[SIGNATURE PAGES FOLLOW]"]):
    c.drawString(72, H - 90 - 14 * k, line)
c.showPage()
c.drawImage(ImageReader(jpeg), 0, 0, width=W, height=H)
c.showPage()
c.save()
