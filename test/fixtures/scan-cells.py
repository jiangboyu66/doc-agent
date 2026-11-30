"""生成测试夹具 scan-cells.pdf：WIPO 检索报告那样的"文字替换式"扫描表单（一页），专门测格与格的分界。
整页黑白扫描图上只有格线和几处只在图里的墨迹，识别出的字画在图上面（文字层）。

易错点（pdf2word 1.2.3 之后的复核，2026-11-29）：
- 竖线只在宽过 12 pt 的空隙里找：竖线两边的字只隔 6、12 pt 时两格的字并成一个框（13 pt 才切开），框又按"原文字宽 + 6"
  伸过竖线；
- 横线两边的两行在同一处有同样宽的空隙（两边都对齐），它们分属上下两格，不是同一格里的一列；同一格里的两行这样对齐才是；
- 竖线的长度把线尾接缺口用的两个空白像素也算进去：13 pt 的竖笔量成 14 pt，过了门槛当成竖线；竖线的下端多出约 1 pt；
- 两段文字层的数字之间、只在图里的小数点（"12" ▪ "5"）：小点只接到取出来的词上，两边都是文字层的字时它没有着落，
  留在格线图里，导出的数是 "125"；
- 识别文字层里的上下标：化学式的下标 "H₂O"、幂 "10³"、脚注号要写成上下标；字号略小、基线略低的编号不是下标。
每一格的位置、文字都已知（见 test/run.ts），按格逐个比对文字和坐标。"""
import io
import sys

from PIL import Image, ImageDraw
from pypdf import PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, NameObject, NumberObject
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfgen import canvas

W, H = 595.0, 842.0
K = 150 / 72
PW, PH = round(W * K), round(H * K)
out = sys.argv[1] if len(sys.argv) > 1 else "scan-cells.pdf"
draft = io.BytesIO()
c = canvas.Canvas(draft, pagesize=(W, H), pageCompression=1, invariant=1)
c.setCreator("doc-agent test fixture")

im = Image.new("L", (PW, PH), 255)
dr = ImageDraw.Draw(im)
TEXT = []  # (x, 基线, 字号, 内容)


def word(x, y, s, size=9, font="Helvetica"):
    """识别出来的字（文字层）：x 左边，y 基线（PDF 点，自上而下）；返回右端"""
    TEXT.append((x, y, size, s, font))
    return x + pdfmetrics.stringWidth(s, font, size)


def ending(x1, y, s, size=9):
    """右端在 x1 的一段文字"""
    return word(x1 - pdfmetrics.stringWidth(s, "Helvetica", size), y, s, size)


def px(v):
    return round(v * K)


def hline(y, x0=50, x1=545):
    dr.rectangle([px(x0), px(y) - 1, px(x1), px(y) + 1], fill=0)


def vline(x, y0, y1):
    dr.rectangle([px(x) - 1, px(y0), px(x) + 1, px(y1)], fill=0)


# 线框：外框和整宽的横线（每一格的上下分界）
for y in (80, 130, 200, 230, 260, 310, 380, 430, 500, 760):
    hline(y)
vline(50, 80, 760)
vline(545, 80, 760)

# 第 1 格（80–130）：四格并排，竖线两边的字只隔 6、12、13 pt（字排到竖线前 3、6、6.5 pt）
for x in (200, 330, 460):
    vline(x, 80, 130)
ending(197, 100, "Cell one")
word(203, 100, "Cell two")
ending(324, 100, "ends here")
word(336, 100, "Cell three")
ending(453.5, 100, "ends")
word(466.5, 100, "Cell four")

# 第 2 格（130–200）：识别文字层的上下标。正例：H₂O 的 "2"、10³ 的 "3"、脚注号 "1"；反例：比标题小一点、
# 基线低 0.7 pt 的编号 "(51)"（著录项目的 INID 代码）
x = word(60, 145, "Water H")
x = word(x, 147.7, "2", 5.5)
word(x, 145, "O boils")
x = word(60, 160, "Rate 10")
x = word(x, 156.8, "3", 5.5)
word(x + 1, 160, "per hour")
x = word(60, 175, "See claim")
word(x + 0.5, 171.6, "1", 5.5)
x = word(60, 190, "(51)", 7.6)
word(x + 4, 189.3, "Int. Cl. H04N 5/232", 9)

# 第 3、4 格（200–230、230–260）：横线上下各一行，空隙同起同止——分属两格，不是一列
word(60, 220, "1111 2222")
word(160, 220, "5555 6666")
word(60, 250, "3333 4444")
word(160, 250, "7777 8888")

# 第 5 格（260–310）：同一格里的两行，空隙同起同止——是一列
word(60, 280, "1111 2222")
word(160, 280, "5555 6666")
word(60, 295, "3333 4444")
word(160, 295, "7777 8888")

# 第 6 格（310–380）：只在图里的竖笔。x=300 的长 13 pt（比竖线的门槛 14 pt 短）；x=400 的长 20 pt 是格里的短竖线
dr.rectangle([px(300) - 1, px(330), px(300) + 1, px(330) + 26], fill=0)
dr.rectangle([px(400) - 1, px(340), px(400) + 1, px(340) + 41], fill=0)
word(60, 345, "Strokes")

# 第 7 格（380–430）：两段文字层的数字之间、只在图里的小数点（2×2 像素，在基线上）；反例：在半高的点
x = word(60, 405, "Value 12")
dot = x + 0.6
dr.rectangle([px(dot), px(405) - 2, px(dot) + 1, px(405) - 1], fill=0)
word(dot + 1.6, 405, "5 mm")
x = word(300, 405, "Ratio 34")
dot = x + 0.6
dr.rectangle([px(dot), px(405 - 3.2) - 1, px(dot) + 1, px(405 - 3.2)], fill=0)
word(dot + 1.6, 405, "6 to 1")
# 点两边是两段文字（字体不同，文字层里是两项）："Depth 7" ▪ "25 m"
x = word(60, 420, "Depth 7")
dot = x + 0.6
dr.rectangle([px(dot), px(420) - 2, px(dot) + 1, px(420) - 1], fill=0)
word(dot + 1.6, 420, "25 m", 9, "Times-Roman")

buf = io.BytesIO()
im.save(buf, "PNG")
buf.seek(0)
c.drawImage(ImageReader(buf), 0, 0, W, H)
for x, y, size, s, font in TEXT:
    c.setFont(font, size)
    c.drawString(x, H - y, s)
c.showPage()
c.save()

# reportlab 只会写 8 位灰度图；真正的扫描件是 1 位黑白图
writer = PdfWriter(clone_from=PdfReader(io.BytesIO(draft.getvalue())))
for pg in writer.pages:
    images = pg["/Resources"]["/XObject"]
    for name in list(images):
        old = images[name].get_object()
        if old.get("/Subtype") != "/Image":
            continue
        w, h = int(old["/Width"]), int(old["/Height"])
        bits = Image.frombytes("L", (w, h), old.get_data()).point(lambda v: 255 if v >= 128 else 0).convert("1")
        new = DecodedStreamObject()
        new.set_data(bits.tobytes())
        for key, value in (("/Type", NameObject("/XObject")), ("/Subtype", NameObject("/Image")), ("/Width", NumberObject(w)), ("/Height", NumberObject(h)),
                           ("/ColorSpace", NameObject("/DeviceGray")), ("/BitsPerComponent", NumberObject(1))):
            new[NameObject(key)] = value
        images[NameObject(name)] = writer._add_object(new.flate_encode())
with open(out, "wb") as f:
    writer.write(f)
