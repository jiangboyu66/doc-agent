"""生成测试夹具 scan-form-columns.pdf：WIPO 检索报告那样的"文字替换式"扫描表单（一页，内容为虚构）。
整页黑白扫描图上只剩格线、类别栏的字母和识别漏掉的字；识别出的字画在图上面，按词逐个摆放。

易错点（2026-12-10 会话 f0c400b3，WO2017038541A1 两页检索报告）：
- C 栏三篇对比文献的类别 "A" 文字层都没有，各自独占类别栏的一格，同一行的文献名在竖线右边一格：原来照旧留在格线图里，
  译文的 C 栏看不到第 2、3 篇对比文献的类别；
- 电话号码的数字间距大，文字层只认出了前半段 "0 3 — 3 5 8"，后面的 "1—1" 挨着它取了出来，"1 0 1" 每个数字自成一个词、
  离文字层远，照旧留在格线图里：译文成了 "03-3581-1" 加上散落的 "101"。分机号 "3 5 8" 后面的 "1" 挨着文字，取了出来。
应当：同一栏里上下对齐、独占一格的单个字形（两个以上）取出来；挨着取出的词（同一行、相隔不超过一个字号）的字形接进这个词，
"1—1101" 取成一个。只有一个的独占一格的字形（右边一栏孤零零的 "X"）照旧留在图里。"""
import io
import sys

from PIL import Image, ImageDraw, ImageFont
from pypdf import PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, NameObject, NumberObject
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfgen import canvas

W, H = 595.0, 842.0
K = 150 / 72
PW, PH = round(W * K), round(H * K)
SANS = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
out = sys.argv[1] if len(sys.argv) > 1 else "scan-form-columns.pdf"
draft = io.BytesIO()
c = canvas.Canvas(draft, pagesize=(W, H), pageCompression=1, invariant=1)
c.setCreator("doc-agent test fixture")

im = Image.new("L", (PW, PH), 255)
dr = ImageDraw.Draw(im)
TEXT = []  # (x, 基线, 字号, 内容)


def ink(x, y, s, size):
    """只在扫描图里的字：x 左边，y 基线（PDF 点，自上而下）；返回右端"""
    font = ImageFont.truetype(SANS, round(size * K))
    dr.text((x * K, y * K), s, fill=0, font=font, anchor="ls")
    return x + font.getlength(s) / K


def word(x, y, s, size=9):
    """识别出来的字（文字层）；返回右端"""
    TEXT.append((x, y, size, s))
    return x + pdfmetrics.stringWidth(s, "Helvetica", size)


def hline(y, x0=50, x1=545):
    dr.line([x0 * K, y * K, x1 * K, y * K], fill=0, width=3)


def vline(x, y0, y1):
    dr.line([x * K, y0 * K, x * K, y1 * K], fill=0, width=3)


# 线框（占页面高的一半以上，这样才是表单页）
for y in (80, 110, 140, 330, 380, 430, 760):
    hline(y)
vline(50, 80, 760)
vline(545, 80, 760)
vline(100, 110, 330)  # 类别栏
vline(470, 110, 330)  # 相关的权利要求栏
vline(300, 330, 430)
vline(460, 330, 380)  # 右边一栏：孤零零的 "X"

word(60, 99, "C. DOCUMENTS CONSIDERED TO BE RELEVANT", 9)
word(110, 129, "Citation of document, with indication, where appropriate", 8)
word(480, 129, "Claim No.", 8)

# C 栏三篇对比文献：类别 "A" 只在图里，文献名、相关的权利要求在文字层
rows = (
    (165, ("JP", "2006-115298", "A", "(Nippon", "Hoso", "Kyokai),"), ("27", "April", "2006", "(27.04.2006),")),
    (225, ("JP", "2014-239384", "A", "(Yahoo", "Japan", "Corp.),"), ("18", "December", "2014", "(18.12.2014),")),
    (285, ("JP", "2003-244728", "A", "(Mitsubishi", "Heavy", "Industries,", "Ltd.),"), ("29", "August", "2003", "(29.08.2003),")),
)
for y, first, second in rows:
    ink(68, y, "A", 9)
    x = 110
    for s in first:
        x = word(x, y, s) + 4
    x = 110
    for s in second:
        x = word(x, y + 12, s) + 4
    word(482, y, "1-17")

# 右边一栏只有一个、独占一格的 "X"：留在图里
word(60, 360, "Further documents are listed in the continuation of Box C.", 8)
ink(500, 360, "X", 9)

# 电话号码：数字间距大，文字层只有 "0 3 — 3 5 8" 和 "Ext. 3 5 8"
word(60, 410, "Telephone No.", 9)
x = 130
for s in ("0", "3", "—", "3", "5", "8"):
    x = word(x, 410, s) + 4
x = ink(x + 1.5, 410, "1—1", 9)
for s in ("1", "0", "1"):
    x = ink(x + 5.5, 410, s, 9)
x += 13
for s in ("Ext.", "3", "5", "8"):
    x = word(x, 410, s) + 4
ink(x + 0.5, 410, "1", 9)

buf = io.BytesIO()
im.save(buf, "PNG")
buf.seek(0)
c.drawImage(ImageReader(buf), 0, 0, W, H)
for x, y, size, s in TEXT:
    c.setFont("Helvetica", size)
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
