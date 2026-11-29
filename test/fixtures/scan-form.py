"""生成测试夹具 scan-form.pdf：WIPO 检索报告那样的"文字替换式"扫描表单（一页）。
整页黑白扫描图上只剩格线、复选框、类别栏的字母和识别漏掉的字；识别出的字画在图上面，按词逐个摆放、词距被拉开。

易错点（WO2017038541A1 检索报告，2026-11-29）：
- 文字层漏掉了号码、日期里的单个数字（"2016" 的 "6"、"04.10.16" 的 "4"），它们只在扫描图里。只取两个字以上的词时，
  单个的字留在格线图里：翻译后文字换了位置，它成了压在译文上的叠影，号码、日期也少了这个字；
- 同一格里被拉开的一句话（"(Mit subi shi   Heavy   Industries"）按 3 个字宽切成几个文本框、框里的空隙写成制表符：
  一句话被拆开分别翻译，框里的制表符跳到默认制表位，显示编辑标记时满是箭头；
- 复选框一半是识别出的 "["、一半留在图里：后面的文字并进前面的框往左移，图里的半个框压在字上；
- 文字层漏掉的逗号（"Corp.)▣"、"29▣"）留在图里：同一格的字合成一个框、词距收紧后，它孤零零地留在格的右边，前面的词
  在它那里又被切成另一个框，日期断成两个框；
- 框里开头是 "[0011]"、"*" 的一段按悬挂编号加了制表符，框里没有制表位，制表符跳到默认制表位。
应当：漏掉的单个字取出来放回原句；同一格里的字一个框、词间普通空格；格与格之间（竖线、留在图里的字形）才切开。"""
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
out = sys.argv[1] if len(sys.argv) > 1 else "scan-form.pdf"
draft = io.BytesIO()
c = canvas.Canvas(draft, pagesize=(W, H), pageCompression=1, invariant=1)
c.setCreator("doc-agent test fixture")

im = Image.new("L", (PW, PH), 255)
dr = ImageDraw.Draw(im)
TEXT = []  # (x, 基线, 字号, 内容)


def ink(x, y, s, size):
    """只在扫描图里的字：x 左边，y 基线（PDF 点，自上而下）"""
    dr.text((x * K, y * K), s, fill=0, font=ImageFont.truetype(SANS, round(size * K)), anchor="ls")
    return x + pdfmetrics.stringWidth(s, "Helvetica", size)


def word(x, y, s, size=9):
    """识别出来的字（文字层）"""
    TEXT.append((x, y, size, s))
    return x + pdfmetrics.stringWidth(s, "Helvetica", size)


def hline(y, x0=50, x1=545):
    dr.line([x0 * K, y * K, x1 * K, y * K], fill=0, width=3)


def vline(x, y0, y1):
    dr.line([x * K, y0 * K, x * K, y1 * K], fill=0, width=3)


# 线框（占页面高的一半，这样才是表单页）：外框、横线；第 1 行右边一个小框（国际申请号），第 2–3 行右边一栏（相关的权利要求）
for y in (80, 110, 250, 390, 430, 500):
    hline(y)
vline(50, 80, 500)
vline(545, 80, 500)
vline(380, 80, 110)
vline(450, 110, 390)

# 第 1 行：左格标题、右格"International application No."
word(60, 99, "INTERNATIONAL", 10)
word(160, 99, "SEARCH REPORT", 10)
word(390, 99, "International application No.", 8)

# 第 2 行：一条引用文献，OCR 把词排开（词距 15–40 pt）；右栏 "1-17"
x = 60
for s, gap in (("JP", 6), ("2003-244728", 8), ("A", 14), ("(Mit", 9), ("subi", 9), ("shi", 34), ("Heavy", 30), ("Industries,", 22), ("Ltd.),", 0)):
    x = word(x, 134, s) + gap
word(470, 134, "1-17")
word(60, 160, "paragraphs [0023] to [0032]")

# 第 3 行：日期，文字层漏掉了三个数字，它们只在图里；右栏只有图里的类别字母 "A"（不挨着任何文字，留在图里）
x = word(60, 274, "Date of mailing:") + 20
x = word(x, 274, "2 0 1") + 0.8
x = ink(x, 274, "6", 9) + 6
x = word(x, 274, "( 0") + 0.8
x = ink(x, 274, "4", 9) + 0.8
x = word(x, 274, ". 1 0 . 1") + 0.8
x = ink(x, 274, "6", 9) + 0.8
word(x, 274, ")")
ink(490, 274, "A", 11)

# 第 3 行下面两行：逗号只在图里，一个跟在排开的词后面，一个跟在日期的日后面
x = 60
for s, gap in (("JP", 6), ("2014-239384", 8), ("A", 14), ("(Yahoo", 30), ("Japan", 30), ("Corp.)", 0)):
    x = word(x, 330, s) + gap
ink(x + 0.4, 330, ",", 9)
x = word(60, 350, "paragraphs [0011] to [0025], 2003.") + 18
x = word(x, 350, "08.") + 18
x = word(x, 350, "29")
ink(x + 0.4, 350, ",", 9)
# 格里以编号、符号开头的一段："[0011]"、"*" 后面的大空隙不按悬挂编号写成制表符
word(60, 368, "paragraphs")
x = word(300, 368, "[0011]") + 14
word(x, 368, "to [0025]")
x = word(60, 382, "*", 8) + 14
word(x, 382, "Special categories of cited documents:", 8)

# 第 4 行：两个复选框。左边的整个在图里；右边的一半识别成 "["，一半留在图里
dr.rectangle([60 * K, 403 * K, 70 * K, 413 * K], outline=0, width=2)
word(78, 412, "Further documents are listed in the continuation of Box C.", 8)
word(300, 412, "[", 9)
dr.line([303 * K, 413 * K, 312 * K, 413 * K], fill=0, width=2)
dr.line([312 * K, 403 * K, 312 * K, 413 * K], fill=0, width=2)
word(318, 412, "See patent family annex.", 8)
# 第 5 行：成列的资料（两行的空隙上下对齐），列与列之间不并
for y, cols in ((455, ("Jitsuyo Shinan Koho", "1922-1996", "Toroku Koho", "1996-2016")), (467, ("Kokai Jitsuyo Shinan Koho", "1971-2016", "Toroku Jitsuyo Koho", "1994-2016"))):
    for x, s in zip((70, 230, 320, 470), cols):
        word(x, y, s, 8)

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
