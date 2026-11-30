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
应当：漏掉的单个字取出来放回原句；同一格里的字一个框、词间普通空格；格与格之间（竖线、留在图里的字形）才切开。

再测（pdf2word 1.2.2 之后，同一份检索报告，2026-11-29）：
- 日期格 "27 September 2016 (27.09.16)" 里 "September" 与 "2016" 之间被排开 34 pt，下一格（中间隔着横线）
  "Japan Patent Office" 的词距右端正好也在 "2016" 的起点：拿下一格的字作"成列"的证据，日期被切成两个框分别翻译；
- 成列的资料按 JPO 的排法把词排得很开（一般词距 18–24 pt），列间距只比它宽三四成："1922-1996 ⇥ Jitsuyo ..."、
  "Kokai Jitsuyo Shinan Koho ⇥ 1971-2016" 没切开，四列并成一两个框；
- 两栏的类别说明（左栏 "A" "E" "L" "P"、右栏 "T" "X" "Y" "&"）左栏的字排到了栏边，与右栏只隔两个字宽：
  左右两栏的两条说明并进一个框。
应当：成列的证据只在同一格里找（横线是格的上下分界）；两边都对齐的列间距、与已切开的列间距同一处起的空隙都切开；
同一格里上下接连几行都空着的栏间空白，每行在这里都切开。

审查（pdf2word 1.2.3 之后，2026-11-29）：
- 末列的年份 "1996-2016" / "1994-2016" 跟在文献名称后面，没有在原位独立成框；
- 线框里的横线扫斜一点（0.5°）就测不出来。
应当：成列的数据（同一位置、同样格式的年份）前后都是栏界，资料每行四框；日期格下面那条横线画斜 0.5°，仍测得出。

标准答案写在 scan-form.truth.json：文字层的每个词、只在图里的字、画进图里的每条线、每个文本框（基线、左端、框里的字、放回的
字形数），以及 PDF 的 sha256。测试按它逐框核对，不拿转换结果当答案。"""
import hashlib
import io
import json
import os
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
RULES = []  # 画进格线图的线：{"dir": "h"/"v", "x0", "y0", "x1", "y1"}（PDF 点，自上而下）
INK = []  # 只在扫描图里的字：(x, 基线, 字号, 内容)
EXPECT = []  # 标准答案：每个文本框 (基线, 左端 x, 框里的字, 框里放回的字形数)


def ink(x, y, s, size):
    """只在扫描图里的字：x 左边，y 基线（PDF 点，自上而下）"""
    INK.append((x, y, size, s))
    dr.text((x * K, y * K), s, fill=0, font=ImageFont.truetype(SANS, round(size * K)), anchor="ls")
    return x + pdfmetrics.stringWidth(s, "Helvetica", size)


def word(x, y, s, size=9):
    """识别出来的字（文字层）"""
    TEXT.append((x, y, size, s))
    return x + pdfmetrics.stringWidth(s, "Helvetica", size)


def hline(y, x0=50, x1=545, dy=0.0):
    RULES.append({"dir": "h", "x0": x0, "y0": y, "x1": x1, "y1": round(y + dy, 2)})
    dr.line([x0 * K, y * K, x1 * K, (y + dy) * K], fill=0, width=3)


def vline(x, y0, y1):
    RULES.append({"dir": "v", "x0": x, "y0": y0, "x1": x, "y1": y1})
    dr.line([x * K, y0 * K, x * K, y1 * K], fill=0, width=3)


def expect(y, x, text, glyphs=0):
    """标准答案的一个文本框：基线 y、左端 x、框里的字（不含放回的字形）、放回的字形数"""
    EXPECT.append({"baseline": y, "x": round(x, 2), "text": text, "glyphs": glyphs})


# 线框（占页面高的一半，这样才是表单页）：外框、横线；第 1 行右边一个小框（国际申请号），第 2–3 行右边一栏（相关的权利要求）
for y in (80, 110, 250, 390, 430, 500, 620, 760):
    hline(y)
# 日期格与地址格之间的横线扫斜了 0.5°（右端低 4.3 pt）：仍是一条横线
hline(560, dy=(545 - 50) * 0.0087268677)
vline(50, 80, 760)
vline(545, 80, 760)
vline(380, 80, 110)
vline(450, 110, 390)
vline(300, 500, 620)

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
# 第 5 行：成列的资料，按原件的位置逐词摆放（JPO 把词排得很开，一般词距 18–24 pt；列间距 29–32 pt，只比它宽三四成）。
# 两行的年份一样宽、右边一列左对齐：年份后的空隙两边都对齐；第二行 "Koho" 与年份之间的空隙与第一行的列间距同一处止
word(60, 445, "Documentation searched other than minimum documentation", 7)
DOCS = ((457, ((68.2, "Jitsuyo"), (114.2, "Shinan"), (154.3, "Koho"), (234.5, "1922-1996"), (299.5, "Jitsuyo"), (345.6, "Shinan"), (385.4, "Toroku"), (426.0, "Koho"), (464.9, "1996-2016"))),
                 (469, ((67.9, "Kokai"), (102.7, "Jitsuyo"), (148.8, "Shinan"), (188.9, "Koho"), (234.5, "1971-2016"), (299.0, "Toroku"), (339.8, "Jitsuyo"), (385.9, "Shinan"), (426.0, "Koho"), (464.9, "1994-2016"))))
for y, words in DOCS:
    for x, s in words:
        word(x, y, s, 7)

# 第 6 行：日期格（右边隔着竖线是另一格）。"September" 与 "2016" 之间排开 34 pt，"2016"、"27.09.16" 的 "6" 只在图里
word(60, 515, "Date of the actual completion of the international search", 7)
x = word(60, 530, "2 7", 7) + 4
x = word(x, 530, "September", 7) + 34
year = x
x = word(x, 530, "2 0 1", 7) + 0.6
x = ink(x, 530, "6", 7) + 0.6
x = word(x, 530, "( 2 7 .09.1", 7) + 0.6
x = ink(x, 530, "6", 7) + 0.6
word(x, 530, ")", 7)
# 第 7 行（隔着横线）：地址格。"Japan Patent Office" 的词距排开，"Office" 的起点与上一格 "2016" 的起点只差 0.5 pt
word(60, 575, "Name and mailing address of the ISA/", 7)
word(310, 575, "Authorized officer", 7)
x = word(68, 590, "Japan", 7) + 20
word(x, 590, "Patent", 7)
word(year + 0.5, 590, "Office", 7)
word(68, 602, "3-4-3, Kasumigaseki, Chiyoda-ku, Tokyo", 7)


def spread(x0, x1, y, s, size=7):
    """把一句话的词均匀排开，首词从 x0 起、末词到 x1 止（两端对齐排开的一行）"""
    ws = s.split()
    total = sum(pdfmetrics.stringWidth(t, "Helvetica", size) for t in ws)
    gap = (x1 - x0 - total) / (len(ws) - 1)
    x = x0
    for t in ws:
        x = word(x, y, t, size) + gap


# 第 8 行：两栏的类别说明。右栏的条目从 308 起（标号 "T" "X" "Y" "&"），续行从 331 起；左栏的字有三行排到了 294，
# 与右栏的条目只隔 14 pt（两个字宽）
legend = (
    ('"A" document defining the general state of the art which', '"T" later document published after the international'),
    ("is not considered to be of particular relevance", "filing date and not in conflict with the application"),
    ('"E" earlier application or patent but published on or', "but cited to understand the principle or theory"),
    ("after the international filing date", '"X" document of particular relevance; the claimed'),
    ('"L" document which may throw doubts on priority claim(s)', "invention cannot be considered novel"),
    ("or which is cited to establish the publication date of", '"Y" document of particular relevance; the claimed'),
    ("another citation or other special reason", "invention cannot be considered to involve an"),
    ('"P" document published prior to the international filing', '"&" document member of the same patent family'),
    ("date but later than the priority date claimed", "inventive step when combined"),
)
for i, (left, right) in enumerate(legend):
    y = 635 + 13 * i
    if right.startswith('"'):
        word(308, y, right, 7)
    else:
        word(331, y, right, 7)
    if i in (0, 5, 7):
        spread(60, 294, y, left)
    elif i in (2, 4):
        spread(60, 297, y, left)
    else:
        word(60, y, left, 7)

# 标准答案（按版面本来的格算，不看转换结果）：同一格里的字一个框；格与格之间（竖线、复选框、成列资料的列、两栏说明的栏）才分框；
# 只在图里的数字、逗号放回所在的框（类别栏的 "A"、复选框留在格线图里，不成框）
expect(99, 60, "INTERNATIONAL SEARCH REPORT")
expect(99, 390, "International application No.")
expect(134, 60, "JP 2003-244728 A (Mit subi shi Heavy Industries, Ltd.),")
expect(134, 470, "1-17")
expect(160, 60, "paragraphs [0023] to [0032]")
expect(274, 60, "Date of mailing: 2 0 1 ( 0 . 1 0 . 1 )", 3)
expect(330, 60, "JP 2014-239384 A (Yahoo Japan Corp.)", 1)
expect(350, 60, "paragraphs [0011] to [0025], 2003. 08. 29", 1)
expect(368, 60, "paragraphs")
expect(368, 300, "[0011] to [0025]")
expect(382, 60, "* Special categories of cited documents:")
expect(412, 78, "Further documents are listed in the continuation of Box C.")
expect(412, 300, "[")
expect(412, 318, "See patent family annex.")
expect(445, 60, "Documentation searched other than minimum documentation")
# 成列的资料：四列（文献名称、年份、文献名称、年份），按列起点分
for y, words in DOCS:
    cols = {}
    for x, t in words:
        cols.setdefault(sum(x >= b for b in (230, 290, 460)), []).append((x, t))
    for col in sorted(cols):
        expect(y, cols[col][0][0], " ".join(t for _, t in cols[col]))
expect(515, 60, "Date of the actual completion of the international search")
expect(530, 60, "2 7 September 2 0 1 ( 2 7 .09.1 )", 2)
expect(575, 60, "Name and mailing address of the ISA/")
expect(575, 310, "Authorized officer")
expect(590, 68, "Japan Patent Office")
expect(602, 68, "3-4-3, Kasumigaseki, Chiyoda-ku, Tokyo")
# 两栏的类别说明：每行左右两框，右栏的条目从 308 起、续行从 331 起
for i, (left, right) in enumerate(legend):
    expect(635 + 13 * i, 60, left)
    expect(635 + 13 * i, 308 if right.startswith('"') else 331, right)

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
pdf = io.BytesIO()
writer.write(pdf)
with open(out, "wb") as f:
    f.write(pdf.getvalue())
# 标准答案与 PDF 一起写出；sha256 把两者绑在一起（改了脚本，两样都要重新生成）
truth = {"pdf": os.path.basename(out), "sha256": hashlib.sha256(pdf.getvalue()).hexdigest(), "page": [W, H],
         "text": [{"x": round(x, 2), "baseline": y, "size": size, "text": t} for x, y, size, t in TEXT],
         "ink": [{"x": round(x, 2), "baseline": y, "size": size, "text": t} for x, y, size, t in INK],
         "rules": RULES, "boxes": EXPECT}
with open(os.path.splitext(out)[0] + ".truth.json", "w", encoding="utf-8") as f:
    json.dump(truth, f, ensure_ascii=False, indent=0)
    f.write("\n")
