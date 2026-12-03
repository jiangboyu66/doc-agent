"""生成测试夹具 layered-signature.pdf：分层压缩（MRC）的扫描签署页（虚构内容），US Letter 两页。
  第 1 页：普通文字页（Times-Roman，PDF 里有文字层），几段协议正文。
  第 2 页：没有文字层的扫描签署页，像扫描仪的分层压缩那样分成几层：
          - 底层：一张铺满页面的 RGB 图（150 dpi），白底上只有蓝色的手写签名；
          - 文字层：四张 1 位图像蒙版（/ImageMask，JBIG2 编码，通用区域 MMR），按黑色画出
            “IN WITNESS WHEREOF …”两行、左边一方的签署栏（公司名、By:、Title:）、右边一方的签署栏、页底的“[Signature Page …]”。
易错点（2026-12-03 Project Panther APA 第 100、101 页）：
  - pdf.js 解出的 JBIG2 蒙版是 Uint8ClampedArray，引擎只认 Uint8Array，蒙版被当成纯色方块，整块涂黑；
  - 底图不是单通道、文字在蒙版里，这一页不算扫描页：底图整页保留，蒙版各自成图叠在上面，不拆块、不识别；
  - 字少的签署页（成行的字 3 行、短行 4 行）判成附图页。
标准答案：没有一张大半是黑色的图；第 2 页按扫描页分块（scanPages.blocks 含 2），文字块之外的签名留在底图上；
        第 1 页照常是正文段落。
用法：python layered-signature.py [输出路径]（需要 Pillow 与带 libtiff 的 TIFF group4 编码；字体用 DejaVu Serif）"""
import io
import struct
import sys
import zlib

from PIL import Image, ImageDraw, ImageFont, ImageOps

W, H = 612.0, 792.0
DPI = 150
PX = DPI / 72.0
out = sys.argv[1] if len(sys.argv) > 1 else "layered-signature.pdf"
FONT = "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"
BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf"


def font(path: str, size_pt: float) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(path, int(round(size_pt * PX)))


def g4(img: Image.Image) -> bytes:
    """1 位图（0 = 墨迹）的 CCITT G4 编码（JBIG2 的 MMR 通用区域用同样的编码，1 = 黑：先反相）。"""
    buf = io.BytesIO()
    ImageOps.invert(img.convert("L")).convert("1").save(buf, format="TIFF", compression="group4")
    data = buf.getvalue()
    tif = Image.open(io.BytesIO(data))
    offset, count = tif.tag_v2[273][0], tif.tag_v2[279][0]
    return data[offset:offset + count]


def jbig2(img: Image.Image) -> bytes:
    """PDF 内嵌的 JBIG2 流：页面信息段 + 立即无损通用区域段（MMR）。"""
    w, h = img.size
    seg = lambda num, kind, data: struct.pack(">IBBBI", num, kind, 0, 1, len(data)) + data
    page = struct.pack(">IIIIBH", w, h, 0, 0, 0, 0)
    region = struct.pack(">IIIIB", w, h, 0, 0, 0) + bytes([1]) + g4(img)
    return seg(0, 48, page) + seg(1, 38, region)


# 第 2 页的文字层：整页画好，再按四块区域裁成四张蒙版
pw, ph = int(W * PX), int(H * PX)
text = Image.new("1", (pw, ph), 1)
d = ImageDraw.Draw(text)
reg, bold = font(FONT, 11), font(BOLD, 11)
at = lambda x, y: (int(x * PX), int(y * PX))
d.text(at(108, 96), "IN WITNESS WHEREOF,", font=bold, fill=0)
d.text(at(256, 96), "the parties have executed this Agreement", font=reg, fill=0)
d.text(at(72, 110), "as of the date first written above.", font=reg, fill=0)
for x, name in ((72, "NORTHWIND HOLDINGS LLC"), (330, "FABRIKAM INDUSTRIES INC.")):
    d.text(at(x, 140), name, font=bold, fill=0)
    d.text(at(x, 162), "By:", font=reg, fill=0)
    d.line([at(x + 20, 174), at(x + 190, 174)], fill=0, width=2)
    d.text(at(x, 184), "Title:", font=reg, fill=0)
    d.line([at(x + 30, 196), at(x + 190, 196)], fill=0, width=2)
d.text(at(190, 700), "[Signature Page to the Asset Purchase Agreement]", font=font(FONT, 9), fill=0)
regions = [(66, 90, 546, 126), (66, 134, 300, 204), (324, 134, 546, 204), (180, 694, 440, 714)]

# 底层：白底，右边一方的签名（蓝色手写线条）
bg = Image.new("RGB", (pw, ph), (255, 255, 255))
b = ImageDraw.Draw(bg)
pts = [(362, 168), (372, 150), (380, 172), (392, 146), (402, 170), (416, 152), (430, 168), (446, 158), (470, 164)]
b.line([at(x, y) for x, y in pts], fill=(20, 40, 170), width=3)
b.line([at(372, 190), at(470, 186)], fill=(20, 40, 170), width=2)

objs: list[bytes] = []


def add(o: bytes = b"") -> int:
    objs.append(o)
    return len(objs)


cat, pages, page1, page2, font1, bgobj = add(), add(), add(), add(), add(), add()
masks = [add() for _ in regions]
c1, c2 = add(), add()
# 第 1 页：文字层
body = [
    "Section 11.17.  Specific Performance.",
    "The parties agree that irreparable damage would occur in the event that any provision of this",
    "Agreement were not performed in accordance with its specific terms. Accordingly, the parties shall",
    "be entitled to equitable relief, including specific performance, without proof of actual damages.",
    "Section 11.18.  Counterparts.",
    "This Agreement may be executed in counterparts, each of which shall be deemed an original.",
]
lines = b"BT /F1 12 Tf 14 TL 72 700 Td " + b" ".join(b"(" + t.encode() + b") '" for t in body) + b" ET"
objs[c1 - 1] = b"<< /Length %d >>\nstream\n" % len(lines) + lines + b"\nendstream"
objs[font1 - 1] = b"<< /Type /Font /Subtype /Type1 /BaseFont /Times-Roman >>"
objs[page1 - 1] = (b"<< /Type /Page /Parent %d 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 %d 0 R >> >> /Contents %d 0 R >>"
                   % (pages, font1, c1))
# 第 2 页：底图 + 四张蒙版
raw = zlib.compress(bg.tobytes())
objs[bgobj - 1] = (b"<< /Type /XObject /Subtype /Image /Width %d /Height %d /ColorSpace /DeviceRGB /BitsPerComponent 8 "
                   b"/Filter /FlateDecode /Length %d >>\nstream\n" % (pw, ph, len(raw)) + raw + b"\nendstream")
content = b"q 612 0 0 792 0 0 cm /BG Do Q\n"
xobjects = [b"/BG %d 0 R" % bgobj]
for k, (x0, y0, x1, y1) in enumerate(regions):
    piece = text.crop((*at(x0, y0), *at(x1, y1)))
    stream = jbig2(piece)
    objs[masks[k] - 1] = (b"<< /Type /XObject /Subtype /Image /Width %d /Height %d /ImageMask true /BitsPerComponent 1 "
                          b"/Filter /JBIG2Decode /Length %d >>\nstream\n" % (piece.width, piece.height, len(stream)) + stream + b"\nendstream")
    content += b"q 0 g %.2f 0 0 %.2f %.2f %.2f cm /M%d Do Q\n" % (x1 - x0, y1 - y0, x0, H - y1, k)
    xobjects.append(b"/M%d %d 0 R" % (k, masks[k]))
objs[c2 - 1] = b"<< /Length %d >>\nstream\n" % len(content) + content + b"\nendstream"
objs[page2 - 1] = (b"<< /Type /Page /Parent %d 0 R /MediaBox [0 0 612 792] /Resources << /XObject << %s >> >> /Contents %d 0 R >>"
                   % (pages, b" ".join(xobjects), c2))
objs[cat - 1] = b"<< /Type /Catalog /Pages %d 0 R >>" % pages
objs[pages - 1] = b"<< /Type /Pages /Kids [%d 0 R %d 0 R] /Count 2 >>" % (page1, page2)

pdf = bytearray(b"%PDF-1.5\n")
offsets = []
for i, o in enumerate(objs, 1):
    offsets.append(len(pdf))
    pdf += b"%d 0 obj\n" % i + o + b"\nendobj\n"
xref = len(pdf)
pdf += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objs) + 1)
for o in offsets:
    pdf += b"%010d 00000 n \n" % o
pdf += b"trailer << /Size %d /Root %d 0 R >>\nstartxref\n%d\n%%%%EOF\n" % (len(objs) + 1, cat, xref)
open(out, "wb").write(pdf)
