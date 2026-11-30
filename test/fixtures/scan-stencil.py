"""生成测试夹具 scan-stencil.pdf：扫描仪把黑白扫描页写成 1 位图像蒙版（/ImageMask）的 PDF，八页。

研发测试包 10 号股东协议（eCopy，CCITT 1 位 /ImageMask，2026-11-30）：整页扫描的判定只在普通图像的分支里，
蒙版只进合成，25 页都是 0 段、0 张图，助手说"整页扫描图片无正文可提取"。

- 第 1 页：A4、200 dpi 的整页蒙版，/Decode 默认（位为 0 处着色），黑色。
- 第 2 页：A4、150 dpi（217 万像素）的整页蒙版，/Decode [1 0]（位为 1 处着色），深灰色填充。
- 第 3 页：普通文字页，角上一枚 1 英寸见方的红色印章蒙版：不是扫描页，照旧按蒙版处理。
- 第 4 页：整页蒙版但只有 36 dpi（拉大的底纹）：不是扫描页。
- 第 5 页：与股东协议原件同样的编码：A4、300 dpi、CCITT G4（/CCITTFaxDecode /K -1）的整页蒙版，/Decode [0 1]，黑色。
- 第 6 页：与第 1 页看起来完全一样，但位取反、/Decode [1 0]：两页交给扫描层的像素应当逐个相同（不重复取反）。
- 第 7 页：正文全在整页蒙版里，文字层只有页码 "- 7 -"：仍是扫描页，正文拆块，页码照原样保留一次。
- 第 8 页：整页大小的蒙版，但取景框（clip）只露出左下角 100 pt 见方的一块：不是扫描页，照旧按蒙版处理。
扫描页（1、2、5、6、7）和文字页（3）混排，是半扫描的 PDF。每页扫描图上是几行英文，文字已知（见 test/run.ts）。
第 5 页的 G4 数据由 Pillow（libtiff）编码。"""
import io
import sys
import zlib

from PIL import Image, ImageDraw, ImageFont, ImageOps

W, H = 595.0, 842.0
out = sys.argv[1] if len(sys.argv) > 1 else "scan-stencil.pdf"
FONT = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"

LINES_1 = [
    "SHAREHOLDERS AGREEMENT",
    "1. The Board shall consist of three Directors.",
    "2. The quorum for a meeting of the Board shall be two Directors.",
    "3. Each Shareholder shall procure that the Company complies with this Agreement.",
]
LINES_2 = [
    "SCHEDULE 2",
    "Completion shall take place on the Completion Date at the offices of the Company.",
    "The Purchaser shall pay the Consideration in cash.",
]


def page_bits(dpi, lines, invert=False):
    """一页扫描图的 1 位像素（行按字节对齐），位为 0 处是字（invert 时位为 1 处是字）。"""
    pw, ph = round(W * dpi / 72), round(H * dpi / 72)
    im = Image.new("1", (pw, ph), 1)
    dr = ImageDraw.Draw(im)
    size = round(11 * dpi / 72)
    font = ImageFont.truetype(FONT, size)
    y = round(90 * dpi / 72)
    for k, line in enumerate(lines):
        f = ImageFont.truetype(FONT, round(size * 1.4)) if k == 0 else font
        dr.text((round(72 * dpi / 72), y), line, font=f, fill=0)
        y += round((26 if k == 0 else 20) * dpi / 72)
    if invert:
        im = ImageOps.invert(im.convert("L")).convert("1")
    return pw, ph, im.tobytes()


objects = []


def add(body: bytes) -> int:
    objects.append(body)
    return len(objects)


def stream(dictionary: str, data: bytes) -> bytes:
    return (f"<< {dictionary} /Length {len(data)} >>\nstream\n").encode() + data + b"\nendstream"


pages = []
catalog = add(b"")  # 1, filled in at the end
pages_obj = add(b"")  # 2


def scan_page(dpi, lines, *, invert=False, fill="0 0 0", stretch=None):
    pw, ph, bits = page_bits(dpi, lines, invert)
    decode = " /Decode [1 0]" if invert else ""
    image = add(stream(f"/Type /XObject /Subtype /Image /Width {pw} /Height {ph} /ImageMask true /BitsPerComponent 1"
                       f"{decode} /Filter /FlateDecode", zlib.compress(bits, 9)))
    content = f"q {fill} rg {W:g} 0 0 {H:g} 0 0 cm /Im1 Do Q".encode()
    contents = add(stream("", content))
    pages.append(add(f"<< /Type /Page /Parent {pages_obj} 0 R /MediaBox [0 0 {W:g} {H:g}] /Contents {contents} 0 R "
                     f"/Resources << /XObject << /Im1 {image} 0 R >> >> >>".encode()))


scan_page(200, LINES_1)
scan_page(150, LINES_2, invert=True, fill="0.2 0.2 0.2")

# 第 3 页：文字层 + 一枚 1 英寸的红色印章蒙版
seal = Image.new("1", (120, 120), 1)
ImageDraw.Draw(seal).ellipse([4, 4, 115, 115], outline=0, width=8)
ImageDraw.Draw(seal).text((30, 50), "SEAL", font=ImageFont.truetype(FONT, 18), fill=0)
seal_obj = add(stream("/Type /XObject /Subtype /Image /Width 120 /Height 120 /ImageMask true /BitsPerComponent 1 "
                      "/Filter /FlateDecode", zlib.compress(seal.tobytes(), 9)))
font_obj = add(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>")
text = ("BT /F1 12 Tf 72 760 Td (Executed as a deed by the parties on the date stated above.) Tj ET "
        "BT /F1 12 Tf 72 740 Td (Signed for and on behalf of the Company.) Tj ET "
        "q 0.8 0 0 rg 72 0 0 72 440 700 cm /Seal Do Q")
contents3 = add(stream("", text.encode()))
pages.append(add(f"<< /Type /Page /Parent {pages_obj} 0 R /MediaBox [0 0 {W:g} {H:g}] /Contents {contents3} 0 R "
                 f"/Resources << /Font << /F1 {font_obj} 0 R >> /XObject << /Seal {seal_obj} 0 R >> >> >>".encode()))

# 第 4 页：36 dpi 的整页蒙版（拉大的底纹，不是扫描页）
scan_page(36, ["PATTERN"])

# 第 5 页：300 dpi、CCITT G4 编码的整页蒙版（股东协议原件每页是 2490x3510、CCITT、/ImageMask true、/Decode [0 1]）
LINES_5 = [
    "4. BOARD OF DIRECTORS",
    "4.1 The business of the Company shall be managed by the Board.",
    "4.2 (a) the authorised number of the Board shall be three Directors, of which",
    "D. E. Shaw shall be entitled to nominate two Directors and the Welkin Entities",
    "shall be jointly entitled to nominate one Director;",
    "(b) each Shareholder shall vote its Shares to give effect to paragraph (a).",
    "4.9 (e) A quorum for all Board meetings shall be two members of the Board.",
]


def g4_bits(dpi, lines):
    """一页扫描图的 CCITT G4 数据：/BlackIs1 默认 false，解出的 0 是黑；Pillow 存 1 位 TIFF 时 0 是黑，编码前先取反。"""
    pw, ph = round(W * dpi / 72), round(H * dpi / 72)
    im = Image.new("1", (pw, ph), 1)
    dr = ImageDraw.Draw(im)
    size = round(11 * dpi / 72)
    y = round(90 * dpi / 72)
    for k, line in enumerate(lines):
        dr.text((round(72 * dpi / 72), y), line, font=ImageFont.truetype(FONT, round(size * 1.3) if k == 0 else size), fill=0)
        y += round((26 if k == 0 else 20) * dpi / 72)
    flipped = ImageOps.invert(im.convert("L")).convert("1")
    buf = io.BytesIO()
    flipped.save(buf, format="TIFF", compression="group4", tiffinfo={278: ph})  # one strip: G4 runs over the whole page
    tiff = Image.open(io.BytesIO(buf.getvalue()))
    start, count = tiff.tag_v2[273][0], tiff.tag_v2[279][0]
    return pw, ph, buf.getvalue()[start:start + count]


pw5, ph5, g4 = g4_bits(300, LINES_5)
image5 = add(stream(f"/Type /XObject /Subtype /Image /Width {pw5} /Height {ph5} /ImageMask true /BitsPerComponent 1 "
                    f"/Decode [0 1] /Filter /CCITTFaxDecode /DecodeParms << /K -1 /Columns {pw5} /Rows {ph5} >>", g4))
contents5 = add(stream("", f"q 0 0 0 rg {W:g} 0 0 {H:g} 0 0 cm /Im1 Do Q".encode()))
pages.append(add(f"<< /Type /Page /Parent {pages_obj} 0 R /MediaBox [0 0 {W:g} {H:g}] /Contents {contents5} 0 R "
                 f"/Resources << /XObject << /Im1 {image5} 0 R >> >> >>".encode()))

# 第 6 页：第 1 页的双胞胎，位取反、/Decode [1 0]，填充同为黑色
scan_page(200, LINES_1, invert=True)

# 第 7 页：正文在整页蒙版里，文字层只有页码
LINES_7 = [
    "SCHEDULE 3",
    "1. The Company shall keep proper books of account.",
    "2. The accounts shall be audited every financial year.",
    "3. Each Shareholder may inspect the books at reasonable times.",
    "4. Copies of the audited accounts shall be sent to each Shareholder.",
]
pw7, ph7, bits7 = page_bits(200, LINES_7)
image7 = add(stream(f"/Type /XObject /Subtype /Image /Width {pw7} /Height {ph7} /ImageMask true /BitsPerComponent 1 "
                    "/Filter /FlateDecode", zlib.compress(bits7, 9)))
contents7 = add(stream("", f"q 0 0 0 rg {W:g} 0 0 {H:g} 0 0 cm /Im1 Do Q BT /F1 10 Tf 288 30 Td (- 7 -) Tj ET".encode()))
pages.append(add(f"<< /Type /Page /Parent {pages_obj} 0 R /MediaBox [0 0 {W:g} {H:g}] /Contents {contents7} 0 R "
                 f"/Resources << /Font << /F1 {font_obj} 0 R >> /XObject << /Im1 {image7} 0 R >> >> >>".encode()))

# 第 8 页：整页大小的蒙版，取景框只露出左下角 100 pt 见方的一块
pw8, ph8, bits8 = page_bits(200, LINES_2)
image8 = add(stream(f"/Type /XObject /Subtype /Image /Width {pw8} /Height {ph8} /ImageMask true /BitsPerComponent 1 "
                    "/Filter /FlateDecode", zlib.compress(bits8, 9)))
contents8 = add(stream("", f"q 0 0 100 100 re W n 0 0 0 rg {W:g} 0 0 {H:g} 0 0 cm /Im1 Do Q".encode()))
pages.append(add(f"<< /Type /Page /Parent {pages_obj} 0 R /MediaBox [0 0 {W:g} {H:g}] /Contents {contents8} 0 R "
                 f"/Resources << /XObject << /Im1 {image8} 0 R >> >> >>".encode()))

objects[catalog - 1] = f"<< /Type /Catalog /Pages {pages_obj} 0 R >>".encode()
objects[pages_obj - 1] = (f"<< /Type /Pages /Count {len(pages)} /Kids [" + " ".join(f"{p} 0 R" for p in pages) + "] >>").encode()

body = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
offsets = []
for number, obj in enumerate(objects, start=1):
    offsets.append(len(body))
    body += f"{number} 0 obj\n".encode() + obj + b"\nendobj\n"
xref = len(body)
body += f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode()
for offset in offsets:
    body += f"{offset:010d} 00000 n \n".encode()
body += f"trailer\n<< /Size {len(objects) + 1} /Root {catalog} 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode()
with open(out, "wb") as f:
    f.write(body)
