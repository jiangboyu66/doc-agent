"""生成测试夹具 scan-front-strip.pdf：WIPO 公开小册子式的扫描件（内容为虚构），A4 七页，每页一张 150 dpi 的 1 位黑白整页
扫描图，识别出的字画在图上（图里只剩页眉、条码）。
  第 1 页  扉页：没有页顶窄条。
  第 2 页  扉页续页：页顶一条只此一页有的窄条——左边"WO 2099/000001 A1"，右边一个条码；它比说明书页的页眉低、
           比说明书页的正文首行高（落在全文的页眉区域里）。
  第 3–7 页  说明书：每页页顶同一位置"WO 2099/000001"与"PCT/ZZ2099/000001"（重复的页眉）。
易错点（2026-12-04 会话 631b913a，WO2017038541A1 100 页版）：说明书每页都有页眉，三页以上有页顶窄条，于是每一页页眉位置上的
块都当成页眉页脚候选；第 2 页这一条不在任何重复组里（既不是每页相同的页眉、也不是页码），被当成"没保留的页眉页脚块"删掉，
译文第 2 页没有公开号和条码。只此一页有的窄条也不能写进页眉：页眉按多数页取一套，这一页不是代表页时窄条照样丢掉
（扉页续页还用首页的空页眉），是代表页时又会印到每一页上。
标准答案（--mode flow --scan-blocks）：第 2 页从新的一页开始，公开号、条码作为图片留在第 2 页正文开头；第 3–7 页的页眉
写进 Word 页眉；报告里没有"页眉页脚块没有保留"。
用法：python scan-front-strip.py [输出路径]（需要 Pillow、pypdf 与 reportlab；字体用 DejaVu Sans）"""
import io
import sys

from PIL import Image, ImageDraw, ImageFont
from pypdf import PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, NameObject, NumberObject
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

W, H = 595.0, 842.0
K = 150 / 72
PW, PH = round(W * K), round(H * K)
SANS = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
SANS_BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
out = sys.argv[1] if len(sys.argv) > 1 else "scan-front-strip.pdf"
draft = io.BytesIO()
c = canvas.Canvas(draft, pagesize=(W, H), pageCompression=1)
c.setCreator("doc-agent test fixture")

BODY = ("The present technology relates to a video processing device, a video processing method and a program, and in "
        "particular to a device that provides bullet time video centred on a subject when the subject moves. ")


def scan(header: str | None) -> Image.Image:
    im = Image.new("L", (PW, PH), 255)
    dr = ImageDraw.Draw(im)
    if header == "front":
        dr.text((70 * K, 76 * K), "WO 2099/000001 A1", fill=0, font=ImageFont.truetype(SANS_BOLD, round(14 * K)), anchor="ls")
        x = 300 * K
        for k in range(60):  # a barcode: bars of 1-3 px every 3-5 px
            w = 1 + (k * 7) % 3
            dr.rectangle([x, 61 * K, x + w, 77 * K], fill=0)
            x += w + 2 + (k * 5) % 3
    elif header == "running":
        font = ImageFont.truetype(SANS, round(10 * K))
        dr.text((60 * K, 40 * K), "WO 2099/000001", fill=0, font=font, anchor="ls")
        dr.text(((W - 160) * K, 40 * K), "PCT/ZZ2099/000001", fill=0, font=font, anchor="ls")
    return im


def page(im: Image.Image, title: str, lines: int, top: float = 110):
    buf = io.BytesIO()
    im.save(buf, "PNG")
    buf.seek(0)
    c.drawImage(ImageReader(buf), 0, 0, W, H)
    c.setFont("Helvetica-Bold", 11)
    c.drawString(72, H - (top - 20), title)
    c.setFont("Helvetica", 10)
    words = (BODY * 8).split()
    y, k = top, 0
    for _ in range(lines):
        if k >= len(words):
            break
        text = ""
        while k < len(words) and c.stringWidth(text + " " + words[k], "Helvetica", 10) < 450:
            text = (text + " " + words[k]).strip()
            k += 1
        c.drawString(72, H - y, text)
        y += 14
    c.showPage()


page(scan(None), "FRONT PAGE", 26)
page(scan("front"), "FRONT PAGE CONTINUED", 12)
for n in (1, 2, 3, 4, 5):
    page(scan("running"), f"DESCRIPTION PAGE {n}", 40, top=82)
c.save()

# 扫描图改成 1 位黑白（扫描件的做法；reportlab 存成 RGB）
writer = PdfWriter(clone_from=PdfReader(io.BytesIO(draft.getvalue())))
for pg in writer.pages:
    images = pg["/Resources"]["/XObject"]
    for name in list(images):
        old = images[name].get_object()
        if old.get("/Subtype") != "/Image":
            continue
        w, h = int(old["/Width"]), int(old["/Height"])
        raw = old.get_data()
        mode = "RGB" if len(raw) >= 3 * w * h else "L"
        bits = Image.frombytes(mode, (w, h), raw[: (3 if mode == "RGB" else 1) * w * h]).convert("L").point(lambda v: 255 if v >= 128 else 0).convert("1")
        new = DecodedStreamObject()
        new.set_data(bits.tobytes())
        for key, value in (("/Type", NameObject("/XObject")), ("/Subtype", NameObject("/Image")), ("/Width", NumberObject(w)), ("/Height", NumberObject(h)),
                           ("/ColorSpace", NameObject("/DeviceGray")), ("/BitsPerComponent", NumberObject(1))):
            new[NameObject(key)] = value
        images[NameObject(name)] = writer._add_object(new.flate_encode())
with open(out, "wb") as f:
    writer.write(f)
