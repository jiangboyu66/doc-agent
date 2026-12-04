"""生成测试夹具 scan-drawing-labels.pdf：没有文字层的扫描专利附图（虚构内容），A4 三页，每页一张 200 dpi 的 1 位黑白扫描图。
  第 1 页  时间轴图（仿 WO2017038541A1 图 25–27）：页眉一行、图号；大外框里一个画框（里面一个人形的线条）；画框下面一排 15 个
          小矩形（帧），每个上面一个转了 90° 的标注 F1T…F15T，用短引线连到矩形；下面一排 15 个转了 90° 的标注 20-1…20-15；
          右边一根向上的箭头，旁边转了 90° 的 TIME。
  第 2 页  虚线框图（仿图 6）：大外框里三行四列的帧（实线矩形，第二列是虚线矩形），帧旁转了 90° 的 t1、ta、tT，
          下面转了 90° 的 20-1、20-2、20-N，左边向上的箭头和转了 90° 的 TIME。
  第 3 页  流程图：圆角的开始框、6 个步骤框（框里一行横排的字，12 个字形以上）、框右边的步骤号 S101…S106，箭头相连；
          下面一个六边形的判断框（两行字，斜边挨着字行，右边接出 NO 的箭头线）和圆角的 END 框。这一页扫得略斜（0.4°）。
易错点（2026-12-04 会话 f9f23b1f）：
  - 第 1、2 页的字都是转了向的小标注、围着图线排，却在外框里连成了两行以上"成行的字"（并排标注的第 1 个字、第 2 个字……
    各连成一行；虚线框的一段段竖线连成一行），整框被当成表格、文本框，页面当成文字页按块拆开：转了向的标注排成横的
    文本框，帧矩形被当成字从底图上抹掉；
  - 第 3 页（1.4.5）：判断框的斜边、圆角框的弧挨着字行、接着框线，被当成"碰到线的字母"从底图上抹掉，流程图断开。
标准答案（--mode flow --scan-blocks）：第 1、2 页是附图页（整页图保留，不分块）；第 3 页是分块的文字页，6 个步骤框的字
各是一块；底图上判断框的斜边、END 框的弧都在。
用法：python scan-drawing-labels.py [输出路径]（需要 Pillow 与 reportlab；字体用 DejaVu Sans）"""
import io
import sys

from PIL import Image, ImageDraw, ImageFont
from pypdf import PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, NameObject, NumberObject
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

W, H = 595.0, 842.0
DPI = 200
PX = DPI / 72.0
SANS = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
SERIF_BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf"
out = sys.argv[1] if len(sys.argv) > 1 else "scan-drawing-labels.pdf"
at = lambda x, y: (int(round(x * PX)), int(round(y * PX)))


def font(path, pt):
    return ImageFont.truetype(path, int(round(pt * PX)))


def new_page():
    page = Image.new("L", (int(W * PX), int(H * PX)), 255)
    return page, ImageDraw.Draw(page)


def header(d, figure):
    d.text(at(60, 40), "WO 2099/012345", font=font(SERIF_BOLD, 8), fill=0)
    d.text(at(420, 40), "PCT/XX2099/000001", font=font(SERIF_BOLD, 8), fill=0)
    d.text(at(60, 64), f"[FIG. {figure}]", font=font(SANS, 9), fill=0)


def turned(page, x, y, text, pt):
    """转了 90° 的字（从下往上读），左上角在 (x, y) pt"""
    f = font(SANS, pt)
    probe = ImageDraw.Draw(Image.new("L", (1, 1)))
    l, t, r, b = probe.textbbox((0, 0), text, font=f)
    tile = Image.new("L", (r - l + 4, b - t + 4), 255)
    ImageDraw.Draw(tile).text((2 - l, 2 - t), text, font=f, fill=0)
    tile = tile.rotate(90, expand=True)
    page.paste(tile, at(x, y))
    return tile.width / PX, tile.height / PX


def line(d, x0, y0, x1, y1, w=1.0):
    d.line([at(x0, y0), at(x1, y1)], fill=0, width=max(1, int(round(w * PX))))


def rect(d, x0, y0, x1, y1, w=1.0):
    d.rectangle([at(x0, y0), at(x1, y1)], outline=0, width=max(1, int(round(w * PX))))


def dashed_rect(d, x0, y0, x1, y1, dash=3.0, gap=2.2, w=0.9):
    for a, b, horizontal, fixed in ((x0, x1, True, y0), (x0, x1, True, y1), (y0, y1, False, x0), (y0, y1, False, x1)):
        v = a
        while v < b:
            e = min(b, v + dash)
            if horizontal:
                line(d, v, fixed, e, fixed, w)
            else:
                line(d, fixed, v, fixed, e, w)
            v = e + gap


def arrow_up(d, x, y0, y1):
    line(d, x, y0, x, y1, 1.0)
    d.polygon([at(x, y1 - 1), at(x - 3, y1 + 7), at(x + 3, y1 + 7)], fill=0)


def person(d, cx, cy):
    d.ellipse([at(cx - 14, cy - 60), at(cx + 14, cy - 32)], outline=0, width=2)
    for (a, b, c2, e) in ((0, -32, 0, 30), (0, -20, -40, 0), (0, -20, 38, -6), (0, 30, -30, 80), (0, 30, 34, 76)):
        line(d, cx + a, cy + b, cx + c2, cy + e, 1.4)


def timeline_page():
    page, d = new_page()
    header(d, 25)
    rect(d, 60, 90, 535, 790, 1.2)
    rect(d, 110, 115, 480, 470, 1.0)
    person(d, 295, 300)
    turned(page, 492, 270, "401", 10)
    pitch, x0 = 16.6, 140
    for k in range(15):
        x = x0 + pitch * k
        rect(d, x, 560, x + 11, 578, 0.9)  # 帧
        tw, th = turned(page, x + 1, 520, f"F{k + 1}T", 8.5)
        line(d, x + 5.5, 520 + th + 1, x + 5.5, 559, 0.7)  # 引线
        turned(page, x - 1, 600, f"20-{k + 1}", 11)
    arrow_up(d, 410, 680, 520)
    turned(page, 418, 520, "TIME", 11)
    return page


def dashed_page():
    page, d = new_page()
    header(d, 6)
    rect(d, 60, 90, 535, 790, 1.2)
    for row, y in enumerate((130, 330, 530)):
        for col, x in enumerate((110, 210, 310, 430)):
            if col == 1:
                dashed_rect(d, x, y, x + 60, y + 150)
            else:
                rect(d, x, y, x + 60, y + 150, 1.0)
            d.ellipse([at(x + 28, y + 40), at(x + 34, y + 46)], fill=0)
            d.text(at(x - 14, y + 30), "P", font=font(SANS, 9), fill=0)
        turned(page, 505, y + 60, ("tT", "ta", "t1")[row], 11)
    for x, label in ((130, "20-1"), (330, "20-2"), (450, "20-N")):
        turned(page, x, 700, label, 12)
    arrow_up(d, 85, 690, 250)
    turned(page, 70, 200, "TIME", 11)
    return page


STEPS = ("ACQUIRE THE SETTING INFORMATION", "ACQUIRE THE INPUT IMAGE FRAME", "CALCULATE THE CAMERA POSITION",
         "SET THE SUBJECT OF INTEREST", "TRACK THE SUBJECT OF INTEREST", "OUTPUT THE IMAGE FRAME")


def flow_page():
    page, d = new_page()
    header(d, 4)
    f = font(SANS, 10)
    d.rounded_rectangle([at(170, 100), at(420, 135)], radius=int(16 * PX), outline=0, width=2)
    d.text(at(190, 110), "BULLET TIME VIDEO GENERATION START", font=font(SANS, 9), fill=0)
    y = 135
    for k, text in enumerate(STEPS):
        top = y + 28
        line(d, 295, y, 295, top - 1, 1.0)
        d.polygon([at(295, top), at(291, top - 7), at(299, top - 7)], fill=0)
        rect(d, 150, top, 440, top + 32, 1.0)
        tw = d.textlength(text, font=f) / PX
        d.text(at(295 - tw / 2, top + 10), text, font=f, fill=0)
        d.text(at(446, top + 2), f"S{101 + k}", font=f, fill=0)
        y = top + 32
    # 判断框（六边形，两行字，斜边挨着字行）、右边接出 NO 的箭头线；下面"END"的圆角框
    top = y + 28
    line(d, 295, y, 295, top - 1, 1.0)
    d.polygon([at(295, top), at(291, top - 7), at(299, top - 7)], fill=0)
    # 斜边紧挨着字行的两端（原件的判断框里，字差不多占满框宽）
    half = d.textlength("HAS EVERY INPUT IMAGE FRAME", font=f) / PX / 2 + 6
    l0, r0 = 295 - half, 295 + half
    hexagon = [(l0 - 14, top + 20), (l0, top), (r0, top), (r0 + 14, top + 20), (r0, top + 40), (l0, top + 40), (l0 - 14, top + 20)]
    d.line([at(x, y2) for x, y2 in hexagon], fill=0, width=max(1, int(round(PX))))
    for k, text in enumerate(("HAS EVERY INPUT IMAGE FRAME", "BEEN PROCESSED?")):
        tw = d.textlength(text, font=f) / PX
        d.text(at(295 - tw / 2, top + 7 + 13 * k), text, font=f, fill=0)
    line(d, r0 + 14, top + 20, 500, top + 20, 1.0)
    d.text(at(r0 + 18, top + 8), "NO", font=f, fill=0)
    line(d, 295, top + 40, 295, top + 66, 1.0)
    d.text(at(300, top + 44), "YES", font=f, fill=0)
    d.rounded_rectangle([at(255, top + 66), at(335, top + 90)], radius=int(12 * PX), outline=0, width=2)
    d.text(at(281, top + 72), "END", font=f, fill=0)
    return page


draft = io.BytesIO()
c = canvas.Canvas(draft, pagesize=(W, H), pageCompression=1, invariant=1)
c.setCreator("doc-agent test fixture")
for make in (timeline_page, dashed_page, flow_page):
    page = make()
    if make is flow_page:
        # 扫得略斜（0.4°）：横线、竖线逐行错开，斜边、弧的边缘成了锯齿
        page = page.rotate(-0.4, resample=Image.Resampling.BICUBIC, fillcolor=255)
    page = page.point(lambda v: 0 if v < 140 else 255)  # 黑白扫描：二值化
    png = io.BytesIO()
    page.save(png, "PNG")
    png.seek(0)
    c.drawImage(ImageReader(png), 0, 0, width=W, height=H)
    c.showPage()
c.save()

# reportlab 只会写 8 位灰度图；专利的扫描件是 1 位黑白图，逐张改写（与 scan-turned.py 相同）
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
with open(out, "wb") as fh:
    writer.write(fh)
