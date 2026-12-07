"""生成测试夹具 scan-line-form-6.pdf：与 scan-line-form.pdf 同一页逐行填写的税表（内容虚构），下面加两处手写，US Letter，200 dpi
1 位黑白，没有文字层。仿 2026-12-07 会话 0fa90e58 的 1988 年 Form 4562：
  - 一格顶上的标签"Name(s) as shown on return"（格的上边线在它上面），下面手写的姓名"Odessa D. Klinkman"（斜体大字）顶着标签，
    几个字母与标签的字连成一个字形；
  - 表格最下一道横线（连着右边四道竖线，整个是一个框）上手写的"breeDing sheep"，字的下沿压在线上，与框连成一团，中间一个
    "e"抬高了一点，断开、大小像印刷字。
标准答案（--mode flow --scan-blocks）：标签单独一块一行，不带手写；手写的姓名、格线上的手写（连同断开的"e"）都不进块，
留在底图上。
用法：python scan-line-form-6.py [输出路径]（需要 Pillow；字体用 DejaVu Sans）"""
import sys

from PIL import Image, ImageDraw, ImageFont

W, H = 612.0, 792.0
DPI = 200
K = DPI / 72
PW, PH = round(W * K), round(H * K)
FONTS = "/usr/share/fonts/truetype/dejavu/"
out = sys.argv[1] if len(sys.argv) > 1 else "scan-line-form-6.pdf"

im = Image.new("L", (PW, PH), 255)
dr = ImageDraw.Draw(im)


def font(name: str, size: float) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(FONTS + name, round(size * K))


REG, BOLD, HAND = (lambda s: font("DejaVuSans.ttf", s)), (lambda s: font("DejaVuSans-Bold.ttf", s)), (lambda s: font("DejaVuSans-Oblique.ttf", s))


def text(x: float, y: float, s: str, f: ImageFont.FreeTypeFont) -> float:
    """Draws s with its baseline at y (pt); returns the x (pt) where it ends."""
    dr.text((x * K, y * K), s, fill=0, font=f, anchor="ls")
    return x + dr.textlength(s, font=f) / K


def box(x: float, y: float, size: float = 6.5, ticked: bool = False) -> float:
    dr.rectangle([x * K, (y - size) * K, (x + size) * K, y * K], outline=0, width=max(1, round(0.6 * K)))
    if ticked:
        dr.line([(x + 1) * K, (y - size + 1) * K, (x + size - 1) * K, (y - 1) * K], fill=0, width=round(0.8 * K))
        dr.line([(x + 1) * K, (y - 1) * K, (x + size - 1) * K, (y - size + 1) * K], fill=0, width=round(0.8 * K))
    return x + size


def leader(x0: float, x1: float, y: float, pitch: float = 6.0) -> None:
    x = x0
    while x <= x1:
        dr.rectangle([x * K, (y - 1.2) * K, (x + 1.2) * K, y * K], fill=0)
        x += pitch


def arrow(x: float, y: float) -> float:
    dr.polygon([(x * K, (y - 6) * K), (x * K, y * K), ((x + 5.5) * K, (y - 3) * K)], fill=0)
    return x + 5.5


SIZE = 9
LEFT, LABEL, DESC, LEAD_END = 30, 88, 110, 440
COLS = (448, 470, 532, 560)

text(LEFT, 34, "Form 9000 (2099)", REG(8))
text(530, 36, "Page 2", BOLD(10))
for x in COLS:
    dr.rectangle([x * K, 44 * K, (x + 0.8) * K, 772 * K], fill=0)

rows = [
    ("10", "Amount from line 9 (adjusted income)", "lead", "10", "28684"),
    ("11a", "Check if:", "boxes", None, None),
    ("", "Add the number of boxes checked and enter the total here", "lead>", "11a", None),
    ("b", "If someone can claim you as a dependent, check here", "short", None, None),
    ("12", "Subtract line 11 from line 10. Enter the result here", "lead", "12", "26466"),
    ("13", "Multiply $2,000 by the number of exemptions claimed", "lead", "13", None),
    ("14", "Taxable income. Subtract line 13 from line 12", "lead", "14", "2217"),
    ("15", "Credit for child and dependent care expenses (attach Form 2441)", "lead", "15", None),
    ("16", "Credit for the elderly or the disabled (attach Schedule R)", "lead", "16", None),
    ("17", "Add lines 15 and 16. Enter the total", "lead>", "17", None),
    ("18", "Self-employment tax (attach Schedule SE)", "lead", "18", None),
    ("19", "Alternative minimum tax (attach Form 6251)", "lead", "19", None),
    ("20", "Add lines 14 through 19. This is your total tax", "lead>", "20", "474"),
]
base0, pitch = 60, 14
for k, (lab, desc, kind, boxno, amount) in enumerate(rows):
    y = base0 + k * pitch + (12 if k >= 7 else 0) + (8 if k >= 10 else 0)
    if lab:
        # 行号左对齐在 88 pt；"b"与上面的"11a"右端对齐
        lx = LABEL if lab != "b" else LABEL + (dr.textlength("11a", font=BOLD(SIZE)) - dr.textlength("b", font=BOLD(SIZE))) / K
        text(lx, y, lab, BOLD(SIZE))
    end = text(DESC, y, desc, REG(SIZE))
    if kind == "boxes":
        x = box(end + 5, y)
        x = text(x + 3, y, "You were 65 or older", REG(SIZE))
        x = box(x + 6, y, ticked=True)
        text(x + 3, y, "Blind", REG(SIZE))
    elif kind in ("lead", "lead>"):
        leader(end + 5, LEAD_END - (12 if kind == "lead>" else 0), y)
        if kind == "lead>":
            arrow(LEAD_END - 5, y)
    elif kind == "short":
        leader(end + 6, end + 13, y)
        x = arrow(end + 20, y)
        x = text(x + 4, y, "11b", BOLD(SIZE))
        box(x + 2, y)
    if boxno:
        text(452, y, boxno, BOLD(SIZE - 0.5))
    if amount:
        text(478, y + 1, amount, HAND(17))
    if k == 7:
        # 粗横线：下面这一行字的升部顶着它
        dr.rectangle([LEFT * K, (y - 8.9) * K, 445 * K, (y - 6.7) * K], fill=0)
    if k == 9:
        # 虚线：紧贴在这一行的下面
        x = DESC
        while x < 445:
            dr.rectangle([x * K, (y + 2.4) * K, (x + 3) * K, (y + 3.4) * K], fill=0)
            x += 4.5

# 分节标题
text(LEFT, base0 + 2, "Tax", BOLD(11))
text(LEFT, base0 + 14, "Compu-", BOLD(11))
text(LEFT, base0 + 26, "tation", BOLD(11))
yc = base0 + 7 * pitch + 12
text(LEFT, yc + 2, "Credits", BOLD(11))
text(LEFT, yc + 14, "(See page 9.)", REG(6.5))
yo = base0 + 10 * pitch + 20
text(LEFT, yo + 2, "Other", BOLD(11))
text(LEFT, yo + 14, "Taxes", BOLD(11))

# 页底：小字的"Date"，下面紧挨着手写的"Jan. 1,"
text(300, 640, "Date", REG(6.5))
text(300, 660, "Jan. 1,", HAND(20))
text(110, 640, "Your signature", REG(6.5))

# 格顶的标签与顶着它的手写姓名
dr.rectangle([LEFT * K, 690 * K, 445 * K, 690.8 * K], fill=0)
text(DESC, 698, "Name(s) as shown on return", REG(6.5))
text(DESC + 2, 710.5, "Odessa D. Klinkman", HAND(17))
# 表格最下一道横线（连着右边的竖线）与压在线上的手写
dr.rectangle([LEFT * K, 770 * K, 561 * K, 770.8 * K], fill=0)
x = text(DESC, 770.6, "br", HAND(15))
x = text(x + 0.3, 768.2, "e", HAND(15))
x = text(x + 0.3, 770.6, "eDing sheep", HAND(15))

im.convert("1").save(out, "PDF", resolution=DPI)
