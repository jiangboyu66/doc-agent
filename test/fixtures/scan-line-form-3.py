"""生成测试夹具 scan-line-form-3.pdf：逐行填写的税表一页（内容虚构），US Letter，一张 200 dpi 的 1 位黑白整页扫描图，没有文字层。
仿 2026-12-05 会话 ca0c2a1f 的 1988 年 1040 表第 2 页（同 scan-line-form.pdf 的表样，换了几处）：
  - 右边金额栏前的格号"49"：行线紧贴在格号下面，"9"的下沿坐在线上，与整张表格线连成一个连通块，"4"略高、不碰；
  - 签名栏：小字"Date"上面紧挨着手写的日期"Jan. 1,"，日期的基线上一串间隔不匀的碎点（扫描的污点），与手写的字同在一行，
    这一行字形高度的中位数落在碎点上；
  - "Preparer's social security no."：上面手写的"salesman"拖下来的一笔沿着标签的上沿往左，碰着"P"的顶，与"P"连成一团；
  - "ZIP code"后面紧贴着手写的邮编"52400"，"5"碰着"e"。
标准答案（--mode flow --scan-blocks）：右边的格号一块，块图里有"49"两个数字；"Date"自成一块，不与手写的日期并块，手写的
日期（字形分成"Jan."与"1,"两块）补全成一块，记 touched；
"Preparer's social security no."整行一块，记 touched，块的左端到"P"；"ZIP code"一块，不记 touched。
用法：python scan-line-form-3.py [输出路径]（需要 Pillow；字体用 DejaVu Sans）"""
import sys

from PIL import Image, ImageDraw, ImageFont

W, H = 612.0, 792.0
DPI = 200
K = DPI / 72
PW, PH = round(W * K), round(H * K)
FONTS = "/usr/share/fonts/truetype/dejavu/"
out = sys.argv[1] if len(sys.argv) > 1 else "scan-line-form-3.pdf"

im = Image.new("L", (PW, PH), 255)
dr = ImageDraw.Draw(im)


def font(name: str, size: float) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(FONTS + name, round(size * K))


REG, BOLD, HAND = (lambda s: font("DejaVuSans.ttf", s)), (lambda s: font("DejaVuSans-Bold.ttf", s)), (lambda s: font("DejaVuSans-Oblique.ttf", s))


def text(x: float, y: float, s: str, f: ImageFont.FreeTypeFont) -> float:
    """Draws s with its baseline at y (pt); returns the x (pt) where it ends."""
    dr.text((x * K, y * K), s, fill=0, font=f, anchor="ls")
    return x + dr.textlength(s, font=f) / K


def leader(x0: float, x1: float, y: float, pitch: float = 6.0) -> None:
    x = x0
    while x <= x1:
        dr.rectangle([x * K, (y - 1.2) * K, (x + 1.2) * K, y * K], fill=0)
        x += pitch


def rule(x0: float, y0: float, x1: float, y1: float, width: float = 0.8) -> None:
    dr.rectangle([x0 * K, y0 * K, x1 * K, y1 * K] if x1 - x0 > width else [x0 * K, y0 * K, (x0 + width) * K, y1 * K], fill=0)


SIZE = 9
LEFT, LABEL, DESC, LEAD_END = 30, 88, 110, 440
COLS = (448, 470, 532, 560)

text(LEFT, 30, "Form 9000 (2099)", REG(8))
text(530, 30, "Page 2", BOLD(10))
text(LEFT, 48, "Pay-", BOLD(11))
text(LEFT, 60, "ments", BOLD(11))

rows = [(str(n), desc, str(n)) for n, desc in zip(range(38, 54), (
    "Add lines 36 and 37. Enter the total", "Other taxes (attach Form 4970)", "Self-employment tax",
    "Alternative minimum tax", "Recapture taxes (see page 18)", "Social security tax on tip income",
    "Tax on an IRA or a qualified retirement plan", "Add lines 38 through 44. This is your total tax",
    "Federal income tax withheld", "Estimated tax payments", "Earned income credit (see page 20)",
    "Amount paid with extension request", "Excess social security tax withheld", "Credit for federal tax on fuels",
    "Regulated investment company credit", "Add lines 46 through 52. These are your total payments"))]
y = 46
for lab, desc, boxno in rows:
    text(LABEL, y, lab, BOLD(SIZE))
    end = text(DESC, y, desc, REG(SIZE))
    leader(end + 5, LEAD_END, y)
    # 金额栏的行线：格号下面一道横线，连着金额栏的竖线；第 49 行的线紧贴在格号下面，"9"坐在线上，"4"略高、不碰
    if boxno == "49":
        rule(COLS[0], y + 0.2, COLS[3] + 0.8, y + 1.0)
        x4 = text(452, y - 0.8, "4", BOLD(SIZE - 0.5))
        text(x4, y + 0.3, "9", BOLD(SIZE - 0.5))
    else:
        rule(COLS[0], y + 3, COLS[3] + 0.8, y + 3.8)
        text(452, y, boxno, BOLD(SIZE - 0.5))
    y += 14
for x in COLS:
    rule(x, 36, x + 0.8, y)
y += 20

# 签名栏：声明一行，"Date"上面手写的日期，日期下面一行虚点
text(86, y, "Under penalties of perjury, I declare that I have examined this return.", REG(6.5))
yd = y + 20
text(320, yd, "Jan. 1,", HAND(18))
# 扫描下来的碎点：间隔不匀（不是引导点），大半落在手写的这一行里
for x, dy, size in ((292, 0.2, 0.8), (297.5, -0.4, 0.6), (303, 0.6, 0.9), (311, -1.2, 0.7), (318, 0.3, 0.8), (327.5, -0.8, 0.6),
                    (333, 0.5, 1.0), (345.5, -0.2, 0.7), (352, 0.9, 0.6), (358.5, -0.6, 0.9), (367, 0.4, 0.8)):
    dr.rectangle([x * K, (yd + dy) * K, (x + size) * K, (yd + dy + size) * K], fill=0)
text(322, yd + 5.2, "Date", REG(6.5))

# "Preparer's social security no."：上面手写的"salesman"的末笔拖下来，沿着标签的上沿往左，碰着"P"的顶
yp = yd + 40
text(380, yp - 16, "salesman", HAND(18))
text(460, yp, "Preparer's social security no.", REG(6.5))
dr.line([(470 * K, (yp - 15) * K), (461.5 * K, (yp - 4.2) * K)], fill=0, width=round(1.0 * K))

# "ZIP code"后面紧贴着手写的"52400"
yz = yp + 24
xz = text(410, yz, "ZIP code", REG(6.5))
text(xz - 0.6, yz + 1, "52400", HAND(16))

im.convert("1").save(out, "PDF", resolution=DPI)
