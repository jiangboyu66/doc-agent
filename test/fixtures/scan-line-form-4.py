"""生成测试夹具 scan-line-form-4.pdf：逐行填写的税表首页（内容虚构），US Letter，一张 200 dpi 的 1 位黑白整页扫描图，没有文字层。
仿 2026-12-06 会话 1fd6a0a8 的 1988 年 1040 表第 1 页（第 2 页调好以后，换成第 1 页版式又乱了）：
  - 竖线被各栏的分隔切成一段段，没有一道过四分之一页高，过百分之十五页高的有四道；
  - 表头特大的"9000"右边两行小字（"Department of the Treasury"、"Individual Income Tax Return"）落在大字的字身里；
  - 报税身份五行：行号与说明之间隔着一个勾选框（第 5 行的打了叉），第 5 行的说明被手写的年份切成两段；
  - 右栏小号粗体的说明"No. of boxes / checked on 6a"：第一行的"N"与第二行的"c"由一笔连成一个连通块；
  - 表格框（横线连着竖线的一个大连通块）里第 23 行"far right column"的"g"、"through"的"g"降部碰着下面的横线；
  - 受抚养人表的最后一栏（"Months / lived here"、手写的"10"）与右栏左对齐的几行说明（"No. of your / children on 6c / who:"、
    "● lived with you"……）同一行，表最后一栏的左边线连着各行横线，"lived"的"l"贴着它；"● lived with you"后面是填写线，
    线上手写的"2"；左栏大号粗体的分节标题"Adjustments / to Income"，"j"的降部连着下一行的"I"；
  - 第 23 行"your"底下是格子"24"，格子的右边线从下面顶到横线上，交点就在"y"的降部左边，交点右边几 pt 横线的上半截断开一道；
    隔着十来 pt，中间没有竖线。
标准答案（--mode flow --scan-blocks）：整页按表单拆块；"9000"一块，两行小字另成一块；报税身份每行的行号单独一块，说明各成
一块，第 5 行两段说明是一块、不并进第 4 行；"No. of boxes checked on 6a"一块，不记 touched，没有按手写算的块；第 23 行整行
一块（"right"的"ght"、"through"的"gh"在块里）；右栏的"● didn't live with"不与左边手写的"10"并块，"Months"表头不与右栏的
说明并块；"lived"在表头的块里；"● lived with you"的块不带手写的"2"；"Adjustments / to Income"一块、不是手写；
第 23 行的"your"进块（底图上不留）。
用法：python scan-line-form-4.py [输出路径]（需要 Pillow；字体用 DejaVu Sans）"""
import sys

from PIL import Image, ImageDraw, ImageFont

W, H = 612.0, 792.0
DPI = 200
K = DPI / 72
PW, PH = round(W * K), round(H * K)
FONTS = "/usr/share/fonts/truetype/dejavu/"
out = sys.argv[1] if len(sys.argv) > 1 else "scan-line-form-4.pdf"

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


def hrule(x0: float, x1: float, y: float, width: float = 0.8) -> None:
    dr.rectangle([x0 * K, y * K, x1 * K, (y + width) * K], fill=0)


def vrule(x: float, y0: float, y1: float, width: float = 0.8) -> None:
    dr.rectangle([x * K, y0 * K, (x + width) * K, y1 * K], fill=0)


def box(x: float, y: float, s: float = 7.0, checked: bool = False) -> None:
    dr.rectangle([x * K, (y - s) * K, (x + s) * K, y * K], outline=0, width=round(0.7 * K))
    if checked:
        dr.line([((x - 0.5) * K, (y - s - 2.5) * K), ((x + s + 0.5) * K, (y + 0.5) * K)], fill=0, width=round(1.2 * K))
        dr.line([((x + s + 1) * K, (y - s - 2) * K), ((x - 0.5) * K, (y + 0.5) * K)], fill=0, width=round(1.2 * K))


SIZE = 8

# 表头：特大的"9000"，右边两行小字落在它的字身里
x = text(30, 46, "9000", BOLD(30))
text(x + 8, 32, "Department of the Treasury", REG(6.5))
text(x + 8, 42, "Individual Income Tax Return", BOLD(8))
hrule(30, 585.8, 52)

# 报税身份：行号、勾选框（第 5 行的打了叉）、说明；第 5 行下面的横线连着左右两道竖线，"Qualifying"的"g"、"(year"的"("碰着它
y = 70
status = ("Single", "Married filing joint return (even if only one had income)", "Married filing separate return",
          "Head of household (with qualifying person). (See page 7.)", "Qualifying widow(er) with dependent child (year spouse died)")
for n, desc in enumerate(status, 1):
    text(60, y, str(n), BOLD(SIZE))
    box(70, y, checked=(n == 5))
    text(110, y, desc, REG(SIZE))
    if n == 4:
        text(110, y + 10, "If the qualifying person is your child, enter the name here.", REG(SIZE))
        y += 10
    y += 14
y5 = y - 14
hrule(30, 585.8, y5 + 1.6, 1.0)

# 引导点的说明行（表单的标志）：六行，右边是格号
for k in range(6):
    yy = y + 8 + 12 * k
    end = text(110, yy, ("Wages, salaries, tips, etc.", "Taxable interest income", "Dividend income", "Taxable refunds of state taxes",
                         "Alimony received", "Business income or (loss)")[k], REG(SIZE))
    leader(end + 6, 440, yy)
    text(452, yy, str(7 + k), BOLD(SIZE))
y += 8 + 12 * 6

# 竖线：页的左右两边、金额栏左边各一道，都被分隔切成两段，每段过百分之十五页高、不过四分之一页高
for xv, y0 in ((30, 52), (585, 52), (560, 52)):
    vrule(xv, y0, y0 + 0.18 * H)
    vrule(xv, y0 + 0.18 * H + 6, y0 + 0.36 * H)

# 右栏小号粗体的说明：第一行的"N"与第二行的"c"由一笔连成一个连通块
yr = y + 14
nx = text(470, yr, "N", BOLD(6.5))
text(nx, yr, "o. of boxes", BOLD(6.5))
cx = text(470, yr + 7.5, "c", BOLD(6.5))
text(cx, yr + 7.5, "hecked on 6a", BOLD(6.5))
dr.rectangle([470.4 * K, (yr - 0.5) * K, 471.6 * K, (yr + 4.8) * K], fill=0)
text(470, yr + 15, "and 6b", BOLD(6.5))

# 受抚养人表的最后一栏与右栏：表头"Months / lived here"、手写的月数；右栏左对齐的几行说明，中间没有竖线
yt = yr + 36
text(400, yt, "Months", BOLD(6.5))
text(400, yt + 7.5, "lived here", BOLD(6.5))
hrule(30, 438, yt + 12)
text(405, yt + 24.5, "10", HAND(14))
hrule(30, 438, yt + 26)
text(407, yt + 38, "3", HAND(14))
hrule(30, 438, yt + 40)
# 表最后一栏的左边线连着各行的横线、页边的竖线（整页的框），"lived"的"l"贴着这条竖线
lx = 400 + 0.25
vrule(lx - 1.0, yt - 9, yt + 40.8, 1.0)
for k, s in enumerate(("No. of your", "children on 6c", "who:", "\u25cf lived with you", "\u25cf didn't live with", "you due to divorce")):
    text(446, yt + 7.5 * k + (4 if k >= 3 else 0), s, BOLD(6.5))
# "● lived with you"后面的填写线，线上手写的"2"
yl = yt + 7.5 * 3 + 4
hrule(520, 548, yl + 1, 0.8)
text(527, yl + 0.5, "2", HAND(13))

# 左栏大号粗体的分节标题两行，上一行"Adjustments"的"j"的降部连着下一行"Income"的"I"
ya = yt + 95
xa = text(40, ya, "Ad", BOLD(11))
text(xa, ya, "justments", BOLD(11))
xt = text(40, ya + 12, "to ", BOLD(11))
text(xt, ya + 12, "Income", BOLD(11))
# "j"的竖笔（起点右边 1.1–2.5 pt）往下接到"I"的顶上
jx = xa + 1.4
dr.rectangle([jx * K, (ya + 1.0) * K, (jx + 1.0) * K, (ya + 5.0) * K], fill=0)

# 表格框：横线连着竖线，第 23 行"right""through"的"g"降部碰着下面的横线
yf = 600
vrule(100, yf - 40, yf + 60)
vrule(560, yf - 40, yf + 60)
hrule(100, 560.8, yf - 40)
text(110, yf - 22, "Other income (list type and amount)", REG(SIZE))
leader(260, 440, yf - 22)
y23 = yf - 8
# "your"是粗体，几个字母挨在一起连成一块（扫描洇开），坐在下面的横线上
xy = text(110, y23, "Add the amounts shown in the far right column for lines 7 through 22. This is ", REG(SIZE))
x = xy
for ch in "your":
    text(x, y23 + 1.4, ch, BOLD(SIZE))
    x += dr.textlength(ch, font=BOLD(SIZE)) / K - 0.9
text(x + 2.2, y23, "total income", BOLD(SIZE))
hrule(100, 560.8, y23 + 1.3, 1.0)
# "your"底下的格子（"24"）：右边线从下面顶到这条横线上，交点就在"y"的降部左边；交点右边几 pt 横线的上半截断开一道（扫描掉的点，下半截连着）
vrule(xy - 14, y23 + 1.3, y23 + 14)
vrule(xy - 0.6, y23 + 1.3, y23 + 14)
text(xy - 11, y23 + 11, "24", BOLD(7))
gx = round((xy + 5.5) * K)
dr.rectangle([gx, round((y23 + 1.2) * K), gx + 1, round((y23 + 1.3) * K) + 1], fill=255)
text(110, yf + 14, "Reimbursed employee business expenses", REG(SIZE))
hrule(100, 560.8, yf + 60)

im.convert("1").save(out, "PDF", resolution=DPI)
