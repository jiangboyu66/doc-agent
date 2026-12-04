"""生成测试夹具 scan-line-form-2.pdf：逐行填写的税表一页（内容虚构），US Letter，一张 200 dpi 的 1 位黑白整页扫描图，没有文字层。
仿 2026-12-04 会话 b5230d7c 的 1988 年 1040 表第 2 页（同 scan-line-form.pdf 的表样，换了几处）：
  - 第 34 行：行号后面三行小标签"Enter the / larger / of:"，右边一个括住三行的大括号"{"，括号里两条"●"开头的说明，第二条
    "(from Schedule A, line 26)."的")"伸下来碰着下一行"check here ▶ ☐"的框角（扫描下来连成一个连通块）；
  - "Check ▶ ☐ if Form 2210 is attached. See page 21. Penalty: $"一行，框比字高；
  - 页底两行通栏的声明，下面隔开一点、居中的小字"Date"与右边的"Your occupation"，再下面手写的日期、职业；
  - "Spouse's occupation"左边一道短竖线（格的边），手写的一笔从标签那一行伸下来碰着它。
标准答案（--mode flow --scan-blocks）：括号左边三行标签一块，括号右边两条说明各是一块，"line 26)."的")"在第二条说明的块里，框不
单成一块；"Check"一行的字号不比别的说明行大；声明一块两行，"Date""Your occupation"各是一块；碰着竖线的手写笔画留在底图上。
用法：python scan-line-form-2.py [输出路径]（需要 Pillow；字体用 DejaVu Sans）"""
import sys

from PIL import Image, ImageDraw, ImageFont

W, H = 612.0, 792.0
DPI = 200
K = DPI / 72
PW, PH = round(W * K), round(H * K)
FONTS = "/usr/share/fonts/truetype/dejavu/"
out = sys.argv[1] if len(sys.argv) > 1 else "scan-line-form-2.pdf"

im = Image.new("L", (PW, PH), 255)
dr = ImageDraw.Draw(im)


def font(name: str, size: float) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(FONTS + name, round(size * K))


REG, BOLD, HAND = (lambda s: font("DejaVuSans.ttf", s)), (lambda s: font("DejaVuSans-Bold.ttf", s)), (lambda s: font("DejaVuSans-Oblique.ttf", s))


def text(x: float, y: float, s: str, f: ImageFont.FreeTypeFont) -> float:
    """Draws s with its baseline at y (pt); returns the x (pt) where it ends."""
    dr.text((x * K, y * K), s, fill=0, font=f, anchor="ls")
    return x + dr.textlength(s, font=f) / K


def box(x: float, y: float, size: float = 6.5) -> float:
    dr.rectangle([x * K, (y - size) * K, (x + size) * K, y * K], outline=0, width=max(1, round(0.6 * K)))
    return x + size


def leader(x0: float, x1: float, y: float, pitch: float = 6.0) -> None:
    x = x0
    while x <= x1:
        dr.rectangle([x * K, (y - 1.2) * K, (x + 1.2) * K, y * K], fill=0)
        x += pitch


def arrow(x: float, y: float) -> float:
    dr.polygon([(x * K, (y - 6) * K), (x * K, y * K), ((x + 5.5) * K, (y - 3) * K)], fill=0)
    return x + 5.5


def bullet(x: float, y: float) -> float:
    dr.ellipse([x * K, (y - 5.2) * K, (x + 4) * K, (y - 1.2) * K], fill=0)
    return x + 4


SIZE = 9
LEFT, LABEL, DESC, LEAD_END = 30, 88, 110, 440
COLS = (448, 470, 532, 560)

text(LEFT, 30, "Form 9000 (2099)", REG(8))
text(530, 30, "Page 2", BOLD(10))

rows = [
    ("29", "Check if:", "9"),
    ("30", "Amount from line 29 (adjusted income)", "10"),
    ("31", "Subtract line 30 from line 29. Enter the result here", "11"),
    ("32", "Multiply $2,000 by the number of exemptions claimed", "12"),
    ("33", "Taxable income. Subtract line 32 from line 31", "13"),
]
y = 46
for lab, desc, boxno in rows:
    text(LABEL, y, lab, BOLD(SIZE))
    end = text(DESC, y, desc, REG(SIZE))
    if lab == "29":
        # 单独的勾选框：本页的勾选框多大，按它们量
        for name in ("You were 65 or older", "Blind", "Spouse was 65 or older"):
            end = box(end + 5, y + 1, 10)
            end = text(end + 3, y, name, REG(SIZE))
    leader(end + 5, LEAD_END, y)
    text(452, y, boxno, BOLD(SIZE - 0.5))
    y += 14

# 第 34 行：三行小标签、大括号、两条"●"说明，")"碰着下一行的框
y34 = y
text(LABEL, y34, "34", BOLD(SIZE))
text(DESC, y34, "Enter the", REG(SIZE))
text(DESC, y34 + 9, "larger", BOLD(SIZE))
text(DESC, y34 + 18, "of:", REG(SIZE))
# 大括号：细细的一笔，4 pt 宽、30 pt 高（字体里的"{"按 30 pt 排太粗）
bt, bb, bxl = y34 - 8, y34 + 20, 158
dr.line([((bxl + 4) * K, bt * K), ((bxl + 2) * K, (bt + 1.5) * K), ((bxl + 2) * K, ((bt + bb) / 2 - 2) * K),
         (bxl * K, ((bt + bb) / 2) * K), ((bxl + 2) * K, ((bt + bb) / 2 + 2) * K), ((bxl + 2) * K, (bb - 1.5) * K),
         ((bxl + 4) * K, bb * K)], fill=0, width=round(0.9 * K), joint="curve")
x = bullet(170, y34)
text(x + 4, y34, "Your standard deduction (from page 17), OR", REG(SIZE))
x = bullet(170, y34 + 9)
x26 = text(x + 4, y34 + 9, "Your itemized deductions (from Schedule A, line 26", REG(SIZE))
end = text(x26, y34 + 9, ").", REG(SIZE))
paren = dr.textlength(")", font=REG(SIZE)) / K
bx = x26 + 0.5 * paren
xe = text(178, y34 + 18, "If you itemize, attach Schedule A and check here", REG(SIZE))
arrow(bx - 9, y34 + 18)
box(bx, y34 + 20.5, 10)
# 扫描下来")"的下沿与框的左上角连在一起
dr.rectangle([(bx - 0.2) * K, (y34 + 10.4) * K, (bx + 0.8) * K, (y34 + 12.6) * K], fill=0)
leader(end + 8, LEAD_END, y34 + 9)
text(452, y34 + 9, "14", BOLD(SIZE - 0.5))
y = y34 + 36

more = [
    ("35", "Credit for child and dependent care expenses (attach Form 2441)", "15"),
    ("36", "Credit for the elderly or the disabled (attach Schedule R)", "16"),
    ("37", "Add lines 35 and 36. Enter the total", "17"),
    ("38", "Self-employment tax (attach Schedule SE)", "18"),
    ("39", "Alternative minimum tax (attach Form 6251)", "19"),
    ("40", "Add lines 33 through 39. This is your total tax", "20"),
]
for lab, desc, boxno in more:
    text(LABEL, y, lab, BOLD(SIZE))
    end = text(DESC, y, desc, REG(SIZE))
    leader(end + 5, LEAD_END, y)
    text(452, y, boxno, BOLD(SIZE - 0.5))
    y += 14

# "Check ▶ ☐ if Form 2210 is attached. See page 21. Penalty: $"：框比字高
text(LABEL, y, "41", BOLD(SIZE))
x = text(DESC, y, "Check", REG(SIZE))
x = arrow(x + 4, y)
x = box(x + 4, y + 2.4, 8.8)
x = text(x + 4, y, "if Form 2210 is attached. See page 21.", REG(SIZE))
text(x + 30, y, "Penalty: $", BOLD(SIZE))
for x in COLS:
    dr.rectangle([x * K, 36 * K, (x + 0.8) * K, (y + 20) * K], fill=0)
y += 30

# 分节标题
text(LEFT, 48, "Tax", BOLD(11))
text(LEFT, 60, "Compu-", BOLD(11))
text(LEFT, 72, "tation", BOLD(11))

# 声明两行，下面"Date"（恰在正中）、"Your occupation"，再下面手写
decl = ("Under penalties of perjury, I declare that I have examined this return and accompanying schedules and statements, "
        "and to the best of my knowledge")
text(86, y, decl, REG(6.5))
text(86, y + 7.5, "and belief, they are true, correct, and complete. Declaration of preparer is based on all information "
     "of which he has any knowledge.", REG(6.5))
left, right = 86, 86 + dr.textlength(decl, font=REG(6.5)) / K
date_w = dr.textlength("Date", font=REG(6.5)) / K
yd = y + 18
text((left + right) / 2 - date_w / 2, yd, "Date", REG(6.5))
text(390, yd, "Your occupation", REG(6.5))
text((left + right) / 2 - date_w / 2, yd + 18, "Jan. 1,", HAND(18))
text(390, yd + 18, "insurance salesman", HAND(18))
# 配偶职业：标签左边一道短竖线（格的边），下面手写的"insurance"；手写的一笔从标签那一行伸下来碰着竖线
ys = yd + 34
text(390, ys, "Spouse's occupation", REG(6.5))
dr.rectangle([384 * K, (ys - 8) * K, (384.8) * K, (ys + 22) * K], fill=0)
text(392, ys + 16, "insurance", HAND(18))
dr.line([(385.2 * K, (ys - 2.4) * K), (387.8 * K, (ys + 4.8) * K)], fill=0, width=round(1.6 * K))

im.convert("1").save(out, "PDF", resolution=DPI)
