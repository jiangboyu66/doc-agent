"""生成测试夹具 cover-center.pdf：英文协议的封面与正文（虚构公司），4 页，A4。
  正文栏：左 70 pt，两端对齐的满行右界 525.7 pt（中线 297.85 pt）。
  第 1 页：封面。右上角靠右的“Execution Copy”（右界 525.7）；按正文栏居中的标题、“AMONG”、三家当事人、
          “– and –”、日期，行长各不相同、中心都在 297.85。
  第 2 页：正文，十几行两端对齐的满行（70–525.7）。反例：
          - 缩进一栏里排满到右界的定义条款行（240.4–525.6）；
          - 通知条款的地址行（245.3 起排，长短不一）：第一行“Simpson & Bartholomew”按撑宽的版心两侧留白只差
            1.3 pt、“Central, Hong Kong”按正文栏相差约 7 pt，都与上下行同起点。
  第 3 页页首：接排第 2 页末定义条款的末行“and the Restated M&A;”（240.4 起排），两侧留白相差不到 1 pt，
          以分号结尾。
  第 3 页：此外一张有框线的表格，右边伸到 542 pt：版心右界被它撑到 542，按版心判断，第 1 页的行既不居中也不靠右。
          反例：表格下面独自一行的说明，两侧留白相差 5 pt。
  第 4 页：附件封面：三行按 288 pt 的中轴居中（另设页边距排的封面，中轴既不是正文栏中线也不是版心中线）；
          反例：签署栏三行同一起点（300 pt）、长短不一。
易错点（2026-11-30 认购协议中译英封面）：版心被第 41 页的表格撑宽，封面居中的行、靠右的“Execution Copy”
  都写成左对齐加左缩进；译文变短变长后“认购协议”“日期：2012 年 1 月 18 日”偏左、“由以下各方订立”偏右。
标准答案：第 1 页各行居中、中轴 297.85 pt（版心不对称时用一侧缩进把中线移过去）；“Execution Copy”靠右、右界 525.7；
  第 4 页三行居中、中轴 288 pt；反例都保持左对齐。"""
import sys
from reportlab.pdfgen import canvas
from reportlab.pdfbase.pdfmetrics import stringWidth

W, H = 595.0, 842.0
L, R = 70.0, 525.7
AXIS = (L + R) / 2
out = sys.argv[1] if len(sys.argv) > 1 else "cover-center.pdf"
c = canvas.Canvas(out, pagesize=(W, H))
F, FB = "Times-Roman", "Times-Bold"


def y(top: float) -> float:
    return H - top


def centred(text: str, top: float, axis: float = AXIS, font: str = FB, size: float = 12) -> None:
    c.setFont(font, size)
    c.drawString(axis - stringWidth(text, font, size) / 2, y(top), text)


def justified(words: list[str], top: float, x0: float = L, x1: float = R, size: float = 12) -> None:
    """一行两端对齐：词间距均分，最后一个词的右端正好落在 x1。"""
    c.setFont(F, size)
    widths = [stringWidth(w, F, size) for w in words]
    gap = (x1 - x0 - sum(widths)) / (len(words) - 1)
    x = x0
    for w, wd in zip(words, widths):
        c.drawString(x, y(top), w)
        x += wd + gap


BODY = ("The Company shall issue and allot to each Investor the number of Series B Preferred Shares set out "
        "opposite its name in Exhibit I at the Subscription Price and on the terms and subject to the conditions "
        "of this Agreement and each Investor shall subscribe for and pay for those shares at the Closing in "
        "immediately available funds to the account designated by the Company in writing not less than five "
        "Business Days before the Closing Date and the Company shall deliver to each Investor a copy of the "
        "register of members certified by its registered office provider showing the Investor as the holder of "
        "the shares so issued free from any Encumbrance together with share certificates in respect of those "
        "shares duly executed on behalf of the Company in accordance with its Memorandum and Articles").split()


def body_lines(start_top: float, n: int, x0: float = L, x1: float = R, offset: int = 0) -> float:
    """n 行两端对齐的满行，每行取够排满的词。"""
    top, k = start_top, offset
    for _ in range(n):
        words, width = [], 0.0
        while True:
            w = BODY[k % len(BODY)]
            add = stringWidth(w, F, 12) + (stringWidth(" ", F, 12) if words else 0)
            if words and width + add > (x1 - x0) * 0.97:
                break
            words.append(w)
            width += add
            k += 1
        justified(words, top, x0, x1)
        top += 13.45
    return top


# 第 1 页：封面
c.setFont(F, 12)
c.drawString(R - stringWidth("Execution Copy", F, 12), y(83), "Execution Copy")
centred("SUBSCRIPTION AGREEMENT", 147)
centred("AMONG", 211)
centred("NORTHWIND EDUCATION GROUP LIMITED", 286)
centred("THE ENTITIES LISTED IN SCHEDULE I-A", 325)
centred("LARKSPUR EDUCATION INVESTMENTS I, L.P.", 363)
centred("– and –", 413)
centred("D. E. SHORE COMPOSITE INVESTMENTS ASIA 8 (CAYMAN) LIMITED", 464)
centred("DATED AS OF JANUARY 18, 2012", 560)
c.showPage()

# 第 2 页：正文与反例
top = body_lines(80, 8)
c.setFont(F, 12)
c.drawString(105.1, y(top + 24), "“Shore-Related")
c.drawString(105.1, y(top + 37.5), "Entities”")
justified("means D. E. Shore Composite Portfolios, L.L.C. (“DESCO".split(), top + 24, 240.4, 525.5)
justified("Composite”), D. E. Shore & Co., L.L.C. (“DESCO LLC”);".split(), top + 37.5, 240.4, 525.6)
justified("D. E. Shore & Co., L.P. (“DESCO LP”); and any entity".split(), top + 51, 240.4, 525.5)
top = body_lines(top + 80, 5, offset=40)
c.setFont(F, 12)
c.drawString(105.1, y(top + 14), "With a copy to:")
for i, line in enumerate(["Simpson & Bartholomew", "35/F, Harbour Tower", "3 Garden Road", "Central, Hong Kong",
                          "+852 2869 7694"]):
    c.drawString(245.3, y(top + 14 + 13.4 * i), line)
top = body_lines(top + 100, 2, offset=60)
c.setFont(F, 12)
c.drawString(105.1, y(top + 24), "“Series B Preferred")
c.drawString(105.1, y(top + 37.5), "Share(s)”")
justified("means the series B preferred share(s) in the capital of".split(), top + 24, 240.4, 525.4)
justified("the Company, each with par value of US$0.01 per share,".split(), top + 37.5, 240.4, 525.4)
justified("and each having the rights as set out in the Shareholders’".split(), top + 51, 240.4, 525.3)
c.showPage()

# 第 3 页：页首接排上一页定义条款的末行（两侧留白相差不到 1 pt，以分号结尾）；右边伸到 542 的表格
c.setFont(F, 12)
c.drawString(240.4, y(70), "and the Restated M&A;")
c.drawString(105.1, y(95), "“Shanghai Aozhan”")
c.drawString(240.4, y(95), "means Shanghai Aozhan Investment Consulting Co., Ltd.")
c.setLineWidth(0.6)
x_cols = [L, 300.0, 542.0]
rows = [120.0, 150.0, 180.0, 210.0]
for yy in rows:
    c.line(x_cols[0], y(yy), x_cols[-1], y(yy))
for xx in x_cols:
    c.line(xx, y(rows[0]), xx, y(rows[-1]))
c.setFont(F, 11)
for i, (a, b) in enumerate([("Investor", "Subscription Price (US$)"), ("Shore Composite", "9,100,000"),
                            ("Larkspur Investments", "300,000")]):
    c.drawString(x_cols[0] + 4, y(rows[i] + 19), a)
    c.drawString(x_cols[1] + 4, y(rows[i] + 19), b)
top = body_lines(250, 6, offset=80)
# 反例：独自一行、不与上下文同起点，两侧留白相差 5 pt（不在 2 pt 以内）
note = "Amounts are stated in United States dollars."
nw = stringWidth(note, F, 12)
c.setFont(F, 12)
c.drawString(L + (R - L - nw - 5) / 2, y(top + 30), note)
body_lines(top + 60, 3, offset=120)
c.showPage()

# 第 4 页：按 288 pt 中轴居中的附件封面；同一起点的签署栏
centred("EXHIBIT A", 150, axis=288.0)
centred("Form of Director Indemnification Agreement", 175, axis=288.0, font=F)
centred("for the Series B Director", 199, axis=288.0, font=F)
c.setFont(F, 12)
for i, line in enumerate(["By: ______________________", "Name: Jane Doe", "Title: Authorised Signatory"]):
    c.drawString(300.0, y(520 + 18 * i), line)
c.showPage()
c.save()
