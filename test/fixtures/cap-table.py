"""生成测试夹具 cap-table.pdf：股权表（虚构股东）里只有名称一栏有字的行，1 页，A4。
  表头加粗，表头下、合计上下各一条横线；名称一栏从 102 pt 起排，数量右对齐到 420 pt，比例右对齐到 525.5 pt；单倍行距 13.4 pt。
  名称一栏最宽的一行是“Welkin Education Investments”（栏宽由它决定）。逐行：
    Alpha Holdings｜7,000,000｜70.00%
    eBay｜空｜空                          独立的股东，没有数量（小写起头；“eBay”放得进上一行，不是折行）
    Kevin Yung (options granted / under 2011 Equity / Incentive Plan, vesting / shares)｜269,689｜2.70%   名称折成四行
    Subtotal｜7,269,689
    No. of Series A Preferred Shares      居中在数量一栏上方的分组表头，紧跟在小计的数字下面
    D. E. Shaw Composite / Investments Asia 8 (Cayman) / Limited｜2,621,976｜26.22%   首行放不下“Investments”才折行
    Sigma Education Holdings｜100,000｜1.00%
    Beta Growth｜空｜空                   独立的股东，没有数量（大写起头；“Beta”放不进上一行，但上一行不缺什么）
    Welkin Education Investments / I, L.P.｜8,689｜0.08%
    Total｜10,000,000｜100%
易错点（2026-12-01 复核案例 10 修复）：只凭小写起头把“eBay”并进“Alpha Holdings”，数量 7,000,000 归到“Alpha Holdings eBay”名下；
  名称跨四行时第四行“shares)”单独留成一行；小计的数字和下一组的表头挤在一格。
标准答案：上面每一项各占一行（共 10 行，不含表头），名称、数量、比例在同一行；“eBay”“Beta Growth”各自一行、数量为空。"""
import sys
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas

W, H = 595.0, 842.0
SIZE, PITCH = 11.5, 13.4
F, FB = "Times-Roman", "Times-Bold"
out = sys.argv[1] if len(sys.argv) > 1 else "cap-table.pdf"
c = canvas.Canvas(out, pagesize=(W, H))
X0, XN, X1 = 102.0, 420.0, 525.5


def y(top: float) -> float:
    return H - top


def text(s: str, x: float, top: float, font: str = F, size: float = SIZE) -> None:
    c.setFont(font, size)
    c.drawString(x, y(top), s)


def right(s: str, x: float, top: float, font: str = F) -> None:
    text(s, x - stringWidth(s, font, SIZE), top, font)


HOLD = [(["Alpha Holdings"], "7,000,000", "70.00%"),
        (["eBay"], "", ""),
        (["Kevin Yung (options granted", "under 2011 Equity", "Incentive Plan, vesting", "shares)"], "269,689", "2.70%"),
        (["Subtotal"], "7,269,689", ""),
        ("HEADER", "No. of Series A Preferred Shares", ""),
        (["D. E. Shaw Composite", "Investments Asia 8 (Cayman)", "Limited"], "2,621,976", "26.22%"),
        (["Sigma Education Holdings"], "100,000", "1.00%"),
        (["Beta Growth"], "", ""),
        (["Welkin Education Investments", "I, L.P."], "8,689", "0.08%")]

# 栏宽与折行的前提：夹具本身要满足，测试才有意义
widest = max(stringWidth(line, F, SIZE) for name, _, _ in HOLD if name != "HEADER" for line in name)
assert abs(widest - stringWidth("Welkin Education Investments", F, SIZE)) < 0.01, widest
space = stringWidth(" ", F, SIZE)
assert stringWidth("Alpha Holdings eBay", F, SIZE) < widest - SIZE, "eBay 放得进上一行"
assert stringWidth("D. E. Shaw Composite Investments", F, SIZE) > widest + 0.5 * SIZE, "Investments 放不进首行"
assert stringWidth("Sigma Education Holdings Beta", F, SIZE) > widest, "Beta 放不进上一行"
assert X0 + widest + 8 < XN - stringWidth("No. of Series A Preferred Shares", F, SIZE), "分组表头不压到名称一栏"

text("SHAREHOLDING STRUCTURE", 230.0, 90, FB)
top = 130.0
text("Shareholders", X0, top, FB)
right("No. of Ordinary Shares", XN, top, FB)
right("Share Percentage", X1, top, FB)
c.setLineWidth(0.6)
c.line(X0, y(top + 3), X1, y(top + 3))
top += PITCH
for name, n, pct in HOLD:
    if name == "HEADER":
        right(n, XN, top)
        top += PITCH
        continue
    for j, line in enumerate(name):
        text(line, X0, top + j * PITCH)
    if n:
        right(n, XN, top)
    if pct:
        right(pct, X1, top)
    top += PITCH * len(name)
c.line(X0, y(top - PITCH + 3), X1, y(top - PITCH + 3))
text("Total", X0, top, FB)
right("10,000,000", XN, top, FB)
right("100%", X1, top, FB)
c.line(X0, y(top + 3), X1, y(top + 3))
text("- 39 -", W / 2 - 12, 800, size=10)
c.showPage()
c.save()
