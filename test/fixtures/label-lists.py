"""生成测试夹具 label-lists.pdf：认购协议附表（虚构公司）的“标签：值”清单和股权表，3 页，A4。
  正文栏：左 70 pt，右界 525.5 pt。
  第 1 页：附表 I-C“公司详情”：居中的标题三行；十条单倍行距的清单（编号 70 pt、标签 102 pt、冒号 228.6 pt、值 250.5 pt
          起排；冒号与值隔 18.6 pt，比 1.5 个字宽远一点），第 5、6、8、9 条的值折成两行（续行从值的起点排），第 6 条的标签
          也折行；第 10 条编号“10.”与标签只隔 18 pt。
  第 2 页：附表 II“子公司清单”：十二条，编号、公司名称、括号里的法域三栏；第 7–12 条名称下一行是括号里的中文名。
  第 3 页：股权表：表头加粗，表头下、小计上、合计上各一条横线；股东名称在 102–260 pt 一栏里折行（“James Tan (options granted”
          / “under 2011 Equity Incentive” / “Plan)”，“Ming Capital Partners EF I” / “Limited”，“Welkin Education Investments” /
          “I, L.P.”），数量、比例只写在名称的第一行。另有居中的标题“SHAREHOLDING STRUCTURE”。
易错点（2026-11-30 认购协议英译中，案例 10）：附表 I-C 标签一栏、值一栏分成两栏排，值都堆在第 10 项下面，“注册办事处”和
  “法定股本”的值并成一段；附表 II 的中文名成了表外的段落；股权表一个名称断成三行三格，各自翻译；从正文左界起排的编号
  清单写成表后把版心往外推，全文居中的标题都成了左对齐。
标准答案：附表 I-C 是十行四列的表（编号｜标签｜冒号｜值），折行的值在本行的格里；附表 II 是十二行三列的表，中文名在名称格里；
  股权表每个股东一行；三页的标题仍居中。"""
import sys
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfgen import canvas

W, H = 595.0, 842.0
L, R = 70.0, 525.5
SIZE, PITCH = 11.5, 13.4
F, FB = "Times-Roman", "Times-Bold"
pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
out = sys.argv[1] if len(sys.argv) > 1 else "label-lists.pdf"
c = canvas.Canvas(out, pagesize=(W, H))


def y(top: float) -> float:
    return H - top


def text(s: str, x: float, top: float, font: str = F, size: float = SIZE) -> None:
    c.setFont(font, size)
    c.drawString(x, y(top), s)


def centred(s: str, top: float, font: str = FB) -> None:
    text(s, (L + R) / 2 - stringWidth(s, font, SIZE) / 2, top, font)


def justified(words: list[str], top: float, x0: float, x1: float = R) -> None:
    widths = [stringWidth(w, F, SIZE) for w in words]
    gap = (x1 - x0 - sum(widths)) / (len(words) - 1)
    x = x0
    for w, wd in zip(words, widths):
        text(w, x, top)
        x += wd + gap


# 第 1 页：附表 I-C
centred("SCHEDULE I-C", 90)
centred("Particulars of the Company", 116)
centred("At the date of signing of this Agreement", 142)
ROWS = [
    (["Name"], ["NIT Education Group Limited"]),
    (["Place of Incorporation"], ["Cayman Islands"]),
    (["Date of Incorporation"], ["January 14, 2010"]),
    (["Company Number"], ["OI-235915"]),
    (["Registered Office"], ["P.O. Box, Walker House, 87 Mary Street, George Town,", "Grand Cayman, KY1-9005, Cayman Islands,"]),
    (["Authorized Share", "Capital"], ["US$1,021,360 divided into 100,000,000 Ordinary Shares", "of US$0.01 each and 2,136,000 Preferred Shares"]),
    (["Issued Share Capital"], ["US$1,021,360"]),
    (["Registered Shareholders"], ["Wholesome Management Limited, Think Best", "Investments Limited and Ming Capital Partners EF I Limited"]),
    (["Directors"], ["Mr. Tan, Mr. Johnny Shan Kong, Mr. Angus P.T. Chen,", "Ms. Liu, and Mr. Kevin Yung"]),
    (["Registered Agent"], ["Walkers Corporate Services Limited"]),
]
top = 170.0
for k, (label, value) in enumerate(ROWS, start=1):
    text(f"{k}.", 70.1, top)
    for j, line in enumerate(label):
        text(line, 101.6, top + j * PITCH)
    text(":", 228.6, top)
    for j, line in enumerate(value):
        if j < len(value) - 1 and len(line) > 40:
            justified(line.split(), top + j * PITCH, 250.5)
        else:
            text(line, 250.5, top + j * PITCH)
    top += PITCH * max(len(label), len(value))
text("- 37 -", W / 2 - 12, 800, size=10)
c.showPage()

# 第 2 页：附表 II
centred("SCHEDULE II", 90)
centred("List of the Company’s Subsidiaries", 116)
SUBS = [("NIT Consulting Limited", "British Virgin Islands", ""), ("NIT Investments Limited", "British Virgin Islands", ""),
        ("NIT Education (Hong Kong) Investment Limited", "Hong Kong", ""),
        ("Australia Educational Development Group Pty. Ltd.", "Australia", ""), ("Australia Chinese Commercial Group Pty. Ltd.", "Australia", ""),
        ("NIT Intelligence Limited", "Hong Kong", ""),
        ("Beijing Hua Ao Ya Investment Consultancy Co., Ltd.", "PRC", "北京华澳亚投资咨询有限公司"),
        ("Aozhan Education Services Ltd.", "PRC", "北京澳展教育科技服务有限公司"),
        ("NIT Intelligence Beijing Limited", "PRC", "爱迪启智(北京)科技有限公司"),
        ("Beijing International School", "PRC", "北京市朝阳区爱迪外国语学校"),
        ("Beijing NIT High School", "PRC", "北京爱迪学校"),
        ("Beijing NIT Kindergarten", "PRC", "北京市朝阳区爱迪幼儿园")]
top = 150.0
for k, (name, where, zh) in enumerate(SUBS, start=1):
    text(f"{k}.", 70.1, top)
    text(name, 101.6, top)
    text(f"({where})", 380.0, top)
    if zh:
        text(f"({zh})", 101.6, top + PITCH, font="STSong-Light", size=10.5)
        top += PITCH
    top += PITCH + 6
text("- 38 -", W / 2 - 12, 800, size=10)
c.showPage()

# 第 3 页：股权表
centred("SHAREHOLDING STRUCTURE", 90)
text("(A)", 70.0, 120)
text("As at the date hereof:", 105.1, 120)
X0, XN, XP, X1 = 102.0, 300.0, 430.0, 525.5
top = 150.0
text("Shareholders", X0, top, FB)
text("No. of Ordinary Shares", XN + 120 - stringWidth("No. of Ordinary Shares", FB, SIZE), top, FB)
text("Share Percentage", X1 - stringWidth("Share Percentage", FB, SIZE), top, FB)
c.setLineWidth(0.6)
c.line(X0, y(top + 3), X1, y(top + 3))
top += PITCH
HOLD = [(["Wholesome Management Ltd."], "10,000,000", "74.16%"),
        (["James Tan (options granted", "under 2011 Equity Incentive", "Plan)"], "539,378", "4.00%"),
        (["Lydia Liu (options granted", "under 2011 Equity Incentive", "Plan)"], "539,377", "4.00%"),
        (["Kevin Yung (options granted", "under 2011 Equity Incentive", "Plan)"], "269,689", "2.00%"),
        (["Think Best Investments Ltd."], "1,068,000", "7.92%"),
        (["Ming Capital Partners EF I", "Limited"], "1,068,000", "7.92%"),
        (["Welkin Education Investments", "I, L.P."], "374,568", "2.63%")]
for name, n, pct in HOLD:
    for j, line in enumerate(name):
        text(line, X0, top + j * PITCH)
    text(n, XN + 120 - stringWidth(n, F, SIZE), top)
    text(pct, X1 - stringWidth(pct, F, SIZE), top)
    top += PITCH * len(name)
c.line(X0, y(top - PITCH + 3), X1, y(top - PITCH + 3))
text("Total", X0, top, FB)
text("13,484,444", XN + 120 - stringWidth("13,484,444", FB, SIZE), top, FB)
text("100%", X1 - stringWidth("100%", FB, SIZE), top, FB)
c.line(X0, y(top + 3), X1, y(top + 3))
text("- 39 -", W / 2 - 12, 800, size=10)
c.showPage()
c.save()
