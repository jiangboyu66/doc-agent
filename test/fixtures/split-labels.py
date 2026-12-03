"""生成测试夹具 split-labels.pdf：美式协议的条款排法（虚构内容），US Letter 两页，Times 12 pt。
  条款首行缩进：款号在 108 pt，正文从 144 pt 起排（"(e)⇥All payments …"）；款号、项号叠在一行开头时（"(d)⇥(i)⇥The Purchase
  Price …"）项号在 144 pt、正文在 180 pt；续行都从左边距 72 pt 起排。
  第 1 页：(d)(i) 一段（首行停在 “… by which the Net”，下一行 “Working Capital as reflected …” 从 72 pt 起），几段普通条款，
          页底是 (e) 的前三行，停在 “… together with interest on such amount from”。页脚 “[[2000]]” 和页码。
  第 2 页：页首是 (e) 的续行 “the Closing Date to the date of such payment …”；接着是定义术语索引的最后七条（术语 72 pt、
          条款号 449 pt 起排，表头 “Term / Location”），下面是 “Section 1.3.⇥Other Definitional Provisions …” 标题和
          (a)–(f) 六段条款（正文从 144 pt 起排的行有六行以上）。
易错点（2026-12-03 Project Panther APA）：
  - 首行有两个编号时只把第一个编号后的制表间距当编号间距，第二个之后的当成行内大间距，首行之后的续行另起一段，
    “the Net” 与 “Working Capital …” 分开翻译（“增加额为净”）；
  - 带制表位的段落一律不与下一页的续段合并，(e) 在页首断成两段，“interest” 与它的起算日分开翻译（译文丢了“利息”）；
  - 页上有起点在版心 15%–60% 处的正文行（144 pt）时只试这些起点，条款号一栏（449 pt，版心 80% 处）从没被看过：
    七条索引的术语和条款号各连成一段；
  - 索引之后紧接的标题行被并进最后一条那一格。
标准答案：(d)(i) 是一段，含 “the Net Working Capital as reflected”；(e) 是一段，含 “interest on such amount from the Closing Date”；
        七条索引写成两列表格（表头一行，七条各一行，“Union Contracts | Section 5.18(c)” 是最后一行），
        “Section 1.3.” 标题不在表格里；没有页按双栏切开。"""
import sys

from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas

W, H = 612.0, 792.0
out = sys.argv[1] if len(sys.argv) > 1 else "split-labels.pdf"
c = canvas.Canvas(out, pagesize=(W, H))
F, S, STEP, RIGHT = "Times-Roman", 12, 13.8, 540.0


def top(y: float) -> float:
    return H - y


def wrap(text: str, x0: float) -> list[tuple[float, str]]:
    """按 RIGHT 折行：首行从 x0 起，续行从左边距 72 pt 起。"""
    out, line, x = [], "", x0
    for word in text.split():
        trial = f"{line} {word}".strip()
        if line and x + stringWidth(trial, F, S) > RIGHT:
            out.append((x, line))
            line, x = word, 72.0
        else:
            line = trial
    out.append((x, line))
    return out


def draw(y: float, rows: list[tuple[float, str]], last: bool = True) -> float:
    """两端对齐：除段落末行外，各行的词间距拉到右边界（last=False：这几行之后段落还没完，末行也拉满）。"""
    for k, (x, text) in enumerate(rows):
        t = c.beginText(x, top(y + STEP * k))
        t.setFont(F, S)
        gaps = text.count(" ")
        if gaps and (k < len(rows) - 1 or not last):
            t.setWordSpace((RIGHT - x - stringWidth(text, F, S)) / gaps)
        t.textLine(text)
        c.drawText(t)
    return y + STEP * len(rows)


def clause(y: float, label: str, text: str, x0: float = 144.0) -> float:
    c.setFont(F, S)
    c.drawString(108, top(y), label)
    return draw(y, wrap(text, x0)) + 12


def footer(page: int) -> None:
    c.setFont(F, 10)
    c.drawString(300, top(745), str(page))
    c.drawString(72, top(756), "[[2000]]")


FILLER = ("Each party shall bear its own costs incurred in connection with the matters described in this paragraph, and no "
          "party shall be liable for the costs of the other party except as expressly provided in this Agreement.")
PAYMENT = ("All payments to be made under paragraph (d) will be paid by the party obligated to make such payment to the other "
           "party within ten (10) days after the determination of the Agreed Closing Account, in dollars by wire transfer of "
           "immediately available funds, in accordance with written instructions given by the receiving party, together with "
           "interest on such amount from the Closing Date to the date of such payment, at a rate equal to the Interest Rate on "
           "the Closing Date.")

# 第 1 页
y = 80.0
c.setFont(F, S)
c.drawString(108, top(y), "(d)")
c.drawString(144, top(y), "(i)")
y = draw(y, wrap("The Purchase Price shall be increased by the amount by which the Net Working Capital as reflected in the "
                 "Agreed Closing Account exceeds U.S.$100,000,000 and the Purchase Price shall be decreased by the amount by "
                 "which the Net Working Capital as reflected in the Agreed Closing Account is less than U.S.$100,000,000.", 180.0)) + 12
c.drawString(144, top(y), "(ii)")
y = draw(y, wrap("If the Purchase Price is to be increased, the Buyer shall pay to the Seller the amount of such difference in "
                 "accordance with paragraph (e).", 180.0)) + 12
for label in ("(f)", "(g)", "(h)", "(i)", "(j)", "(k)", "(l)", "(m)", "(n)"):
    y = clause(y, label, FILLER)
# (e)：前几行排在第 1 页页底，其余接到第 2 页页首
rows = wrap(PAYMENT, 144.0)
c.drawString(108, top(y), "(e)")
y = draw(y, rows[:3], last=False)
footer(1)
c.showPage()

# 第 2 页
y = draw(72.0, rows[3:]) + 12
c.setFont(F, S)
index = [("Term", "Location"), ("Base Data", "Section 2.11(a)"), ("Unfunded Liability Disputed Item", "Section 2.11(b)"),
         ("Unfunded Liability Paying Party", "Section 2.11(e)"), ("Unfunded Liability Receiving Party", "Section 2.11(e)"),
         ("Unfunded Liability Resolution Period", "Section 2.11(c)"), ("Unfunded Liability Statement", "Section 2.11(a)"),
         ("Union Contracts", "Section 5.18(c)")]
for term, where in index:
    c.drawString(72, top(y), term)
    c.drawString(449, top(y), where)
    y += STEP
y += 26
c.drawString(72, top(y), "Section 1.3.")
c.drawString(144, top(y), "Other Definitional Provisions and Construction.")
y += STEP + 12
for label in ("(a)", "(b)", "(c)", "(d)", "(e)", "(f)"):
    y = clause(y, label, "Terms defined in the singular shall have a comparable meaning when used in the plural, and vice "
                         "versa, and references to a Person are also to its permitted successors and assigns.")
footer(2)
c.showPage()
c.save()
