"""生成测试夹具 split-clauses.pdf：英文认购协议（虚构公司）跨页、跨行断开的句子，5 页，A4。
  正文栏：左 70 pt，两端对齐的满行右界 525.5 pt；第 5 页一张有框线的表格伸到 556 pt，版心右界被它撑到 556。
  第 1 页：两段正文；页末条款 (E)（编号 105 pt、正文 140.2 pt 悬挂缩进）排满五行，末行两端对齐到 525.5 pt，
          停在“notice to any”。
  第 2 页页首：(E) 的续行“third parties (including Governmental Approvals) …”（140.2 起排）。
          此外：页末条款 (F) 的末行排满到 525.5、以句号结尾；页末一段不缩进的正文，末行排满、停在“the”。
  第 3 页页首：新条款 (G)（不能并进 (F)）；接着是上一页正文的续行“register of members …”（小写起排）。
  第 3 页：释义表（词条 105 pt、释义 240 pt 起排）：
          - “Golden Apple Project”：词条长，止于约 224 pt，离释义只有 16 pt（不到 1.5 个字宽）；
          - “Intellectual Property Rights”：词条折成两行，第二行“Rights”与释义的第二行同高；释义第二行只有四个词，
            两端对齐后词距拉到二十多 pt；
          - 最后一条“Note Conversion Shares”的释义排到页末、停在“the full”。
  第 4 页页首：上一条释义的末行“principal amount of the Note;”独自一行（240 起排，两侧留白相近）；接着几条释义。
  第 5 页：有框线的表格（伸到 556 pt）和一段正文。
易错点（2026-11-30 认购协议英译中，案例 10）：版心被撑到 556 pt，末行停在正文右界 525.5 的段落被当成没排满，
  跨页的条款在页首断成两段、分开翻译（9.5(C) “within the Resolution Period”挂到后半句，附表 III 2.1 漏了中心语），
  共 12 处；释义表里词条太长、两端对齐拉开词距的两条被拆出表格，一句话断成两三段；跨页的最后一条释义末行
  成了单独一段。
标准答案：(E)、页末正文各与续行合成一段；(F)、(G) 各自成段；释义表每条一行两格，Golden Apple Project、
  Intellectual Property Rights 在表里，释义完整；“principal amount of the Note;”并进上一条释义的格里。"""
import sys
from reportlab.pdfgen import canvas
from reportlab.pdfbase.pdfmetrics import stringWidth

W, H = 595.0, 842.0
L, R = 70.0, 525.5
SIZE, PITCH = 11.5, 13.6
F, FB = "Times-Roman", "Times-Bold"
out = sys.argv[1] if len(sys.argv) > 1 else "split-clauses.pdf"
c = canvas.Canvas(out, pagesize=(W, H))


def y(top: float) -> float:
    return H - top


def text(s: str, x: float, top: float, font: str = F, size: float = SIZE) -> None:
    c.setFont(font, size)
    c.drawString(x, y(top), s)


def justified(words: list[str], top: float, x0: float, x1: float = R, font: str = F) -> None:
    widths = [stringWidth(w, font, SIZE) for w in words]
    gap = (x1 - x0 - sum(widths)) / (len(words) - 1)
    x = x0
    c.setFont(font, SIZE)
    for w, wd in zip(words, widths):
        c.drawString(x, y(top), w)
        x += wd + gap


def wrap(words: list[str], width: float) -> list[list[str]]:
    lines, cur = [], []
    for w in words:
        if cur and stringWidth(" ".join(cur + [w]), F, SIZE) > width:
            lines.append(cur)
            cur = [w]
        else:
            cur.append(w)
    if cur:
        lines.append(cur)
    return lines


def fill(words: list[str], x0: float, after: str) -> list[str]:
    """在词 after 之后补上插入语里的词，直到末行排到行宽的九成以上（末行两端对齐时词距不至于太大）。"""
    at = words.index(after) + 1
    for k in range(len(EXTRA) + 1):
        trial = words[:at] + EXTRA[:k] + words[at:]
        last = wrap(trial, R - x0)[-1]
        if stringWidth(" ".join(last), F, SIZE) >= 0.9 * (R - x0) and len(last) >= 6:
            return trial
    raise ValueError("cannot fill the last line")


EXTRA = ("as the same may be amended, supplemented, restated or otherwise modified from time to time in accordance with "
         "its terms and the terms of the other Transaction Documents to which the Company is a party,").split()


def paragraph(words: list[str], top: float, x0: float = L, first: float | None = None, last_full: bool = False) -> float:
    """排一段：各行两端对齐，末行左对齐（last_full：末行也两端对齐，停在句子中间）。返回下一行的位置。"""
    lines = wrap(words, R - x0)
    for k, ln in enumerate(lines):
        if k < len(lines) - 1 or last_full:
            justified(ln, top, x0)
        else:
            text(" ".join(ln), x0, top)
        top += PITCH
    return top


def clause(label: str, words: list[str], top: float, last_full: bool = False) -> float:
    text(label, 105.1, top)
    return paragraph(words, top, 140.2, last_full=last_full)


def page_number(n: int) -> None:
    text(f"- {n} -", W / 2 - 8, 800, size=10)


BODY = ("The Company shall issue and allot to each Investor the number of Series B Preferred Shares set out opposite its "
        "name in Exhibit I at the Subscription Price and on the terms and subject to the conditions of this Agreement, "
        "and each Investor shall subscribe for and pay for those shares at the Closing.").split()

# 第 1 页
top = 80.0
for _ in range(2):
    top = paragraph(BODY, top) + 12
text("4.2", 70, top, FB)
text("Conditions of the Investors.", 105.1, top, FB)
top += PITCH + 12
for label in ("(A)", "(B)", "(C)", "(D)"):
    top = clause(label, ("the Company shall have delivered to the Investors a certificate signed by a director confirming "
                         "that each of the representations and warranties remains true and accurate in all respects;").split(), top) + 10
E = fill(("the holders of the Series A Preferred Shares shall have delivered to the Investors a copy of their consent to and "
          "approval of the transactions contemplated by this Agreement, and the Company shall have obtained every consent, "
          "approval of, and filing with, and every waiver by or notice to any").split(), 140.2, "Agreement,")
lines = wrap(E, R - 140.2)
top = 790.0 - PITCH * len(lines)
clause("(E)", E, top, last_full=True)
page_number(1)
c.showPage()

# 第 2 页
top = 80.0
top = paragraph("third parties (including Governmental Approvals) necessary to effect the transactions contemplated by the Transaction Documents;".split(), top, 140.2) + 10
for _ in range(3):
    top = paragraph(BODY, top) + 12
F_ = ("the Investors shall have received from counsel to the Company an opinion dated the Closing Date in the form "
      "attached as Exhibit D, addressed to the Investors and covering such matters as they may reasonably request, which "
      "opinion shall be in form and substance satisfactory to the Investors and their counsel at the Closing Date.").split()
# (F) 排在页末，末行排满到 525.5、以句号结尾
F_ = fill(F_, 140.2, "D,")
lines = wrap(F_, R - 140.2)
clause("(F)", F_, 790.0 - PITCH * len(lines), last_full=True)
page_number(2)
c.showPage()

# 第 3 页
top = 80.0
top = clause("(G)", "the Company shall have delivered to the Investors a certified copy of its register of directors;".split(), top) + 10
for _ in range(2):
    top = paragraph(BODY, top) + 12
TAIL = fill(("Each Investor shall be entitled to receive, at the Closing, a copy of the resolutions of the Board approving "
             "this Agreement, a certificate of incumbency of the officers of the Company and a certified copy of the").split(), L, "Agreement,")
lines = wrap(TAIL, R - L)
paragraph(TAIL, 790.0 - PITCH * len(lines), last_full=True)
page_number(3)
c.showPage()

# 第 4 页
top = 80.0
top = paragraph("register of members of the Company as at the Closing Date showing each Investor as the holder of its shares.".split(), top) + 16


def definition(term: list[str], meaning: list[str], top: float, last_full: bool = False) -> float:
    lines = wrap(meaning, R - 240)
    for k, t in enumerate(term):
        text(t, 105, top + k * PITCH)
    for k, ln in enumerate(lines):
        if k < len(lines) - 1 or last_full:
            justified(ln, top + k * PITCH, 240)
        else:
            text(" ".join(ln), 240, top + k * PITCH)
    return top + PITCH * max(len(term), len(lines)) + 12


DEFS = [
    (["“Affiliate”"], "means, with respect to any Person, any other Person that directly or indirectly Controls, is Controlled by or is under common Control with such Person;"),
    (["“Board”"], "means the board of directors of the Company;"),
    (["“Business Day”"], "means any day other than a Saturday, Sunday or a day on which banks in Hong Kong are closed;"),
    (["“Golden Apple Project”"], "means the Golden Apple Center, an education project established by Australian Education Development Group Pty Ltd. and certain other parties;"),
    (["“Governmental", "Authority”"], "means any government or political subdivision, any department, court, tribunal or other instrumentality of any country having competent jurisdiction;"),
    (["“Group”"], "means the Company and its Subsidiaries;"),
]
for term, meaning in DEFS:
    top = definition(term, meaning.split(), top)
# 词条折成两行；释义第二行只有四个词，两端对齐拉开词距
text("“Intellectual Property", 105, top)
text("Rights”", 105, top + PITCH)
justified("means any patents, patent rights and applications therefor,".split(), top, 240)
justified("inventions, discoveries, improvements, concepts,".split(), top + PITCH, 240)
justified("innovations, industrial models, registered and unregistered".split(), top + 2 * PITCH, 240)
text("copyrights and other proprietary information;", 240, top + 3 * PITCH)
top += 4 * PITCH + 12
top = definition(["“Material Contract”"], "means any agreement to which any Group Company is a party involving more than US$100,000;".split(), top)
NOTE = fill("means the Ordinary Shares to be issued to the New Investor under the Note Purchase Agreement resulting from the conversion of the full".split(), 240, "Agreement")
definition(["“Note Conversion", "Shares”"], NOTE, top, last_full=True)
page_number(4)
c.showPage()

# 第 5 页
top = 80.0
text("principal amount of the Note;", 240, top)
top += PITCH + 12
for term, meaning in [
    (["“Person”"], "means any individual, corporation, partnership, trust or other entity;"),
    (["“PRC”"], "means the People’s Republic of China, excluding Hong Kong, Macau and Taiwan;"),
    (["“Series A Preferred", "Shares”"], "means the Series A Preferred Shares of the Company, par value US$0.0001 each;"),
    (["“Subsidiary”"], "means, with respect to any Person, any other Person Controlled by such Person;"),
    (["“Transaction", "Documents”"], "means this Agreement, the Shareholders Agreement and the Restated Articles;"),
]:
    top = definition(term, meaning.split(), top)
page_number(5)
c.showPage()

# 第 6 页：伸到 556 pt 的表格
top = 80.0
top = paragraph(BODY, top) + 16
cols = [70.0, 300.0, 430.0, 556.0]
rows = ["Shareholder", "NORTHWIND EDUCATION GROUP LIMITED", "LARKSPUR INVESTMENTS I, L.P.", "Total"]
c.setLineWidth(0.6)
for k, name in enumerate(rows):
    t = top + k * 20
    c.line(cols[0], y(t), cols[-1], y(t))
    text(name, cols[0] + 4, t + 14)
    text(["Shares", "1,000,000", "500,000", "1,500,000"][k], cols[1] + 4, t + 14)
    text(["Percentage", "66.67%", "33.33%", "100%"][k], cols[2] + 4, t + 14)
bottom = top + len(rows) * 20
c.line(cols[0], y(bottom), cols[-1], y(bottom))
for x in cols:
    c.line(x, y(top), x, y(bottom))
page_number(6)
c.showPage()
c.save()
