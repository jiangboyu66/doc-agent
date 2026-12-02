"""生成测试夹具 definitions-pages.pdf（另传 --long 生成 definitions-pages-long.pdf）：协议的释义条款（虚构公司），两页。
  第 1 页：释义表，词条 105 pt、释义 240 pt 起排；最后一条“Taxes”跨页，本页只有前三行。
  第 2 页：页首是“Taxes”释义的续行（三行；--long 为四行，左栏没有词条），接着六条释义，其中：
          “Transaction / Documents” 词条折行；“United States” or “US” 词条止于释义起点左边不到 1.5 个字宽，与释义连成一块；
          “Warranties” 的释义三行，含带下划线的“Section 5.1”（与同一行的其他字是一个文字项）“Schedule III”。
          下半页是 1.2 定义术语索引：术语 110 pt、条款号 329 pt 起排，21 行——条款号一栏的块起点比释义一栏多。
易错点：1.4.1 只按页上最常见的右栏起点（索引的 329 pt）找释义表，释义那一份从没被看过：第 2 页按双栏切开，
        左栏连排六个词条、右栏连排七段释义（第一段是“Taxes”的续行），六行全部错位，译文一换行两栏各自移动，
        “Warranties”的右边排着别的释义（2026-12-02 认购协议第 12 页）。
标准答案：第 2 页的六条释义是一张无边框表格，一条一行；页首的续行并进第 1 页表格“Taxes”那一格；
        “Section 5.1”带字符下划线（不成为表格后面的一条分隔线）；
        --long 多一行续行，配对不变。"""
import sys
from reportlab.pdfgen import canvas
from reportlab.pdfbase.pdfmetrics import stringWidth

LONG = "--long" in sys.argv
args = [a for a in sys.argv[1:] if a != "--long"]
W, H = 595.0, 842.0
out = args[0] if args else ("definitions-pages-long.pdf" if LONG else "definitions-pages.pdf")
c = canvas.Canvas(out, pagesize=(W, H))
F, FB = "Times-Roman", "Times-Bold"
S, STEP, GAP = 11.5, 13.4, 11.8
TERM_X, MEAN_X = 105.1, 240.4


def top(y: float) -> float:
    """以页面顶端为原点的纵坐标 → PDF 坐标（基线）。"""
    return H - y


def entry(y: float, term: list[str], meaning: list[str]) -> float:
    c.setFont(F, S)
    for k in range(max(len(term), len(meaning))):
        if k < len(term):
            c.drawString(TERM_X, top(y + STEP * k), term[k])
        if k < len(meaning):
            c.drawString(MEAN_X, top(y + STEP * k), meaning[k])
    return y + STEP * max(len(term), len(meaning)) + GAP


# ---- 第 1 页 ----
c.setFont(FB, S)
c.drawString(70.1, top(80), "1.")
c.drawString(TERM_X, top(80), "DEFINITIONS AND INTERPRETATION")
c.setFont(F, S)
c.drawString(70.1, top(106), "1.1.")
c.drawString(TERM_X, top(106), "In this Agreement, the following terms have the following meanings:")
y = 132.0
for term, meaning in [
    (["“Board”"], ["means the board of directors of the Company;"]),
    (["“Business Day”"], ["means a day (other than a Saturday or Sunday) on which", "banks are open for business in Hong Kong;"]),
    (["“Closing Shares”"], ["means the Series B Preferred Shares to be issued to the", "Investors at Closing;"]),
    (["“Group”"], ["means the Company and its Subsidiaries;"]),
    (["“HK$”"], ["means Hong Kong dollars, the lawful currency of Hong Kong;"]),
    (["“Investors”"], ["means the persons listed in Schedule I and their permitted", "transferees;"]),
    (["“Lakeview”"], ["means Lakeview Orchard Holdings Limited, a company", "incorporated in the Cayman Islands;"]),
    (["“Subsidiary”"], ["means, with respect to any person, any other person", "controlled directly or indirectly by that person;"]),
]:
    y = entry(y, term, meaning)
# 跨页的最后一条：本页只有前三行
c.setFont(F, S)
c.drawString(TERM_X, top(y), "“Taxes” or “Taxation”")
for k, line in enumerate(["means and includes all forms of tax, levy, duty, charge,",
                          "impost, fee, deduction or withholding of any nature now or",
                          "hereafter imposed, levied, collected, withheld or assessed"]):
    c.drawString(MEAN_X, top(y + STEP * k), line)
c.drawCentredString(W / 2, top(800), "- 9 -")
c.showPage()

# ---- 第 2 页 ----
c.setFont(F, S)
cont = ["by any governmental authority or other taxing or similar",
        "authority in any part of the world and includes any interest,",
        "additional tax, penalty or other charge payable or claimed in",
        "respect thereof;"]
if not LONG:
    cont = ["by any governmental authority or other taxing or similar",
            "authority in any part of the world and includes any interest,",
            "additional tax, penalty or other charge thereon;"]
y = 92.0
for k, line in enumerate(cont):
    c.drawString(MEAN_X, top(y + STEP * k), line)
y += STEP * len(cont) + GAP
warranties_y = None
for term, meaning in [
    (["“Transaction", "Documents”"], ["means this Agreement, the Shareholders’ Agreement, the", "Registration Rights Agreement and the Indemnification", "Agreement;"]),
    (["“United States” or “US”"], ["means the United States of America;"]),
    (["“US GAAP”"], ["means the generally accepted accounting principles of the", "United States, as amended from time to time;"]),
    (["“US$”"], ["means United States dollars, the lawful currency of the", "United States;"]),
    (["“Warranties”"], ["means the representations and warranties given by the", "Company and the Founders under Section 5.1 and", "Schedule III; and"]),
    (["“Lakeshore”"], ["means Lakeshore Capital Limited, a company established", "under the laws of the British Virgin Islands."]),
]:
    if term == ["“Warranties”"]:
        warranties_y = y
    y = entry(y, term, meaning)
# 条款引用带下划线（一条很扁的填充矩形），只在“Section 5.1”“Schedule III”下面；“Section 5.1”与同一行的其他字是一个文字项
lead = "Company and the Founders under "
x0 = MEAN_X + stringWidth(lead, F, S)
c.rect(x0, top(warranties_y + STEP) - 1.6, stringWidth("Section 5.1", F, S), 0.6, stroke=0, fill=1)
c.rect(MEAN_X, top(warranties_y + 2 * STEP) - 1.6, stringWidth("Schedule III", F, S), 0.6, stroke=0, fill=1)
c.setFont(F, S)
c.drawString(70.1, top(y + 4), "1.2.")
c.drawString(TERM_X, top(y + 4), "The following terms are defined in this Agreement as follows:")
y += 30
c.setFont(FB, S)
c.drawString(110.3, top(y), "Term")
c.drawString(329.3, top(y), "Section No.")
c.setFont(F, S)
y += 20
for term, where in [("“Agreement”", "Preamble"), ("“Amendment”", "Section 14.6"), ("“Auditor”", "Section 3.1(J)"),
                    ("“Benefit Plan”", "Paragraph 15.2 of Schedule III"), ("“Claim”", "Section 9.4"),
                    ("“Claim Notice”", "Section 9.5(A)"), ("“Closing”", "Section 4.1"), ("“Closing Date”", "Section 4.1"),
                    ("“Company”", "Preamble"), ("“Confidential Information”", "Section 10.1"),
                    ("“Conversion Shares”", "Section 5.2(C)"), ("“Disclosure Schedule”", "Section 5.1"),
                    ("“Founders”", "Preamble"), ("“Indemnified Party”", "Section 9.1"), ("“Losses”", "Section 9.1"),
                    ("“Notice”", "Section 12.1"), ("“Purchase Price”", "Section 2.2"), ("“Resolution Period”", "Section 9.5(B)"),
                    ("“Third Party Claim”", "Section 9.5(A)"), ("“Transfer”", "Section 7.2")]:
    c.drawString(110.3, top(y), term)
    c.drawString(329.3, top(y), where)
    y += 14.5
c.drawCentredString(W / 2, top(800), "- 10 -")
c.showPage()
c.save()
print(out, "“United States” or “US” ends at", round(TERM_X + stringWidth("“United States” or “US”", F, S), 1))
