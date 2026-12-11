"""生成测试夹具 letter-close-columns.pdf：信函式指令最后一页（虚构），A4，Helvetica 10 pt，有文字层。
仿 2026-12-11 会话 0ed9a68d 的 Bank Leumi 销户指示第 11 页：
  - 正文两栏，左栏 x=43（条款号）/ 61（正文），右栏 x=316 / 334，行距 12 pt；
  - 左栏最后一条（第 19 条）的话没说完（"… in connection with our accounts after the closure"），接到右栏顶上的
    "thereof will be our last address …"（小写开头）；右栏接着排第 20–22 条，比左栏短；
  - 两栏之下、在左栏范围里（x=43）隔一个空行的 "Yours faithfully,"，与正文同一字号；
  - 再下面是用线画的签署表（Name / I.D. Number / Signature / Date，跨过栏间距），页底有表单号与页码。
另有第 2 页作对照：两栏正文，左栏末尾一段以句号收尾、下面隔一个空行还有左栏的一段（比右栏低）——这一段仍在左栏，按栏读。
标准答案（--mode flow）：
  - 第 1 页 "Yours faithfully," 在第 22 条之后（两栏之后），不在第 19 条与右栏的 "thereof …" 之间；
    第 19 条正文 "The address to which … after the closure thereof will be our last address …" 是一段；
  - 第 2 页左栏末尾那一段（"Final left paragraph …"）在右栏之前，与 1.4.22 相同。
用法：python letter-close-columns.py [输出路径]（需要 reportlab）"""
import sys
from reportlab.pdfgen import canvas
from reportlab.pdfbase.pdfmetrics import stringWidth

W, H = 595.3, 841.9
F, S, LEAD = "Helvetica", 10.0, 12.0
L0, L1, LR = 43, 61, 296
R0, R1, RR = 316, 334, 552
out = sys.argv[1] if len(sys.argv) > 1 else "letter-close-columns.pdf"
c = canvas.Canvas(out, pagesize=(W, H))


def line(x: float, top: float, s: str, x1: float = 0) -> None:
    """一行文字，基线在页顶往下 top 处；给了 x1 就两端对齐（末行不给）。"""
    c.setFont(F, S)
    words = s.split()
    if not x1 or len(words) < 2:
        c.drawString(x, H - top, s)
        return
    gap = (x1 - x - sum(stringWidth(w, F, S) for w in words)) / (len(words) - 1)
    at = x
    for w in words:
        c.drawString(at, H - top, w)
        at += stringWidth(w, F, S) + gap


def para(x: float, right: float, top: float, words: str) -> float:
    """两端对齐的一段，返回下一行的基线位置。"""
    rows, cur = [], []
    for w in words.split():
        if cur and stringWidth(" ".join(cur + [w]), F, S) > right - x:
            rows.append(cur)
            cur = []
        cur.append(w)
    rows.append(cur)
    for k, row in enumerate(rows):
        line(x, top + k * LEAD, " ".join(row), right if k < len(rows) - 1 else 0)
    return top + len(rows) * LEAD


def heading(x: float, top: float, number: str, title: str) -> float:
    c.setFont(F, S)
    c.drawString(x, H - top, number + " ")
    at = x + stringWidth(number + " ", F, S)
    c.drawString(at, H - top, title)
    c.setLineWidth(0.5)
    c.line(at, H - top - 1.5, at + stringWidth(title, F, S), H - top - 1.5)
    return top + LEAD


def footer(page: str) -> None:
    c.setFont(F, 9)
    c.drawString(70, 20, "51.60")
    c.drawString(293, 19, page)
    c.drawString(511, 20, "609-05")


# 第 1 页：左栏到第 19 条，话接到右栏；右栏第 20–22 条；两栏之下 "Yours faithfully," 和签署表
top = 70
top = heading(L0, top, "17.", "Debits that Have Not Yet Been Recorded")
top = para(L1, LR, top, "We will monitor the activity in our accounts up to the closure date and notify you of any unusual "
           "operation. Certain commissions in connection with the transfer will be charged on the date of expiry of the "
           "transition period.")
top = para(L1, LR, top, "We instruct you to debit our accounts with charges, commissions, management fees, interest and costs "
           "which shall accrue in our accounts, and with all commissions in connection with the transfer of the activity "
           "and the closure of our accounts. We are aware that our accounts will not be closed so long as all the debts "
           "and obligations in our accounts have not been discharged.")
top = heading(L0, top, "18.", "Debits and Credits after the Closure Date")
top = para(L1, LR, top, "We will ensure that no amount be credited and/or debited to our accounts from any entity whatsoever "
           "after the closure date. In any case, credits and/or debits which are received after the closure date will be "
           "returned to that entity marked “account closed”.")
top = heading(L0, top, "19.", "Address for Delivery of Notices")
line(L1, top, "The address to which any notices will be sent in")
line(L1, top + LEAD, "connection with our accounts after the closure")
left_bottom = top + LEAD

rt = 70
rt = para(R1, RR, rt, "thereof will be our last address recorded in the Bank’s records. It is clarified that this clause "
          "does not impose upon you to send any notices whatsoever.")
rt = heading(R0, rt, "20.", "Disclosure of Information")
rt = para(R1, RR, rt, "We hereby confirm that you shall be entitled to give the transferee bank, at its request, particulars, "
          "data and information of any nature whatsoever concerning our accounts, upon presentation of an appropriate "
          "power of attorney signed by us.")
rt = heading(R0, rt, "21.", "Changing the Details of the Transferee Account")
rt = para(R1, RR, rt, "We are aware that we are responsible for updating you as to changes in the details of the transferee "
          "account.")
rt = heading(R0, rt, "22.", "Miscellaneous")
rt = para(R1, RR, rt, "All the confirmations and instructions given by us in this document are given jointly and severally.")
assert rt < left_bottom, (rt, left_bottom)

yours = left_bottom + 2 * LEAD
line(L0, yours, "Yours faithfully,")
# 签署表：四列、三行，用线画，跨过栏间距
t0 = yours + 22
cols = [40, 146, 252, 358, 462]
rows = [t0, t0 + 14, t0 + 28, t0 + 42]
c.setLineWidth(0.5)
for x in cols:
    c.line(x, H - rows[0], x, H - rows[-1])
for r in rows:
    c.line(cols[0], H - r, cols[-1], H - r)
c.setFont(F, 9)
for x, label in zip(cols, ["Name", "I.D. Number", "Signature", "Date"]):
    c.drawString(x + 3, H - rows[0] - 10, label)
c.drawString(cols[0] + 3, H - rows[1] - 10, "Ari Example")
c.drawString(cols[1] + 18, H - rows[1] - 10, "000000000")
c.drawString(cols[3] + 18, H - rows[1] - 10, "29/10/26")
footer("11")
c.showPage()

# 第 2 页（对照）：左栏末尾一段以句号收尾，隔一个空行还有一段左栏正文，低于右栏末行——仍按栏读
top = 70
top = para(L1, LR, top, "The customer may at any time ask the Bank for a statement of the accounts. The Bank shall send the "
           "statement to the last address recorded in its records within a reasonable time after the request is received.")
top = para(L1, LR, top, "Any statement sent by the Bank shall be deemed correct unless the customer objects to it in writing "
           "within thirty days after it was sent.")
top += LEAD
para(L1, LR, top, "Final left paragraph: fees charged for statements are those published in the Bank’s tariff "
     "from time to time.")
rt = 70
rt = para(R1, RR, rt, "The Bank may correct an error in a statement at any time, and the customer shall return any amount "
          "credited to the accounts by mistake.")
footer("12")
c.showPage()
c.save()
