"""生成测试夹具 filled-form-columns.pdf：银行销户指令的一页（虚构），A4，Helvetica 10 pt，有文字层。
仿 2026-12-10 会话 8949e9fb 的 Bank Leumi 销户指令（客户在 PDF 上填过的表格）：
  - 填好的值是事后叠印的另一段文字（Helvetica 7–10 pt），压在文字层的一串下划线上，基线比下划线那一行高 1.4–2.7 pt：
    页首 "____ Branch" 上的 "864"、"Date: ____" 上的日期；左栏的银行名称、SWIFT、分行号、账号；
  - 左栏的填写项按两端对齐排：标签之后的一串下划线放不进同一行，标签一行只剩两三个词，词距被拉到几十 pt
    （"Name of Branch:" / "____ No. of" / "Branch: ____"，"Shekel Account No." / "____"）；
    "Foreign Currency Account No." 的线从编号处（比标签靠左）起排；
  - 第 2.1 款：编号 "2.1" 与首词 "We" 之间是一个普通空格（同一个文字片段），续行从编号后的正文处起排（悬挂缩进）；
  - 第 5 条：带下划线的标题，下面接着正文；正文中间一行是手动换行前被拉满的 "transferee account:"（两个词）；
  - 右栏：一段正文、一组填写项 "Type of Deposit Account:" / "____ Model" / "No.: ____ Principal" / "Amount: ____"；
    与左栏第 5 条并排的九行正文与左栏共用一套基线，每行不过 40 个字，多以小写字母开头（1.4.19 当成术语索引写成两列表格）。
标准答案（--mode flow）：
  - 值写在线上：值与它压着的下划线在同一段、同一行，值带下划线；没有只有值的段落，也没有值接在整串下划线之后；
  - 标签行不按制表间距拆开（没有 "Name⇥of⇥Branch:"）；标签单独一行、下一行线上写着值的，标签与线各成一段；
  - 2.1 款首行与续行是一段；第 5 条标题单独一段，正文（连同 "transferee account:" 及其后一行）是一段；
  - 没有表格：两栏不按"术语 … 出处"的索引写成一行一格；右栏的正文是一段，填写项是一段。
用法：python filled-form-columns.py [输出路径]（需要 reportlab）"""
import sys
from reportlab.pdfgen import canvas
from reportlab.pdfbase.pdfmetrics import stringWidth

W, H = 595.3, 841.9
F, S = "Helvetica", 10.0
args = [a for a in sys.argv[1:] if a != "-v"]
out = args[0] if args else "filled-form-columns.pdf"
c = canvas.Canvas(out, pagesize=(W, H))


def y(base: float) -> float:
    return H - base


def text(x: float, base: float, s: str, size: float = S, underline: bool = False) -> float:
    c.setFont(F, size)
    c.drawString(x, y(base), s)
    w = stringWidth(s, F, size)
    if underline:
        c.setLineWidth(0.5)
        c.line(x, y(base) - 1.5, x + w, y(base) - 1.5)
    return x + w


def justified(words: list, x0: float, x1: float, base: float) -> None:
    """一行两端对齐：每个词单独画，多出来的空白平均分到词距里。"""
    width = sum(stringWidth(w, F, S) for w in words)
    gap = (x1 - x0 - width) / max(1, len(words) - 1)
    if "-v" in sys.argv:
        print(f"{gap:6.1f}  {' '.join(words)[:60]}")
    x = x0
    for w in words:
        text(x, base, w)
        x += stringWidth(w, F, S) + gap


def overlay(x: float, base: float, s: str, size: float) -> None:
    """事后叠印在下划线上的填写值（另一段文字，画在最后）。"""
    text(x, base, s, size)


# ---- 页首（单栏） ----
text(42.6, 68, "To:")
text(42.6, 80, "Example Bank Ltd (hereinafter: “the Bank”)")
text(42.6, 92.3, "_" * 19 + " Branch")
text(395.6, 104.3, "Date: " + "_" * 17)
justified(["After", "receiving", "from", "you,", "at", "our", "request,", "detailed", "information", "sheets", "in", "relation", "to", "our", "accounts", "we"], 42.6, 552.7, 122.0)
text(42.6, 134.0, "hereby instruct you to transfer our activity and to close our accounts.")

# ---- 两栏：左栏 60.6–279.6（正文从 78.6 起），右栏 387.7–552.7，基线每行 12 pt ----
L0, LT, LR = 60.6, 78.6, 279.6
R0, RR = 387.7, 552.7
b = 164.0


def row(k: int) -> float:
    return b + 12 * k


# 左栏
text(L0, row(0), "1.")
text(LT, row(0), "The Transferee Account", underline=True)
justified(["Particulars", "of", "the", "account", "to", "which", "our"], LT, LR, row(1))
text(LT, row(2), "activity is to be transferred:")
text(LT, row(3), "Bank:")
text(LT, row(4), "_" * 34)
justified(["Name", "of", "Branch:"], LT, LR, row(6))
justified(["_" * 25, "No.", "of"], LT, LR, row(7))
text(LT, row(8), "Branch: " + "_" * 13)
justified(["Shekel", "Account", "No."], LT, LR, row(9))
text(LT, row(10), "_" * 23)
justified(["Foreign", "Currency", "Account", "No."], LT, LR, row(11))
text(L0, row(12), "_" * 20)
text(LT, row(13), "(the “transferee account”)")
text(L0, row(15), "2.")
text(LT, row(15), "Closing our Accounts", underline=True)
hang = L0 + stringWidth("2.1 ", F, S)
justified(["2.1 We", "hereby", "request", "you", "to", "close", "our"], L0, LR, row(16))
justified(["accounts", "after", "we", "shall", "have", "fully", "and"], hang, LR, row(17))
justified(["accurately", "carried", "out", "all", "the", "actions"], hang, LR, row(18))
justified(["required", "by", "you,", "provided", "that", "all"], hang, LR, row(19))
text(hang, row(20), "acts are done by ____ / ____ / ____.")
text(L0, row(22), "5.")
text(LT, row(22), "Credit Balances in Current Accounts", underline=True)
justified(["Whereas", "it", "has", "been", "proposed", "to", "us"], LT, LR, row(23))
justified(["to", "receive", "the", "balance", "standing", "to"], LT, LR, row(24))
justified(["our", "credit", "by", "a", "bank", "transfer", "to", "the"], LT, LR, row(25))
justified(["transferee", "account:"], LT, LR, row(26))
justified(["If", "by", "the", "date", "of", "expiry", "of", "the", "transition"], LT, LR, row(27))
justified(["period", "we", "shall", "not", "have", "withdrawn", "all"], LT, LR, row(28))
justified(["of", "the", "balance,", "we", "instruct", "you", "to"], LT, LR, row(29))
justified(["transfer", "the", "balances", "to", "the", "transferee"], LT, LR, row(30))
text(LT, row(31), "account.")

# 右栏
justified(["If", "by", "the", "date", "of", "expiry", "of", "the"], R0, RR, row(0))
justified(["transition", "period", "all", "the", "activity", "in"], R0, RR, row(1))
justified(["our", "accounts", "has", "been", "transferred"], R0, RR, row(2))
justified(["and", "all", "of", "the", "acts", "required", "for", "the"], R0, RR, row(3))
justified(["purposes", "of", "the", "transfer", "of", "activity"], R0, RR, row(4))
justified(["have", "been", "fully", "and", "precisely"], R0, RR, row(5))
justified(["carried", "out,", "the", "current", "account", "will"], R0, RR, row(6))
justified(["be", "reclassified", "as", "a", "proceeds"], R0, RR, row(7))
justified(["account", "and", "will", "be", "closed", "on", "the"], R0, RR, row(8))
text(R0, row(9), "postponed closure date.")
justified(["Type", "of", "Deposit", "Account:"], R0, RR, row(11))
justified(["_" * 21, "Model"], R0, RR, row(12))
justified(["No.:", "_" * 12, "Principal"], R0, RR, row(13))
text(R0, row(14), "Amount: " + "_" * 16)
justified(["However,", "all", "is", "subject", "to", "the", "terms"], R0, RR, row(16))
text(R0, row(17), "of the deposit.")
# 与左栏第 5 条同一套基线的九行正文（右栏不过 40 个字一行，多以小写字母开头）；左栏最后一行 "account." 右边没有字
justified(["we", "hereby", "instruct", "you", "to", "cancel", "the"], R0, RR, row(22))
justified(["standing", "orders", "for", "making", "deposits"], R0, RR, row(23))
justified(["to", "the", "deposit", "accounts", "and", "also"], R0, RR, row(24))
justified(["not", "to", "renew", "the", "deposits", "for", "an"], R0, RR, row(25))
justified(["additional", "period,", "and", "to", "withdraw"], R0, RR, row(26))
justified(["the", "balances", "standing", "to", "our", "credit"], R0, RR, row(27))
justified(["in", "the", "deposit", "accounts", "and", "to", "credit"], R0, RR, row(28))
justified(["our", "current", "account", "held", "with", "you"], R0, RR, row(29))
text(R0, row(30), "therewith.")

# ---- 叠印的填写值（Arial/Helvetica 7–10 pt，基线比下划线高 1.4–2.7 pt） ----
overlay(93.5, 90.9, "864", 10)
overlay(432.5, 103.5, "October 29, 2026", 10)
overlay(LT + 2.3, row(4) - 2.1, "BANK OF EXAMPLE (HONG KONG) LIMITED", 8)
overlay(LT + 3.9, row(7) - 2.7, "SWIFT: EXMPHKHHXXX", 7)
overlay(LT + stringWidth("Branch: ", F, S) + 9, row(8) - 2.7, "012", 7)
overlay(LT + 1.5, row(10) - 2.2, "012-875-2-103333-3", 8)
overlay(L0 + 21.5, row(12) - 2.0, "012-875-2-103333-3", 8)
c.save()
