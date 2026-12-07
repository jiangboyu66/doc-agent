"""生成测试夹具 fill-lines-text.pdf：保密协议开头一页（虚构），Letter，Helvetica 10.5 pt，有文字层。
仿 2026-12-07 会话 3cc8c97e 的保密协议（nda2.pdf）：
  - 开头一段按两倍行距排（基线相距 24 pt），首行缩进 0.5 英寸，各行两端对齐；第 2–4 行里的空位是画出来的填写线（文字层里
    没有下划线字符）："______ day of ______, ______ (the "Effective Date") by and between" / "______ a ______ corporation,
    and" / "______ a ______ corporation,"，最后一行"(collectively, the "Parties" and each individually a "Party")."；
  - 条款 1、2：编号在 0.5 英寸处，正文从 1 英寸处起（中间是制表间距），首行两端对齐排到右边界，续行从左边界起；
    第 2 条第 2 行"state of ______. Neither Party ..."中间一条画出来的填写线；
  - 条款 3：编号的数字是粗体、句点是常规体，分成两个文字片段（仿 2026-12-07 会话 4e39afc1 ON Semiconductor 保密协议第 3 条），
    后面同样隔着制表间距；
  - 签署栏："Name:"、"Title:"后面各一条画到右边界的填写线，行距 20 pt。
标准答案（--mode flow）：
  - 开头一整段，空位是一串下划线字符，随文字排，没有带下边框的空段落；
  - 每条一段："1."、制表符、正文，制表位在 1 英寸（左对齐），没有右对齐制表位；第 2 条是一整段，"state of ____."在段里；
    第 3 条与前两条一样是"3."、制表符、正文；
  - "Name: ____"、"Title: ____"各是一段。
用法：python fill-lines-text.py [输出路径]（需要 reportlab）"""
import sys
from reportlab.pdfgen import canvas
from reportlab.pdfbase.pdfmetrics import stringWidth

W, H = 612.0, 792.0
L, R = 72.0, 540.0
F, FB, S = "Helvetica", "Helvetica-Bold", 10.5
out = sys.argv[1] if len(sys.argv) > 1 else "fill-lines-text.pdf"
c = canvas.Canvas(out, pagesize=(W, H))


def y(top: float) -> float:
    return H - top


def rule(x0: float, x1: float, base: float) -> None:
    """填写线：基线下 1.2 pt、0.75 pt 粗的一条线（Word 的下划线制表符打印成 PDF 时画出的线）。"""
    c.setLineWidth(0.75)
    c.line(x0, y(base) - 1.2, x1, y(base) - 1.2)


def justified(items: list, x0: float, x1: float, base: float) -> None:
    """一行两端对齐：items 是 (文字, 字体) 或 ("RULE", 宽度)；词与词之间平均分配多出来的空白（填写线前后不加空）。"""
    words = []
    for it in items:
        if it[0] == "RULE":
            words.append(it)
        else:
            text, font = it
            words.extend((w, font) for w in text.split(" ") if w)
    width = sum(it[1] if it[0] == "RULE" else stringWidth(it[0], it[1], S) for it in words)
    gaps = [i for i in range(1, len(words)) if not (words[i - 1][0] == "RULE" and words[i][0] in ("day", ",", "a", "corporation,"))]
    extra = (x1 - x0 - width) / max(1, len(gaps)) if x1 else stringWidth(" ", F, S)
    x = x0
    for i, it in enumerate(words):
        if i in gaps:
            x += extra
        if it[0] == "RULE":
            rule(x, x + it[1], base)
            x += it[1]
        else:
            c.setFont(it[1], S)
            c.drawString(x, y(base), it[0])
            x += stringWidth(it[0], it[1], S)


c.setFont(FB, S)
c.drawCentredString(W / 2, y(80), "CONFIDENTIALITY AND NON-DISCLOSURE AGREEMENT")
# 开头一段：两倍行距
justified([("THIS CONFIDENTIALITY AGREEMENT", FB), ("(the “Agreement”) is made and entered into this", F)], L + 36, R, 110)
justified([("RULE", 70), ("day of", F), ("RULE", 110), (",", F), ("RULE", 60), ("(the “Effective Date”) by and between", F)], L, R, 134)
justified([("RULE", 220), ("a", F), ("RULE", 150), ("corporation, and", F)], L, R, 158)
justified([("RULE", 220), ("a", F), ("RULE", 150), ("corporation,", F)], L, 0, 182)
c.setFont(F, S)
c.drawString(L, y(206), "(collectively, the “Parties” and each individually a “Party”).")
# 条款：编号 0.5 英寸、正文 1 英寸
c.setFont(FB, S)
c.drawString(L + 36, y(236), "1.")
justified([("The Parties shall use reasonable efforts to maintain the confidentiality of the", F)], L + 72, R, 236)
justified([("information and materials of the other Party, whether oral, written or in any form whatsoever,", F)], L, R, 248)
c.setFont(F, S)
c.drawString(L, y(260), "that may reasonably be understood to be confidential.")
c.setFont(FB, S)
c.drawString(L + 36, y(284), "2.")
justified([("This Agreement is to be governed by and construed in accordance with the laws of the", F)], L + 72, R, 284)
justified([("state of", F), ("RULE", 90), (". Neither Party shall be deemed to waive any of its rights, powers or", F)], L, R, 296)
c.setFont(F, S)
c.drawString(L, y(308), "remedies hereunder unless such waiver is in writing and signed by said Party.")
c.setFont(FB, S)
c.drawString(L + 36, y(332), "3")
c.setFont(F, S)
c.drawString(L + 36 + stringWidth("3", FB, S), y(332), ".")
justified([("Each Party may retain one archival copy of the Confidential Information to be used only in", F)], L + 72, R, 332)
c.drawString(L, y(344), "resolving a dispute concerning this Agreement.")
# 签署栏
c.drawString(L, y(380), "Name:")
rule(L + 40, R, 380)
c.drawString(L, y(400), "Title:")
rule(L + 40, R, 400)
c.showPage()
c.save()
