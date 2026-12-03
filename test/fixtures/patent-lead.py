"""生成测试夹具 patent-lead.pdf：国际专利公报的页码结构（6 页，单栏）。
  - 第 1 页：扉页（著录项目、摘要），不印页码，页顶没有页眉。
  - 第 2 页：扉页的续页（指定国、附随公布文件），页顶是正文里的 "WO 2017/000541 A1"，不印页码。
  - 第 3–6 页：说明书，页顶的页眉是 "WO 2017/000541    <页码>    PCT/JP2016/000451"，页码从 1 起：
    印刷页码 = 页序号 - 2，前两页不印，Word 的页码从负数起表示不了。"""
import sys
from reportlab.pdfgen import canvas

W, H = 595.3, 841.9
L, R = 72.0, 523.0
out = sys.argv[1] if len(sys.argv) > 1 else "patent-lead.pdf"
c = canvas.Canvas(out, pagesize=(W, H))
y_ = lambda top: H - top
WORDS = ("the video processing device obtains viewpoint position information of the subject of interest and processes the "
         "input image frames so that the subject is located at a specific position of the output image frame ").split()


def body(top, n, seed, size=11, lead=17.0):
    k = seed
    for i in range(n):
        cur = []
        while True:
            w = WORDS[k % len(WORDS)]
            if cur and c.stringWidth(" ".join(cur + [w]), "Times-Roman", size) > R - L: break
            cur.append(w); k += 1
        t = c.beginText(L, y_(top + i * lead)); t.setFont("Times-Roman", size)
        if i < n - 1: t.setWordSpace((R - L - c.stringWidth(" ".join(cur), "Times-Roman", size)) / max(1, len(cur) - 1))
        t.textLine(" ".join(cur)); c.drawText(t)
    return top + n * lead


# ---- 第 1 页：扉页
c.setFont("Times-Bold", 14); c.drawString(L, y_(90), "(12) INTERNATIONAL APPLICATION PUBLISHED UNDER THE PCT")
c.setFont("Times-Roman", 11)
c.drawString(L, y_(120), "(10) International Publication Number WO 2017/000541 A1")
c.drawString(L, y_(140), "(43) International Publication Date 9 March 2017")
c.drawString(L, y_(160), "(21) International Application Number PCT/JP2016/000451")
c.setFont("Times-Bold", 11); c.drawString(L, y_(200), "(57) Abstract:")
body(220, 34, 0)
c.showPage()

# ---- 第 2 页：续页
c.setFont("Times-Bold", 12); c.drawString(L, y_(60), "WO 2017/000541 A1")
c.setFont("Times-Roman", 11)
c.drawString(L, y_(100), "(84) Designated States: ARIPO (BW, GH, GM, KE, LR, LS, MW, MZ, NA, RW, SD, SL, ST, SZ, TZ),")
c.drawString(L, y_(117), "OAPI (BF, BJ, CF, CG, CI, CM, GA, GN, GQ, GW, KM, ML, MR, NE, SN, TD, TG).")
c.drawString(L, y_(150), "Published:")
c.drawString(L, y_(167), "- with international search report (Art. 21(3))")
c.showPage()

# ---- 第 3–6 页：说明书，页眉印页码 1–4
titles = ["DESCRIPTION", "", "", ""]
for k in range(4):
    c.setFont("Times-Roman", 10)
    c.drawString(L, y_(40), "WO 2017/000541")
    c.drawCentredString(W / 2, y_(40), str(k + 1))
    c.drawRightString(R, y_(40), "PCT/JP2016/000451")
    top = 90
    if titles[k]:
        c.setFont("Times-Bold", 13); c.drawCentredString(W / 2, y_(top), titles[k]); top += 30
    body(top, 36 if k else 34, 7 * k + 3)
    c.showPage()
c.save()
