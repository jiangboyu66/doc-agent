"""生成测试夹具 watermark-confidential.pdf：带水印的保密协议（虚构内容），Letter 三页，有文字层。
  每页  斜放 45° 的大字 CONFIDENTIAL，用字形轮廓（填充路径，不是文字）画出，浅灰 C0C0C0、50% 透明，位置每页相同，
        压在正文上；页脚 "Page N of 3"。
  第 1、2 页  标题、十几段正文，每页两段带下划线的标题词（短黑线）。
  第 3 页  最后一条和见证条款，下面是两栏签署栏（"By: ____" 左右各一、"Printed Name: ____"、"Title: ____"），
        正文下方一个文件编号 "120939/95500.4"——这一页字少，水印下面压着文件编号。
易错点（2026-12-04 会话 c33c9324，SONGS RFP Confidentiality Agreement）：
  - 第 1、2 页的水印压在正文上，不算矢量图，按"零散的矢量图形"丢掉：译文前几页没有 CONFIDENTIAL；
  - 第 3 页字少，水印连同压在下面的文件编号被认成一幅矢量图，渲染成图片插在签署栏后面，文件编号成了图片里的字。
标准答案（--mode flow）：水印是页眉里的一个组合 pdf2word-watermark（衬在文字下方、按页面绝对坐标），三页都有；
正文里没有图片，文件编号是正文里的一段；报告里没有"未能转换"的矢量图形。
用法：python watermark-confidential.py [输出路径]（需要 reportlab 与 fontTools；字体用 DejaVu Serif）"""
import math
import sys

from fontTools.pens.basePen import BasePen
from fontTools.ttLib import TTFont
from reportlab.lib.colors import Color
from reportlab.pdfgen import canvas

W, H = 612.0, 792.0
FONT = "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"


class _Pen(BasePen):
    """把字形轮廓画进 reportlab 的路径（字形坐标 → 页面坐标由 xf 换算）"""

    def __init__(self, glyphs, path, xf):
        super().__init__(glyphs)
        self.p, self.xf = path, xf

    def _moveTo(self, pt):
        self.p.moveTo(*self.xf(pt))

    def _lineTo(self, pt):
        self.p.lineTo(*self.xf(pt))

    def _curveToOne(self, a, b, c):
        self.p.curveTo(*self.xf(a), *self.xf(b), *self.xf(c))

    def _closePath(self):
        self.p.close()


def watermark(c, text="CONFIDENTIAL", size=80, cx=W / 2, cy=H / 2, angle=45):
    """斜放的大字，逐个字形画成填充路径（每个字一条路径，与 Word 导出的水印相同）"""
    tt = TTFont(FONT)
    gs, cmap, upm = tt.getGlyphSet(), tt.getBestCmap(), tt["head"].unitsPerEm
    k = size / upm
    names = [cmap[ord(ch)] for ch in text]
    total = sum(tt["hmtx"][n][0] for n in names) * k
    ca, sa = math.cos(math.radians(angle)), math.sin(math.radians(angle))
    x = -total / 2
    c.saveState()
    c.setFillColor(Color(0.7529, 0.7529, 0.7529, alpha=0.5))
    for n in names:
        def xf(pt, x0=x):
            u, v = x0 + pt[0] * k, pt[1] * k - size * 0.35
            return cx + u * ca - v * sa, cy + u * sa + v * ca
        p = c.beginPath()
        gs[n].draw(_Pen(gs, p, xf))
        c.drawPath(p, stroke=0, fill=1)
        x += tt["hmtx"][n][0] * k
    c.restoreState()


BODY = ("The Parties agree that they will not use or disclose any of the Confidential Information for any purpose that is "
        "not directly related to the Purpose described above, and that the receiving Party shall protect the disclosed "
        "information by using the same degree of care, but no less than a reasonable degree of care, to prevent its "
        "unauthorized use, dissemination or publication.")


def para(c, y, text, width=468, size=10, lead=12.2):
    words, line, lines = text.split(), "", []
    for w in words:
        t = (line + " " + w).strip()
        if c.stringWidth(t, "Times-Roman", size) > width:
            lines.append(line)
            line = w
        else:
            line = t
    lines.append(line)
    c.setFont("Times-Roman", size)
    for ln in lines:
        c.drawString(72, y, ln)
        y -= lead
    return y - 10


def heading(c, y, n, title):
    c.setFont("Times-Roman", 10)
    label = f"{n}. {title}."
    c.drawString(72, y, label)
    x0 = 72 + c.stringWidth(f"{n}. ", "Times-Roman", 10)
    c.setLineWidth(0.5)
    c.line(x0, y - 1.5, x0 + c.stringWidth(title, "Times-Roman", 10), y - 1.5)
    return y - 14


def main(out):
    c = canvas.Canvas(out, pagesize=(W, H))
    n = 1
    for page in (1, 2, 3):
        y = 720
        if page == 1:
            c.setFont("Times-Roman", 10)
            c.drawCentredString(W / 2, y, "CONFIDENTIALITY AND NON-DISCLOSURE AGREEMENT")
            y -= 30
        if page < 3:
            for _ in range(2):
                y = heading(c, y, n, ["Use of Information", "Standard of Care", "Identification", "Exclusions"][n - 1])
                n += 1
                for _ in range(4):
                    y = para(c, y, BODY)
        else:
            y = para(c, y, "5. No Binding Commitment. Nothing contained in this Agreement shall be interpreted as a commitment "
                           "to engage in a business relationship with the other Party.")
            y = para(c, y, "IN WITNESS WHEREOF, the Parties hereto, by their duly authorized representatives, have executed "
                           "this Agreement as of the date set forth above.")
            c.setFont("Times-Roman", 10)
            c.drawString(72, y, "City of Example, a municipal corporation")
            c.drawString(330, y, "[Insert Respondent Name]")
            y -= 30
            c.drawString(72, y, "By: ______________________________")
            c.drawString(330, y, "By: _____________________________")
            y -= 12
            c.drawString(90, y, "Jane Doe")
            y -= 12
            c.drawString(90, y, "General Manager")
            c.drawString(330, y, "Printed Name: ___________________")
            y -= 24
            c.drawString(330, y, "Title: __________________________")
            c.setFont("Times-Roman", 6)
            c.drawString(72, 300, "120939/95500.4")
        watermark(c)
        c.setFont("Times-Roman", 6)
        c.drawCentredString(W / 2, 40, f"Page {page} of 3")
        c.showPage()
    c.save()


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "watermark-confidential.pdf")
