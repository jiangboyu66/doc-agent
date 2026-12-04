"""生成测试夹具 scan-table-centre.pdf：扫描件的附表页（虚构内容），A4 一页，没有文字层，整页黑白扫描图（200 dpi）。
  页上居中的“SCHEDULE 1”（下划线）、“SHAREHOLDING STRUCTURE”（粗体、下划线），下面一张三列四行的线框表：
  - 表头：第一格空；第二格“Number of Issued / Shares”、第三格“Shareholding / Percentage”，各两行、在格里居中，
    “Percentage”的 g 落在表头下面的横线上；
  - 三行股东：第一列公司名靠左（一行是三行的长名称“D. E. SHAW COMPOSITE / INVESTMENTS ASIA 8 (CAYMAN) / LIMITED”），
    第二、三列的数、百分比在格里居中；末行“Total”。
  页底居中的“Schedule 1”。
易错点（2026-12-03 股东协议附表 1）：
  - 最后一列的表头和四个百分比凑够六行，表格两列之间的空白被当成栏间距，页面按两栏分：居中的标题按左栏算不居中，
    跨在“栏间距”上的“Number of Issued”和下面的“Shares”分成两块；
  - 格里的字按本栏的版心看都不居中，译文贴着原文的左端；三行的公司名按两端对齐；
  - 碰到横线的 g 与表格线连成一块，留在底图上，译文下面露出一个“g”。
标准答案：不分栏（各块 col 都是 X）；两个标题、两格表头、各格的数居中，表头各是一块（两行）且框放宽到格；公司名靠左
        （不两端对齐）；底图上表头格里除了表格线没有墨迹。
用法：python scan-table-centre.py [输出路径]（需要 Pillow 与 reportlab；字体用 DejaVu Serif）"""
import io
import sys

from PIL import Image, ImageDraw, ImageFont
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

W, H = 595.0, 842.0
DPI = 200
PX = DPI / 72.0
out = sys.argv[1] if len(sys.argv) > 1 else "scan-table-centre.pdf"
SERIF = "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"
BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf"
pw, ph = int(W * PX), int(H * PX)
page = Image.new("L", (pw, ph), 255)
d = ImageDraw.Draw(page)
at = lambda x, y: (int(round(x * PX)), int(round(y * PX)))
reg, bold = ImageFont.truetype(SERIF, int(11 * PX)), ImageFont.truetype(BOLD, int(11 * PX))


def width(text: str, f) -> float:
    return d.textlength(text, font=f) / PX


def centred(cx: float, y: float, text: str, f, underline: bool = False) -> None:
    x = cx - width(text, f) / 2
    d.text(at(x, y), text, font=f, fill=0)
    if underline:
        d.line([at(x, y + 13), at(x + width(text, f), y + 13)], fill=0, width=2)


centred(297.5, 70, "SCHEDULE 1", bold, True)
centred(297.5, 98, "SHAREHOLDING STRUCTURE", bold, True)
# 表格：左右 80–515，列线 300、412；行线
cols = (80, 300, 412, 515)
rows = (150, 182, 226, 254, 286, 312)
for y in rows:
    d.line([at(cols[0], y), at(cols[-1], y)], fill=0, width=3)
for x in cols:
    d.line([at(x, rows[0]), at(x, rows[-1])], fill=0, width=3)
centred(356, 154, "Number of Issued", reg)
centred(356, 167, "Shares", reg)
centred(463.5, 154, "Shareholding", reg)
# “Percentage”放低一点，g 的下伸碰到下面的横线
centred(463.5, 169.6, "Percentage", reg)
names = [("D. E. SHAW COMPOSITE", "INVESTMENTS ASIA 8 (CAYMAN)", "LIMITED"), ("THINK BEST INVESTMENTS LIMITED",),
         ("WELKIN EDUCATION INVESTMENTS", "I, L.P."), ("Total",)]
values = [("91", "91%"), ("6", "6%"), ("3", "3%"), ("100", "100%")]
for (top, bottom), name, (n, pct) in zip(zip(rows[1:], rows[2:]), names, values):
    for k, line in enumerate(name):
        d.text(at(86, top + 4 + 13 * k), line, font=reg, fill=0)
    mid = (top + bottom) / 2 - 6
    centred(356, mid, n, reg)
    centred(463.5, mid, pct, reg)
centred(297.5, 794, "Schedule 1", ImageFont.truetype(SERIF, int(9 * PX)))
# 黑白扫描：二值化
page = page.point(lambda v: 0 if v < 140 else 255)
png = io.BytesIO()
page.save(png, "PNG")
png.seek(0)
c = canvas.Canvas(out, pagesize=(W, H), pageCompression=1, invariant=1)
c.setCreator("doc-agent test fixture")
c.drawImage(ImageReader(png), 0, 0, width=W, height=H)
c.showPage()
c.save()
