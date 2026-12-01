"""生成测试夹具 relation-chart.pdf：律师做的关系图（虚构人名、公司名），PowerPoint 导出的横向页 960 × 540 pt，3 页。
  第 1 页 人员关系图：整页灰底（F2F2F2）；中间一列公司方框（深蓝填色、白色粗体名称），两侧人员方框（白底黑框）；
    人员方框到公司方框的斜线连线，末端是实心三角箭头；一条虚线（陈向阳 → 创科宇）；
    连线旁的标签：职务（黑色 14 pt）在上、证据引用（蓝色 12 pt）在下，居中对齐；左下角上下紧挨的两组"职务 + 证据"；
    左上角两行左对齐的职务"现唯一股东、" / "法代、经理、董事"（顿号收尾，是同一句）+ 证据引用；
    右侧一条两行居中的引用"2021-2024年，被告证据228，第2941、2944" / "、2946、2949页"（年份黑色，引用蓝色）；
    右上角灰色方框"创科宇"（粗体 18 pt）+ "（已注销）"（粗体 15 pt）；
    左下角一条地址，文字紫色，每一段字下面各垫一块紧贴的灰底（"湖南省隆回县滩头镇付木村" "2" "组" "26" "号"，PowerPoint 的突出显示）；
    右上角一张小徽标图片。
  第 2 页 地址对照图：标题"深圳市宝安区西乡街道固兴社区迪福路12号A栋"下面一条带箭头的粗线；两个圆圈（201、301）；
    圆圈到下方方框的竖直连线和箭头；方框里白色两行"Gosund商标权人" / "港兴达智能科技地址"（各占一行、都没排满方框）
    + 两行白色证据引用（开头相同的并列两条）；另一个方框"港兴达注册地址" + 一行证据引用；第三个方框里一句排满方框才折行的
    "Ghome、GHOME SMART商标权人" / "极皓智能科技的地址" + 一行证据引用。
  第 3 页 普通横向正文页（不是关系图）：标题、两段正文；中间一个四框流程图（方框 + 箭头）；一张表头有底色的框线表格；页面下方一段结语。
易错点（2026-12-01 会话 65f79577：4 页关系图按正文流式重排，方框、连线、箭头全部丢失，标签被当成双栏正文和无框线表格，
  一页撑成两页，跨行的证据引用被拆开）。
标准答案：第 1、2 页是关系图页——每页一个 Word 组合（pdf2word-diagram 1 / 2），原页的每一条矢量路径都在（灰底、方框、
  斜线、箭头、虚线、圆圈），文字放进组合里的原位文本框（pdf2word-label 页.号）；方框里的字在方框的内框里居中；
  职务、证据引用各成一段；"现唯一股东、法代、经理、董事"是一段；"2021-2024年，被告证据228，第2941、2944、2946、2949页"
  是一段；地址是一段，字符底纹为灰色，不画成五个方框；"Gosund商标权人" "港兴达智能科技地址" 两行没排满方框，各成一段，两行证据引用各成一段；
  "Ghome、GHOME SMART商标权人极皓智能科技的地址"（第一行排满方框）是一段；
  徽标在页上原位置。第 3 页照常按正文转换（标题、段落、表格），不是关系图。Word 共 3 页，文字完整。"""
import io
import sys

from PIL import Image
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfgen import canvas

pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
CJK = "STSong-Light"
W, H = 960.0, 540.0
out = sys.argv[1] if len(sys.argv) > 1 else "relation-chart.pdf"
c = canvas.Canvas(out, pagesize=(W, H))
NAVY, BLUE, PURPLE, GRAY = (0x11 / 255, 0x0B / 255, 0x36 / 255), (0, 1 / 255, 0xAA / 255), (0x70 / 255, 0x30 / 255, 0xA0 / 255), (0.75, 0.75, 0.75)


def y(top: float) -> float:
    return H - top


def width(s: str, size: float) -> float:
    return pdfmetrics.stringWidth(s, CJK, size)


def text(s: str, x: float, top: float, size: float, color=(0, 0, 0), bold: bool = False) -> float:
    """以字框顶端 top 写一行（基线 = top + 0.88 × 字号）；粗体用描边加粗（PowerPoint 的仿粗体）。返回行尾 x"""
    c.setFillColorRGB(*color)
    c.setStrokeColorRGB(*color)
    t = c.beginText(x, y(top + 0.88 * size))
    t.setFont(CJK, size)
    if bold:
        t.setTextRenderMode(2)
        c.setLineWidth(0.4)
    t.textOut(s)
    c.drawText(t)
    return x + width(s, size)


def runs(parts, x: float, top: float, size: float) -> float:
    """一行里几段不同颜色的字"""
    for s, color in parts:
        x = text(s, x, top, size, color)
    return x


def center(parts, cx: float, top: float, size: float) -> None:
    runs(parts, cx - sum(width(s, size) for s, _ in parts) / 2, top, size)


def box(x0: float, top: float, w: float, h: float, fill=None, stroke=(0, 0, 0), lw: float = 1.0) -> None:
    c.setLineWidth(lw)
    if fill:
        c.setFillColorRGB(*fill)
    if stroke:
        c.setStrokeColorRGB(*stroke)
    c.rect(x0, y(top + h), w, h, fill=1 if fill else 0, stroke=1 if stroke else 0)


def arrow(x0: float, t0: float, x1: float, t1: float, color=(0, 0, 0), dash=None) -> None:
    """连线（描边）+ 末端实心三角箭头（填色）"""
    import math
    c.setStrokeColorRGB(*color)
    c.setFillColorRGB(*color)
    c.setLineWidth(1)
    c.setDash(*dash) if dash else c.setDash()
    ang = math.atan2(t1 - t0, x1 - x0)
    bx, bt = x1 - 7 * math.cos(ang), t1 - 7 * math.sin(ang)
    c.line(x0, y(t0), bx, y(bt))
    c.setDash()
    p = c.beginPath()
    p.moveTo(x1, y(t1))
    p.lineTo(bx + 3.5 * math.sin(ang), y(bt - 3.5 * math.cos(ang)))
    p.lineTo(bx - 3.5 * math.sin(ang), y(bt + 3.5 * math.cos(ang)))
    p.close()
    c.drawPath(p, fill=1, stroke=0)


def logo() -> None:
    im = Image.new("RGB", (120, 28), (255, 255, 255))
    for xx in range(4, 116):
        for yy in range(6, 22):
            if (xx // 6 + yy // 4) % 3 == 0:
                im.putpixel((xx, yy), (40, 40, 90))
    buf = io.BytesIO()
    im.save(buf, "PNG")
    c.drawImage(ImageReader(io.BytesIO(buf.getvalue())), 820, y(52), width=120, height=28)


# ---------------- 第 1 页：人员关系图 ----------------
c.setFillColorRGB(0.949, 0.949, 0.949)
c.rect(0, 0, W, H, fill=1, stroke=0)
logo()
companies = [("慧他", 100), ("奈思", 142), ("易璟", 225), ("港兴达", 370)]
for name, top in companies:
    box(321, top, 72, 29, fill=NAVY, stroke=None)
    center([(name, (1, 1, 1))], 357, top + 5, 18)
    # 公司名用白色粗体
people = [("甄影", 97, 172, 51), ("陈才", 11, 380, 53), ("陈海德", 712, 284, 77), ("陈向阳", 528, 95, 77)]
for name, x0, top, w in people:
    box(x0, top, w, 29, fill=(1, 1, 1))
    center([(name, (0, 0, 0))], x0 + w / 2, top + 5, 18)
box(741, 92, 96, 40, fill=GRAY)
center([("创科宇", (0, 0, 0))], 789, 94, 18)
center([("（已注销）", (0, 0, 0))], 789, 115, 15)
arrow(148, 186, 321, 114)
arrow(148, 192, 321, 238)
arrow(64, 392, 321, 384)
arrow(64, 388, 321, 240)
arrow(712, 298, 393, 156)
arrow(712, 300, 393, 382)
arrow(605, 110, 741, 110, dash=(6, 4.5))
# 连线旁的标签：职务在上、证据在下，居中
center([("监事", (0, 0, 0))], 208, 130, 14)
center([("被告证据228，第2939页", BLUE)], 208, 147, 12)
# 左上：两行左对齐的职务（顿号收尾）+ 证据
text("现唯一股东、", 167, 201, 14)
text("法代、经理、董事", 167, 218, 14)
text("被告证据228，第3008页", 167, 235, 12, BLUE)
# 左下：上下紧挨的两组"职务 + 证据"
center([("监事", (0, 0, 0))], 208, 272, 14)
center([("被告证据228，第2939页", BLUE)], 208, 289, 12)
center([("监事", (0, 0, 0))], 226, 306, 14)
center([("被告证据228，第3008页", BLUE)], 226, 323, 12)
# 右侧：两行居中的引用（年份黑色、引用蓝色）
center([("2021-2024年，", (0, 0, 0)), ("被告证据228，第2941、2944", BLUE)], 560, 196, 14)
center([("、2946、2949页", BLUE)], 560, 213, 14)
center([("董事", (0, 0, 0))], 560, 330, 14)
center([("被告证据241，第3370页", BLUE)], 560, 347, 12)
# 左下角：每段字垫一块紧贴的灰底的地址
x = 60.0
for part in ["湖南省隆回县滩头镇付木村", "2", "组", "26", "号"]:
    wpart = width(part, 16)
    box(x, 460, wpart, 21, fill=GRAY, stroke=None)
    text(part, x, 462, 16, PURPLE)
    x += wpart
text("被告证据229，第3152页", 60, 482, 14, BLUE)
c.showPage()

# ---------------- 第 2 页：地址对照图 ----------------
c.setFillColorRGB(0.949, 0.949, 0.949)
c.rect(0, 0, W, H, fill=1, stroke=0)
logo()
text("深圳市宝安区西乡街道固兴社区迪福路12号A栋", 175, 72, 16)
c.setStrokeColorRGB(*NAVY)
c.setLineWidth(3)
c.line(160, y(100), 620, y(100))
c.setFillColorRGB(*NAVY)
p = c.beginPath()
p.moveTo(630, y(100)); p.lineTo(618, y(94)); p.lineTo(618, y(106)); p.close()
c.drawPath(p, fill=1, stroke=0)
for label, cx in [("201", 200), ("301", 370)]:
    c.setFillColorRGB(1, 1, 1)
    c.setStrokeColorRGB(0.27, 0.45, 0.77)
    c.setLineWidth(5)
    c.circle(cx, y(150), 26, fill=1, stroke=1)
    center([(label, (0, 0, 0))], cx, 141, 16)
    arrow(cx, 178, cx, 205, color=(0.2, 0.2, 0.2))
box(125, 205, 150, 46, fill=(0.27, 0.45, 0.77), stroke=None)
center([("港兴达注册地址", (1, 1, 1))], 200, 210, 13)
center([("被告证据228，第2869页", (1, 1, 1))], 200, 230, 11)
box(290, 205, 160, 78, fill=BLUE, stroke=None)
center([("Gosund商标权人", (1, 1, 1))], 370, 209, 13)
center([("港兴达智能科技地址", (1, 1, 1))], 370, 225, 13)
center([("被告证据240，第3334页", (1, 1, 1))], 370, 244, 11)
center([("被告证据241，第3370页", (1, 1, 1))], 370, 261, 11)
# 方框排不下才折的一句：第一行排满方框
first = "Ghome、GHOME SMART商标权人"
bw = width(first, 13) + 8
box(470, 205, bw, 64, fill=(0.27, 0.45, 0.77), stroke=None)
center([(first, (1, 1, 1))], 470 + bw / 2, 209, 13)
center([("极皓智能科技的地址", (1, 1, 1))], 470 + bw / 2, 225, 13)
center([("被告证据240，第3340-3342页", (1, 1, 1))], 470 + bw / 2, 245, 11)
arrow(370, 178, 470 + bw / 2, 205, color=(0.2, 0.2, 0.2))
c.showPage()

# ---------------- 第 3 页：普通正文页（不是关系图） ----------------
text("第三部分　事实与理由", 80, 50, 16)
paras = [
    "被告提交的证据显示，上述公司的注册地址、联系邮箱与人员高度重合，原告据此主张各公司之间存在关联关系。本院认为，关联关系的认定应当以控制关系为核心，结合股权结构、人员任职与资金往来综合判断。",
    "经审查，各公司的股东、董事与监事在不同时期相互交叉任职，年报所载联系邮箱一致，且部分公司曾使用同一注册地址。上述事实相互印证，足以认定各公司在经营上受同一主体控制。",
]
top = 80.0
for ptext in paras:
    line = ""
    for ch in ptext:
        if width(line + ch, 12) > 800:
            text(line, 80, top, 12)
            top += 18
            line = ""
        line += ch
    text(line, 80, top, 12)
    top += 26
# 一个四框流程图（四个装着字的方框、三条带箭头的连线：方框和连线都够数，但页上是成段的正文）
for k, label in enumerate(["提交证据", "质证", "认证", "认定"]):
    box(100 + 200 * k, 200, 110, 34, fill=(0.86, 0.9, 0.97))
    center([(label, (0, 0, 0))], 155 + 200 * k, 209, 14)
    if k < 3:
        arrow(210 + 200 * k, 217, 300 + 200 * k, 217)
# 表头有底色的框线表格
cols, rows = [80, 280, 520, 880], [270, 294, 318, 342]
box(80, 270, 800, 24, fill=(0.85, 0.85, 0.85), stroke=None)
c.setStrokeColorRGB(0, 0, 0)
c.setLineWidth(0.8)
for r in rows:
    c.line(cols[0], y(r), cols[-1], y(r))
for x0 in cols:
    c.line(x0, y(rows[0]), x0, y(rows[-1]))
for r, cells in zip(rows, [["证据编号", "证明内容", "页码"], ["被告证据228", "工商登记信息", "第2828页"], ["被告证据229", "地址信息", "第3048页"]]):
    for x0, cell in zip(cols, cells):
        text(cell, x0 + 6, r + 5, 12)
text("本院认为，原告的上述主张有事实依据，予以支持。", 80, 470, 12)
c.save()
