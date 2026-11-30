"""生成测试夹具 scan-pages.pdf：没有文字层的扫描页（300 dpi 黑白整页图，虚构的股东协议），5 页，A4。

研发测试包 10 号股东协议（eCopy 扫描件，2026-11-30）分块后：
  - 段落行与行之间的碎墨迹（i 上的点、扫描的灰点）被当成一行，本页行距算成半个行距，6.4 的末行与上一行隔了
    1.9 个"行距"，被拆成单独一块分开翻译，“向第三方发行该等未获认购股份”在拆开处丢了；行距算小后字号也算成 7.5 pt；
  - 字母连在一起、上有升部下有降部的一个词（“undertakings”里的“ertaking”）比 1.8 个字高高一点，不算字，留在底图上，
    块图里缺了这个词，块图的白底又把它盖住（12.3 但书没译出来）；
  - 签署页（两栏的签署栏、手写签名）、附表页（表格线里一行行的名称、数字）被当成附图整页留成图片，没有翻译；
  - 目录页成排的引导点比字还多，字高的中位数落在点上，粗体大写连在一起的“HARE”不算字，整行目录留在底图上未译。

- 第 1 页：条款 6.4（编号 72 pt、正文 108 pt 悬挂缩进），十二行，行距 15 pt；前十一行每两行之间有一个 1.6 pt 的灰点（不与上下两行的字框重叠）；
  第三行里“Shareholdings”的字母连成一片（14 pt，升部到降部约 12.7 pt，比 1.8 个字高高），左右是同一行的词。其后一段两行的条款 6.5。
- 第 2 页：签署页：“IN WITNESS WHEREOF …”，两组签署栏（左栏的“SIGNED by …”“for and on behalf of”“in the presence of:”，
  中间一列“)”），右边手写的签名（连笔的粗曲线），见证人一行后面也有手写签名。
- 第 3 页：附表页：“SCHEDULE 1”“SHAREHOLDING STRUCTURE”（带下划线），一张三列五行的表格。
- 第 4 页：附图页：页眉一行，两张折线图（坐标轴、网格、曲线、图例框、轴标题）和图号：仍是附图。
- 第 5 页：目录页：十一条，编号、粗体大写的标题（字母压进前一个字母 0.55 pt，挨在一起）、引导点、页码。
标准答案（--scan-blocks）：第 1 页 6.4 是一块（十二行），字号 12 pt 以上；“Shareholdings”的墨迹在块里、底图上没有；
  第 1–3、5 页拆块，第 4 页整页留成图片；第 2 页手写签名的大笔画留在底图上；第 5 页每条目录的标题都在块里、底图上没有。不分块时第 2、3 页仍是附图（整页换成识别出的
  段落会丢掉签名、表格线）。"""
import math
import random
import sys

from PIL import Image, ImageDraw, ImageFont

W, H = 595.0, 842.0
DPI = 300
S = DPI / 72
SERIF = "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"
SERIF_B = "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf"
out = sys.argv[1] if len(sys.argv) > 1 else "scan-pages.pdf"
rnd = random.Random(7)


def page() -> tuple[Image.Image, ImageDraw.ImageDraw]:
    im = Image.new("L", (round(W * S), round(H * S)), 255)
    return im, ImageDraw.Draw(im)


def font(size: float, bold: bool = False) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(SERIF_B if bold else SERIF, round(size * S))


def put(dr: ImageDraw.ImageDraw, x: float, base: float, s: str, size: float = 12.5, bold: bool = False) -> float:
    """在基线 base（pt）处写一行字，返回行尾的 x（pt）。"""
    f = font(size, bold)
    dr.text((x * S, base * S), s, font=f, fill=0, anchor="ls")
    return x + dr.textlength(s, font=f) / S


def joined(dr: ImageDraw.ImageDraw, x: float, base: float, word: str, size: float = 14) -> float:
    """一个字母连成一片的词（墨迹洇开的扫描）：笔画加粗，逐字写，每个字母压进前一个字母 JOIN pt。"""
    f = font(size)
    for ch in word:
        dr.text((x * S, base * S), ch, font=f, fill=0, anchor="ls", stroke_width=2, stroke_fill=0)
        x += dr.textlength(ch, font=f) / S - JOIN
    return x


JOIN = 0.9


def justify(dr: ImageDraw.ImageDraw, words: list[str], x0: float, x1: float, base: float, size: float = 12.5) -> None:
    """一行两端对齐；以 * 结尾的词字母连成一片。"""
    f = font(size)
    fj = font(14)
    width = lambda w: (sum(dr.textlength(ch, font=fj) / S - JOIN for ch in w[:-1]) if w.endswith("*") else dr.textlength(w, font=f) / S)
    gap = (x1 - x0 - sum(width(w) for w in words)) / (len(words) - 1)
    assert gap > 1.5, words
    x = x0
    for w in words:
        if w.endswith("*"):
            joined(dr, x, base, w[:-1], size)
        else:
            put(dr, x, base, w, size)
        x += width(w) + gap


def wrap(dr, words: list[str], width: float, size: float = 12.5) -> list[list[str]]:
    f = font(size)
    lines, cur = [], []
    for w in words:
        if cur and dr.textlength(" ".join(cur + [w]).replace("*", ""), font=f) / S > width:
            lines.append(cur)
            cur = [w]
        else:
            cur.append(w)
    if cur:
        lines.append(cur)
    return lines


def dot(dr, x: float, y: float, d: float = 1.8) -> None:
    dr.ellipse([x * S, y * S, (x + d) * S, (y + d) * S], fill=60)


def scribble(dr, x: float, y: float, w: float, h: float, seed: int) -> None:
    """手写签名：连笔的粗曲线。"""
    r = random.Random(seed)
    pts = []
    for k in range(60):
        t = k / 59
        pts.append(((x + t * w + r.uniform(-3, 3)) * S, (y + h / 2 + math.sin(t * 9 + seed) * h / 2 * r.uniform(0.6, 1.0)) * S))
    dr.line(pts, fill=0, width=round(1.3 * S), joint="curve")
    dr.line([((x + 0.1 * w) * S, (y + h) * S), ((x + 0.25 * w) * S, (y - 0.2 * h) * S), ((x + 0.4 * w) * S, (y + 0.9 * h) * S)], fill=0, width=round(1.2 * S))


pages = []

# 第 1 页
im, dr = page()
CLAUSE = ("Acceptance. The offer of the Proposed Issuance may be accepted by a Shareholder (the Accepting Shareholder) as to "
          "all or some of the Shares comprised in such new issuance. All or part of the Shareholdings* not accepted by the Accepting "
          "Shareholder (each a Rejected Share) shall be offered to the other Accepting Shareholder on the day falling 10 Business "
          "Days after the expiry of the New Issuance Offer Period. Each of the Accepting Shareholders may acquire up to such "
          "number of Rejected Shares as is determined by multiplying the relevant Accepting Shareholder's Pro-Rata Share by the "
          "number of Rejected Shares. If any of the Rejected Shares are not acquired by the other Accepting Shareholder within 10 "
          "Business Days after such Rejected Shares are offered, the Company may issue such Rejected Shares to third parties on "
          "terms which are not more favourable than the terms on which they were offered to the Shareholders.").split()
L, R, PITCH = 108.0, 525.0, 15.0
lines = wrap(dr, CLAUSE, R - L)
base = 120.0
put(dr, 72, base, "6.4")
for k, ln in enumerate(lines):
    if k < len(lines) - 1:
        justify(dr, ln, L, R, base)
    else:
        put(dr, L, base, " ".join(ln))
    if k < len(lines) - 2:
        dot(dr, L + 40 + 29 * k, base + 4.0, 1.6)  # 两行之间的灰点（不与上下两行的字框重叠）；末行之前没有
    base += PITCH
assert any("Shareholdings*" in ln for ln in lines[1:-1])
assert len(lines) >= 10, len(lines)
base += 12
put(dr, 72, base, "6.5")
SUB = "Subscription. Notwithstanding the foregoing provisions of this Clause 6, the Welkin Entities shall be entitled to subscribe for additional Shares within 90 days after the date of this Agreement.".split()
sub = wrap(dr, SUB, R - L)
for k, ln in enumerate(sub):
    if k < len(sub) - 1:
        justify(dr, ln, L, R, base)
    else:
        put(dr, L, base, " ".join(ln))
    base += PITCH
put(dr, 290, 800, "12", 11)
pages.append(im)

# 第 2 页：签署页
im, dr = page()
put(dr, 108, 80, "IN WITNESS WHEREOF, the Parties have executed this Agreement as of the date first")
put(dr, 72, 94, "written above.")
for k, (who, party1, party2, seed) in enumerate([("DONALD TANG", "NORTHWIND COMPOSITE INVESTMENTS", "ASIA 8 (CAYMAN) LIMITED", 3),
                                                 ("JOHNNY KONG", "THINK BEST INVESTMENTS LIMITED", "", 5),
                                                 ("WCIM LIMITED", "WELKIN EDUCATION INVESTMENTS", "I, L.P.", 9)]):
    top = 140 + k * 210
    rows = [f"SIGNED by {who}", "", "for and on behalf of", party1] + ([party2] if party2 else []) + ["in the presence of:"]
    for j, row in enumerate(rows):
        if row:
            put(dr, 72, top + j * 14.5, row, 12, bold=row.startswith("SIGNED"))
        put(dr, 305, top + j * 14.5, ")", 12)
    scribble(dr, 330, top - 6, 120, 34, seed)
    witness = top + (len(rows) - 1) * 14.5
    scribble(dr, 182, witness - 9, 70, 13, seed + 1)
    put(dr, 175, witness + 22, "HUANG XIAOJING", 12, bold=True)
    put(dr, 160, witness + 36, "Solicitor, Hong Kong SAR", 12)
put(dr, 270, 800, "Signature Page", 11)
pages.append(im)

# 第 3 页：附表页
im, dr = page()
put(dr, 262, 80, "SCHEDULE 1", 12, bold=True)
dr.line([(262 * S, 82.5 * S), (338 * S, 82.5 * S)], fill=0, width=round(0.8 * S))
put(dr, 210, 108, "SHAREHOLDING STRUCTURE", 12, bold=True)
dr.line([(210 * S, 110.5 * S), (388 * S, 110.5 * S)], fill=0, width=round(0.8 * S))
cols = [80.0, 300.0, 412.0, 512.0]
rows = [("", "Number of Issued Shares", "Shareholding Percentage"),
        ("NORTHWIND COMPOSITE INVESTMENTS ASIA 8 (CAYMAN) LIMITED", "91", "91%"),
        ("THINK BEST INVESTMENTS LIMITED", "6", "6%"),
        ("WELKIN EDUCATION INVESTMENTS I, L.P.", "3", "3%"),
        ("Total", "100", "100%")]
tops = [150.0]
for name, n, p in rows:
    tops.append(tops[-1] + (44 if len(name) > 40 or len(n) > 10 else 22))
for y in tops:
    dr.line([(cols[0] * S, y * S), (cols[-1] * S, y * S)], fill=0, width=round(0.7 * S))
for x in cols:
    dr.line([(x * S, tops[0] * S), (x * S, tops[-1] * S)], fill=0, width=round(0.7 * S))
for (name, n, p), y in zip(rows, tops):
    for k, cell in enumerate((name, n, p)):
        lines = wrap(dr, cell.split(), cols[k + 1] - cols[k] - 8, 12) if cell else []
        for j, ln in enumerate(lines):
            put(dr, cols[k] + 4, y + 15 + j * 14, " ".join(ln), 12)
put(dr, 72, 800, "137925.1", 9)
put(dr, 275, 800, "Schedule 1", 11)
pages.append(im)

# 第 4 页：附图页（两张折线图）
im, dr = page()
put(dr, 60, 50, "Patent Application Publication   Aug. 26, 2004   Sheet 7 of 14   US 2004/0163766 A1", 9, bold=True)
for k, top in enumerate((110.0, 470.0)):
    x0, x1, y0, y1 = 140.0, 470.0, top, top + 230
    dr.rectangle([x0 * S, y0 * S, x1 * S, y1 * S], outline=0, width=round(0.8 * S))
    for g in range(1, 6):
        yy = y0 + g * (y1 - y0) / 6
        dr.line([(x0 * S, yy * S), (x1 * S, yy * S)], fill=0, width=round(0.4 * S))
        put(dr, x0 - 28, yy + 3, f"{6 - g}.0%", 9)
    for curve in range(2):
        pts = [((x0 + 20 + i * 60) * S, (y0 + 60 + curve * 50 + 30 * math.sin(i + curve)) * S) for i in range(6)]
        dr.line(pts, fill=0, width=round(1.0 * S))
        for px, py in pts:
            dr.rectangle([px - 3 * S, py - 3 * S, px + 3 * S, py + 3 * S], fill=0)
    dr.rectangle([(x0 + 15) * S, (y0 + 10) * S, (x0 + 95) * S, (y0 + 45) * S], outline=0, width=round(0.6 * S))
    put(dr, x0 + 35, y0 + 24, '8" DIA.', 8)
    put(dr, x0 + 35, y0 + 38, '6.5" DIA.', 8)
    put(dr, x0 + 90, y1 + 18, 'RV HEIGHT, "H" (INCHES)', 9, bold=True)
    put(dr, x0 - 10, y1 + 45, f"FIG. {6 + k}", 16, bold=True)
pages.append(im)

# 第 5 页：目录页（成排的引导点比字还多；粗体大写的字母连在一起）
im, dr = page()
put(dr, 232, 56, "TABLE OF CONTENTS", 12, bold=True)
put(dr, 497, 72, "Page", 11, bold=True)
fb = font(11, bold=True)
for k, (title, pg) in enumerate([("DEFINITIONS AND CONSTRUCTION", 1), ("SHARE CAPITAL", 4), ("SHAREHOLDERS' MEETING", 4),
                                 ("BOARD OF DIRECTORS", 5), ("TRANSFER OF SHARES", 7), ("REGISTRATION RIGHTS", 10),
                                 ("CONFIDENTIALITY", 16), ("REPRESENTATIONS AND WARRANTIES", 16), ("TERMINATION EVENT", 18),
                                 ("GOVERNING LAW AND JURISDICTION", 19), ("MISCELLANEOUS PROVISIONS", 19)]):
    base = 100 + k * 19.5
    put(dr, 72, base, f"{k + 1}.", 11, bold=True)
    x = 108.0
    for ch in title:  # 粗体大写，字母挨在一起
        dr.text((x * S, base * S), ch, font=fb, fill=0, anchor="ls")
        x += dr.textlength(ch, font=fb) / S - 0.55
    x += 3
    while x < 505:
        dot(dr, x, base - 1.6, 1.4)
        x += 3.0
    put(dr, 510, base, str(pg), 11, bold=True)
pages.append(im)

# 黑白扫描（1 位），与原件一样每页一张整页图
bw = [im.point(lambda v: 0 if v < 160 else 255).convert("1") for im in pages]
bw[0].save(out, save_all=True, append_images=bw[1:], resolution=DPI)
