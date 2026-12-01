"""生成测试夹具 scan-indent.pdf：没有文字层的合同正文首页（300 dpi 黑白整页图，虚构的当事人），1 页，A4。

研发测试包 10 号股东协议的译文（2026-12-01 复测）：正文首句“This SHAREHOLDERS' AGREEMENT (this “Agreement”) is entered into
on [____], / 2013 among:”首行缩进、第二行回到左边距、只有一小截。两行左右重叠不到较短一行的六成、第二行又比第一行靠左，
按“比块宽出去的行不并”拆成了两块，分开翻译：“于[____]订立：”“2013年由以下各方订立：”，首句语序错乱。

- 首行缩进的一段：首行从 108 pt 起、两端对齐到 523 pt，第二行从 72 pt 起、只有“2013 among:”；
- 首行缩进的一段，三行：首行 108 pt，后两行 72 pt；
- 小标题“Definitions.”从 108 pt 起、只占半行，下一行正文从 72 pt 起：两段（小标题没排到右边距）；
- 悬挂缩进的一条：“(1)”在 72 pt，正文从 108 pt 起、各行都在 108 pt；
- 居中的“RECITALS”，下一行正文从 72 pt 起：两段。
标准答案（--scan-blocks）：两段首行缩进的段落各是一块（2 行、3 行）；“Definitions.”与下面的正文、“RECITALS”与下面的正文各是两块；
  “(1)”一条是一块。

第 2 页：权利要求（US20040163766A1 第 25 页，2026-12-01 复测：段与段之间没有空行，上一条的末行与下一条的首行并成一块，
权利要求 7 的首行挤进了权利要求 6 末项的框里，3、4、5 与上一项并成一块）。10 pt、行距 12 pt，句点不到 1.3 pt：
- 一段悬挂缩进的末项，末行“said chamber.”没排到右边；
- “2. A plasma processing apparatus, comprising”首行缩进，只有一行；
- “3.”首行缩进，第二行“tor for moving said magnets.”回到左边距、没排到右边；
- “4.”首行缩进，第二行“frequency emitting coil within said re-entrant vessel.”在左边距、排到了右边；
- “5.”首行缩进，第二行回到左边距；
- “(b)”一条：首行在左边距、排到右边并以句点收尾，续行缩进（悬挂缩进）：仍是一块。
标准答案：末项、2、3、4、5、(b) 各是一块（3、4、5、(b) 各两行）。

第 3 页：句点与冒号（2026-12-01 发布前审查：冒号的下点被当成句点，“条件如下：”与下面缩进的 (a) 拆开）。四组版式相同的两行：
上一行在左边距、没排到右边，下一行缩进；只是上一行末尾一组是句点、一组是冒号（下点略靠右，是这一行最右边的墨迹），
12 pt 与 10 pt（句点不到 1.3 pt）各一对。
标准答案：句点的两组各拆成两块，冒号的两组各是一块（两行）。
"""
import sys

from PIL import Image, ImageDraw, ImageFont

W, H = 595.0, 842.0
DPI = 300
S = DPI / 72
SERIF = "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"
out = sys.argv[1] if len(sys.argv) > 1 else "scan-indent.pdf"


def font(size: float) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(SERIF, round(size * S))


def width(dr: ImageDraw.ImageDraw, s: str, size: float = 12) -> float:
    return dr.textlength(s, font=font(size)) / S


def put(dr: ImageDraw.ImageDraw, x: float, base: float, s: str, size: float = 12) -> float:
    dr.text((x * S, base * S), s, font=font(size), fill=0, anchor="ls")
    return x + dr.textlength(s, font=font(size)) / S


def justified(dr: ImageDraw.ImageDraw, x: float, base: float, line: str, right: float = 523, size: float = 12) -> None:
    words = line.split(" ")
    gap = (right - x - sum(width(dr, w, size) for w in words)) / (len(words) - 1)
    at = x
    for w in words:
        at = put(dr, at, base, w, size) + gap


im = Image.new("L", (round(W * S), round(H * S)), 255)
dr = ImageDraw.Draw(im)
PITCH = 14.5
# 首行缩进、第二行只有一小截
justified(dr, 108, 100, "This SHAREHOLDERS' AGREEMENT (this “Agreement”) is entered into on [____],")
put(dr, 72, 100 + PITCH, "2013 among:")
# 首行缩进的三行段
justified(dr, 108, 150, "The Shareholders and the Company desire to enter into this Agreement in order")
justified(dr, 72, 150 + PITCH, "to set out the terms governing the management of the Company and the relationship of")
put(dr, 72, 150 + 2 * PITCH, "the Shareholders as shareholders of the Company.")
# 只占半行的小标题，下一行回到左边距
put(dr, 108, 215, "Definitions.")
justified(dr, 72, 215 + PITCH, "The following terms used herein shall have the meanings set forth below in this Clause:")
put(dr, 72, 215 + 2 * PITCH, "each of them applies to the whole of this Agreement.")
# 悬挂缩进的一条
put(dr, 72, 280, "(1)")
justified(dr, 108, 280, "North Harbour Composite Investments Asia (Cayman) Limited, an exempted company")
justified(dr, 108, 280 + PITCH, "incorporated under the laws of the Cayman Islands with limited liability, with its")
put(dr, 108, 280 + 2 * PITCH, "registered office in George Town, Grand Cayman.")
# 居中的标题，下一行正文从左边距起
put(dr, 297.5 - width(dr, "RECITALS") / 2, 345, "RECITALS")
justified(dr, 72, 345 + PITCH, "On the date hereof, the authorised share capital of the Company is US$50,000 divided")
put(dr, 72, 345 + 2 * PITCH, "into 50,000 shares of par value of US$1.00 each.")
put(dr, 72, 798, "100001.1", 8)

page1 = im

im = Image.new("L", (round(W * S), round(H * S)), 255)
dr = ImageDraw.Draw(im)
P2 = 12
y = 100
justified(dr, 72, y, "wherein the re-entrant vessel is movable within the cham-", 300, 10)
justified(dr, 84, y + P2, "ber in at least a first direction to adjust the plasma", 300, 10)
put(dr, 84, y + 2 * P2, "within said chamber.", 10)
put(dr, 84, y + 3 * P2, "2. A plasma processing apparatus, comprising", 10)
justified(dr, 84, y + 4 * P2, "3. The apparatus of claim 2, further comprising an actua-", 300, 10)
put(dr, 72, y + 5 * P2, "tor for moving said magnets.", 10)
justified(dr, 84, y + 6 * P2, "4. The apparatus of claim 1, further comprising a radio", 300, 10)
justified(dr, 72, y + 7 * P2, "frequency emitting coil within said re-entrant vessel.", 300, 10)
justified(dr, 84, y + 8 * P2, "5. The apparatus of claim 1 or 2 wherein said re-entrant", 300, 10)
put(dr, 72, y + 9 * P2, "vessel is not evacuated.", 10)
justified(dr, 72, y + 11 * P2, "(b) The apparatus has a coil and the coil is wound once.", 300, 10)
put(dr, 96, y + 12 * P2, "It is driven by an RF source.", 10)
page2 = im

im = Image.new("L", (round(W * S), round(H * S)), 255)
dr = ImageDraw.Draw(im)
def colon(dr: ImageDraw.ImageDraw, x: float, base: float, size: float) -> None:
    """A colon as a scan can show it: two round dots, the lower one a little further right (a slightly skewed page),
    so that the lower dot is the rightmost mark of the line."""
    d = 0.13 * size
    for cx, cy in ((x + d, base - 0.45 * size + d / 2), (x + d + 0.35, base - d / 2)):
        dr.ellipse([(cx - d / 2) * S, (cy - d / 2) * S, (cx + d / 2) * S, (cy + d / 2) * S], fill=0)


for k, (size, pitch, end) in enumerate([(12, 14.5, "."), (12, 14.5, ":"), (10, 12, "."), (10, 12, ":")]):
    y = 100 + 90 * k
    justified(dr, 72, y, "The Company shall give notice to every Shareholder of the meeting", 400, size)
    at = put(dr, 72, y + pitch, "on the terms set out in the following paragraph" + (end if end == "." else ""), size)
    if end == ":":
        colon(dr, at + 0.3, y + pitch, size)
    justified(dr, 108, y + 2 * pitch, "(a) the notice shall state the place, the date and the", 400, size)
    put(dr, 108, y + 3 * pitch, "hour of the meeting;", size)
pages = [page1, page2, im]
bw = [p.point(lambda v: 0 if v < 160 else 255).convert("1") for p in pages]
bw[0].save(out, resolution=DPI, save_all=True, append_images=bw[1:])
