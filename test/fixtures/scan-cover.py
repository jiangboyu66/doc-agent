"""生成测试夹具 scan-cover.pdf：没有文字层的合同封面、目录页和正文首页（300 dpi 黑白整页图，虚构的当事人），3 页，A4。

研发测试包 10 号股东协议的译文（2026-12-01 复测，用户反馈“首页标题未居中对齐，目录字体大小不一，下横线与对应字体长度不符合”）：
  - 封面的标题、各方名称都居中、粗体，译文“股东协议”靠在原标题的左端，常规体；
  - 目录各条带一长串引导点，按字形量字高时量到的全是点，“SHARE CAPITAL”一条的字号推成 5 pt，译文只有别的条目一半大；
    各条单独量出来的字号又在 11.5–13.5 pt 之间跳；
  - 全大写、没有下降字母的标题（“SHAREHOLDERS' AGREEMENT”“RECITALS”“1.1 Definitions.”），下划线不碰字，落在块的范围以外，
    留在底图上：译文比原文短，线比字长；带下降字母的小标题（“Resolutions of Shareholders' Meeting.”）线和 g 连在一起，
    跟着字抹掉了，译文也没有下划线。

- 第 1 页（封面）：粗体 14 pt 标题居中；常规体 12 pt 的“among”“and”居中；四个粗体 12 pt 的当事人名称居中，长短不一；
  页脚左边距上的文件号“100001.1”（8 pt）。
- 第 2 页（目录）：粗体“TABLE OF CONTENTS”居中，右边粗体“Page”；八条粗体大写的条目，条号在 72 pt，名称从 108 pt 起，
  引导点一直排到 520 pt 前的页码；目录下面一行常规体的“SCHEDULE 1  SHAREHOLDING STRUCTURE”。
- 第 3 页（正文）：粗体、带下划线的标题居中；一段正文；常规体、带下划线的“RECITALS”居中；粗体的“1. DEFINITIONS”；
  “1.1”后带下划线的“Definitions.”；“3.2”后带下划线的小标题“Resolutions of Shareholders' Meeting.”（线碰到 g 的降部），后面接着正文。
标准答案（--scan-blocks）：封面的标题与各方名称居中、粗体，“among”“and”居中、不是粗体；目录各条名称字号相同、不居中，
  “TABLE OF CONTENTS”居中；第 3 页标题与“RECITALS”整行划线、居中，它们的下划线不留在底图上；“Definitions.”与小标题记为首行一段划线，
  起止落在小标题上；正文不是粗体。
"""
import sys

from PIL import Image, ImageDraw, ImageFont

W, H = 595.0, 842.0
DPI = 300
S = DPI / 72
SERIF = "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"
SERIF_B = "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf"
out = sys.argv[1] if len(sys.argv) > 1 else "scan-cover.pdf"
MID = W / 2


def font(size: float, bold: bool = False) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(SERIF_B if bold else SERIF, round(size * S))


def width(dr: ImageDraw.ImageDraw, s: str, size: float, bold: bool = False) -> float:
    return dr.textlength(s, font=font(size, bold)) / S


def put(dr: ImageDraw.ImageDraw, x: float, base: float, s: str, size: float = 12, bold: bool = False, under: float = 0.0) -> float:
    """``under``：下划线在基线下多少 pt（0：不划线）"""
    f = font(size, bold)
    dr.text((x * S, base * S), s, font=f, fill=0, anchor="ls")
    end = x + dr.textlength(s, font=f) / S
    if under:
        dr.rectangle([x * S, (base + under) * S, end * S, (base + under + 0.7) * S], fill=0)
    return end


def centre(dr: ImageDraw.ImageDraw, base: float, s: str, size: float = 12, bold: bool = False, under: float = 0.0) -> None:
    put(dr, MID - width(dr, s, size, bold) / 2, base, s, size, bold, under)


def body(dr: ImageDraw.ImageDraw, x: float, base: float, lines: list[str], size: float = 12, pitch: float = 14.5) -> float:
    """两端对齐到 523 pt（末行不拉开），合同正文的排法"""
    for k, line in enumerate(lines):
        words = line.split(" ")
        if k == len(lines) - 1 or len(words) < 2:
            put(dr, x, base, line, size)
        else:
            gap = (523 - x - sum(width(dr, w, size) for w in words)) / (len(words) - 1)
            at = x
            for w in words:
                at = put(dr, at, base, w, size) + gap
        base += pitch
    return base


pages = []
# 第 1 页：封面
im = Image.new("L", (round(W * S), round(H * S)), 255)
dr = ImageDraw.Draw(im)
centre(dr, 200, "SHAREHOLDERS' AGREEMENT", 14, True)
centre(dr, 272, "among", 12)
for base, name in [(312, "NORTH HARBOUR COMPOSITE INVESTMENTS ASIA (CAYMAN) LIMITED"), (352, "THINK WELL INVESTMENTS LIMITED"),
                   (392, "GREEN VALLEY EDUCATION INVESTMENTS I, L.P."), (472, "NORTH HARBOUR ASIA INVESTMENTS (CAYMAN) LIMITED")]:
    centre(dr, base, name, 12, True)
centre(dr, 432, "and", 12)
put(dr, 72, 798, "100001.1", 8)
pages.append(im)

# 第 2 页：目录
im = Image.new("L", (round(W * S), round(H * S)), 255)
dr = ImageDraw.Draw(im)
centre(dr, 56, "TABLE OF CONTENTS", 12, True)
put(dr, 496, 72, "Page", 12, True, under=1.5)
entries = ["DEFINITIONS AND CONSTRUCTION", "SHARE CAPITAL", "SHAREHOLDERS' MEETING", "BOARD OF DIRECTORS", "TRANSFER OF SHARES",
           "REGISTRATION RIGHTS", "CONFIDENTIALITY", "MISCELLANEOUS PROVISIONS"]
pagenos = ["1", "4", "4", "5", "7", "10", "16", "19"]
dot = width(dr, ".", 12, True)
for k, (entry, no) in enumerate(zip(entries, pagenos)):
    base = 98 + 20 * k
    put(dr, 72, base, f"{k + 1}.", 12, True)
    end = put(dr, 108, base, entry, 12, True)
    nx = 520 - width(dr, no, 12, True)
    put(dr, end + 1, base, "." * int((nx - end - 2) / dot), 12, True)
    put(dr, nx, base, no, 12, True)
put(dr, 72, 274, "SCHEDULE 1", 12)
put(dr, 160, 274, "SHAREHOLDING STRUCTURE", 12)
put(dr, 72, 798, "100001.1", 8)
pages.append(im)

# 第 3 页：正文首页
im = Image.new("L", (round(W * S), round(H * S)), 255)
dr = ImageDraw.Draw(im)
centre(dr, 80, "SHAREHOLDERS' AGREEMENT", 12, True, under=1.8)
y = body(dr, 72, 116, [
    "This SHAREHOLDERS' AGREEMENT (this Agreement) is entered into on the date set",
    "out above among the persons whose names and addresses are listed in the schedule",
    "to this agreement, each of whom has agreed to be bound by the terms set out below.",
])
centre(dr, y + 18, "RECITALS", 12, False, under=1.8)
y = body(dr, 72, y + 50, [
    "The Shareholders and the Company desire to enter into this Agreement in order to set",
    "out the terms governing the management of the Company and their relationship.",
])
put(dr, 72, y + 20, "1.", 12, True)
put(dr, 108, y + 20, "DEFINITIONS", 12, True)
put(dr, 72, y + 48, "1.1", 12)
put(dr, 108, y + 48, "Definitions.", 12, False, under=1.8)
y = body(dr, 108, y + 76, ["The following terms used herein shall have the meaning set forth below:"]) + 14
put(dr, 72, y, "3.2", 12)
end = put(dr, 108, y, "Resolutions of Shareholders' Meeting.", 12, False, under=2.4)
words = "The Chairman of the Board shall preside".split(" ")
gap = (523 - end - 4 - sum(width(dr, w, 12) for w in words)) / (len(words) - 1)
at = end + 4
for w in words:
    at = put(dr, at, y, w, 12) + gap
body(dr, 108, y + 14.5, [
    "as chairman of the general meetings. Subject to Applicable Law, a resolution in",
    "writing signed by each of the Shareholders shall be as valid and effective as a",
    "resolution passed at a general meeting of the Company duly convened and held.",
])
put(dr, 72, 798, "100001.1", 8)
put(dr, MID - 3, 798, "1", 10)
pages.append(im)

bw = [p.point(lambda v: 0 if v < 160 else 255).convert("1") for p in pages]
bw[0].save(out, resolution=DPI, save_all=True, append_images=bw[1:])
