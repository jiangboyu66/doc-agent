"""生成测试夹具 scan-witness.pdf：没有文字层的签署页（300 dpi 黑白整页图，虚构的当事人），1 页，A4。

研发测试包 10 号股东协议第 24 页（2026-12-01 复核 1.2.7 的分块，逐处对回成品）：
  - 见证人的手写签名“Huang Xiaojing”里，断开的大写 H、X 和 i 不在连笔笔画的外接框里，大小又像字形，排进了左边
    “in the presence of:”那一块：块换成译文时连同这几笔一起抹掉，成品里签名缺了 H 和 Xi；
  - 签名下面印的姓名“HUANG XIAOJING”，“JING”被签名的降部连进了笔画，“HUANG XIAO”另成一块：一个人名一半进了
    译文、一半留着原文。另一组签署栏里同一个姓名整行压在签名的外接框里，整行留在底图上。

- 两组签署栏：左栏 72 pt 起“SIGNED by …”“for and on behalf of”两行的当事人名称、“in the presence of:”（12 pt，行距 14.5 pt），
  305 pt 一列“)”，右边当事人的手写签名（连笔的粗曲线）。
- 见证人：“in the presence of:”后面手写的签名（不碰上一行的字）：一个高约 19 pt 的大写 H（断开的一笔）、一段连笔、一个高约 19 pt 的 X、一笔 i、
  再一段连笔；第一组的末一段连笔有一条降部，一直拉到下面印的姓名最后两个字母上（连在一起）；第二组的降部从姓名旁边经过，
  姓名整行在签名的外接框里。
- 签名下：粗体“HUANG XIAOJING”，再下一行“Solicitor, Hong Kong SAR”。
标准答案（--scan-blocks）：手写的 H、X 和各段连笔都留在底图上，没有块盖住；“in the presence of:”与“SIGNED by …”那几行在块里；
  每组的“HUANG XIAOJING”整行留在底图上（不拆成一半在块里、一半在底图上）；“Solicitor, Hong Kong SAR”在块里。"""
import math
import random
import sys

from PIL import Image, ImageDraw, ImageFont

W, H = 595.0, 842.0
DPI = 300
S = DPI / 72
SERIF = "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"
SERIF_B = "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf"
out = sys.argv[1] if len(sys.argv) > 1 else "scan-witness.pdf"


def font(size: float, bold: bool = False) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(SERIF_B if bold else SERIF, round(size * S))


def put(dr: ImageDraw.ImageDraw, x: float, base: float, s: str, size: float = 12, bold: bool = False) -> float:
    f = font(size, bold)
    dr.text((x * S, base * S), s, font=f, fill=0, anchor="ls")
    return x + dr.textlength(s, font=f) / S


def stroke(dr: ImageDraw.ImageDraw, pts: list[tuple[float, float]], width: float = 1.2) -> None:
    dr.line([(x * S, y * S) for x, y in pts], fill=0, width=round(width * S), joint="curve")


def cursive(dr: ImageDraw.ImageDraw, x: float, base: float, w: float, h: float, seed: int, loop: float = 0.0) -> None:
    """一段连笔：在基线上方 h 高的范围里起伏的曲线；loop：在六成处拉下一个这么深的圈（g 的降部），与曲线连成一笔。"""
    r = random.Random(seed)
    pts = []
    for t in range(40):
        pts.append((x + t / 39 * w + r.uniform(-0.6, 0.6), base - h / 2 + math.sin(t / 39 * 11 + seed) * h / 2))
        if loop and t == 24:
            px, py = pts[-1]
            pts += [(px - 2, py + loop), (px + 3, py + loop + 1), (px + 1, py)]
    pts += [(x + w + 1, base + 0.3 * h), (x + w - 3, base + 0.45 * h), (x + w + 4, base - 0.1 * h)]  # a hook at the end
    stroke(dr, pts)


im = Image.new("L", (round(W * S), round(H * S)), 255)
dr = ImageDraw.Draw(im)
put(dr, 108, 80, "IN WITNESS WHEREOF, the Parties have executed this Agreement as of the date first")
put(dr, 72, 94, "written above.")
for k, (who, party, seed, touch) in enumerate([("WCIM LIMITED", ["WELKIN EDUCATION", "INVESTMENTS I, L.P."], 3, True),
                                              ("JOHNNY KONG", ["THINK BEST", "INVESTMENTS LIMITED"], 7, False)]):
    top = 150 + k * 300
    rows = [f"SIGNED by {who}", "for and on behalf of", *party, "in the presence of:"]
    for j, row in enumerate(rows):
        if j < len(rows) - 1:  # the last, "in the presence of:", with the witness's signature below
            put(dr, 72, top + j * 14.5, row, 12, bold=row.startswith("SIGNED"))
        put(dr, 305, top + j * 14.5, ")", 12)
    cursive(dr, 330, top + 10, 120, 30, seed)  # the party's signature
    stroke(dr, [(340, top + 30), (352, top - 8), (365, top + 26)])
    base = top + (len(rows) - 1) * 14.5  # the witness signs on the line of "in the presence of:"
    x = put(dr, 72, base, "in the presence of:", 12) + 6.5
    stroke(dr, [(x + 1, base - 11.5), (x + 0.5, base + 7.5)])  # H, 19 pt tall: two stems and a bar, one piece
    stroke(dr, [(x + 9, base - 11.5), (x + 9.5, base + 7.5)])
    stroke(dr, [(x + 1, base - 2), (x + 9.5, base - 3)])
    cursive(dr, x + 14, base + 2, 30, 8, seed + 1, loop=14)  # "uang", apart from the H, its g's loop deep below the line
    xx = x + 50
    stroke(dr, [(xx, base - 11), (xx + 9.5, base + 8)])  # X, 19 pt tall: two crossing strokes, one piece
    stroke(dr, [(xx + 9.5, base - 11), (xx, base + 8)])
    stroke(dr, [(xx + 11, base - 6), (xx + 11.5, base)])  # i: a stroke and its dot
    dr.ellipse([(xx + 10.6) * S, (base - 9.6) * S, (xx + 12.2) * S, (base - 8) * S], fill=0)
    cursive(dr, xx + 16, base + 1, 31, 8, seed + 2)  # "aojing"
    name_base = base + 32
    name_end = put(dr, 156, name_base, "HUANG XIAOJING", 12, bold=True)
    if touch:  # the descender runs down onto the last letters of the printed name
        stroke(dr, [(xx + 45, base + 3), (xx + 42, base + 20), (name_end - 12, name_base - 5), (name_end - 5, name_base - 7)])
    else:  # down beside the name's right end: the name inside the signature's box, untouched
        stroke(dr, [(xx + 45, base + 3), (xx + 47, base + 20), (name_end + 8, name_base - 2), (name_end + 14, name_base - 4)])
    put(dr, 148, name_base + 14, "Solicitor, Hong Kong SAR", 12)
put(dr, 270, 800, "Signature Page", 11)

im.point(lambda v: 0 if v < 160 else 255).convert("1").save(out, resolution=DPI)
