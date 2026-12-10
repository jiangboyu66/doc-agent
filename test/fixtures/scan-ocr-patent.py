"""生成测试夹具 scan-ocr-patent.pdf：WIPO 公开小册子那种"文字替换式"扫描页上的日文专利说明书（内容为虚构）。
每页一张整页扫描图（只剩页眉），识别出的字按识别框一块一块画在图上：
  - 识别框的左右端参差：满行的右端在 513–526pt 之间，续行从 113.8–117.6pt 起排，以左括号开头的行再靠右；
  - 字号按字种给、逐块忽大忽小（8.5–11.5pt），块与块之间按两端对齐的字距留空，没认出的字留下更宽的空隙；
  - 段落号被拆成两块（"[001" "8]"），附图说明的图号也是（"[ 図" "5 ]"）；
  - 长音 "ー" 认成破折号 "—"，落在行首；
  - 引用文献里的英文词被拆开（"Snave" "L" / "y"、"Se" "itz"），词间空隙 14–20pt；
  - "構成" 和权利要求按要素分行，要素行缩进一字，"(1)乃至(9)のいずれかに記載の映像処理装置。" 另起一行；
  - 符号说明一项接一项，项与项之间 15–17pt；
  - 一段话跨页，下一页的续行字号比上一页小。
  - 权利要求最后一个要素停在页末（末行没排满），下一页页首一行 "請求項2に記載の映像処理装置。" 写完这句。
易错点（2026-12-04 WO2017038541A1 100 页版，会话 10e5bfd1）：一段话断成好几段分别翻译——折行处的右端没到边、下一行以窄字
开头；续行左端偏开三四磅；"[001" 后的大间距当成制表位；破折号当成列表符号；英文词距当成制表位；跨页续行字号不同；
要素行、"に記載の" 行另起一段，译文按日文语序逐行译出。
2026-12-10 会话 f0c400b3：跨页时上一段末行没排满就不接，"根据权利要求2所述的视频处理装置" 被拆到下一段。
标准答案：每个段落号一段；"構成" 的每一项、每项权利要求一段（跨页的也是）；符号说明一段；附图说明每个图号一段。"""
import io
import random
import sys

from PIL import Image, ImageDraw, ImageFont
from pypdf import PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, NameObject, NumberObject
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfgen import canvas

W, H = 595.0, 842.0
K = 150 / 72
PW, PH = round(W * K), round(H * K)
SANS = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
out = sys.argv[1] if len(sys.argv) > 1 else "scan-ocr-patent.pdf"
pdfmetrics.registerFont(UnicodeCIDFont("HeiseiMin-W3"))
JP = "HeiseiMin-W3"
rnd = random.Random(20261204)
draft = io.BytesIO()
c = canvas.Canvas(draft, pagesize=(W, H), pageCompression=1)
c.setCreator("doc-agent test fixture")
PITCH = 15.5  # 行距：WIPO 原件是 24pt，全文行多、按全文最常见的行距判断；夹具只有三页，取不超过 1.75 个字号的行距
BOXES: list[tuple[float, float, float, str, str]] = []  # (x, 基线, 字号, 字体, 文字)


def page(n: int):
    im = Image.new("L", (PW, PH), 255)
    dr = ImageDraw.Draw(im)
    font = ImageFont.truetype(SANS, round(10 * K))
    dr.text((60 * K, 40 * K), "WO 2099/000001", fill=0, font=font, anchor="ls")
    dr.text((W / 2 * K, 40 * K), str(n), fill=0, font=font, anchor="ls")
    dr.text(((W - 160) * K, 40 * K), "PCT/ZZ2099/000001", fill=0, font=font, anchor="ls")
    return im


def place(im):
    buf = io.BytesIO()
    im.save(buf, "PNG")
    buf.seek(0)
    c.drawImage(ImageReader(buf), 0, 0, W, H)
    for x, y, size, font, text in BOXES:
        c.setFont(font, size)
        c.drawString(x, H - y, text)
    BOXES.clear()
    c.showPage()


def width(text: str, size: float, font: str) -> float:
    return pdfmetrics.stringWidth(text, font, size)


def chunks(text: str) -> list[str]:
    """识别框：日文按 2–5 个字一块，英文按词（空格处断开）。"""
    out, k = [], 0
    while k < len(text):
        if text[k].isascii() and text[k] != " ":
            j = k
            while j < len(text) and text[j].isascii() and text[j] != " ":
                j += 1
            out.append(text[k:j])
            k = j
        elif text[k] == " ":
            k += 1
        elif text[k] == "—":
            out.append("—")
            k += 1
        else:
            n = rnd.randint(2, 5)
            j = k
            while j < len(text) and j - k < n and not text[j].isascii() and text[j] != "—":
                j += 1
            out.append(text[k:j])
            k = j
    return out


def line(y: float, x0: float, text: str, x1: float | None = None, size: float = 10.5, wide: dict[int, float] | None = None):
    """一行识别文字：x1 给出时按两端对齐铺满到 x1（块间留出相等的空），否则按自然宽度排。wide：第几块之前多留的空隙。"""
    parts = chunks(text)
    latin = [p.isascii() or p == "—" for p in parts]  # 认成破折号的长音按西文字体画
    sizes = [size - 1.0 if lt else size + rnd.choice([-1.0, -0.5, 0.0, 0.0, 0.5]) for p, lt in zip(parts, latin)]
    fonts = ["Helvetica" if lt else JP for lt in latin]
    natural = sum(width(p, s, f) for p, s, f in zip(parts, sizes, fonts))
    extra = sum((wide or {}).values())
    gaps = len(parts) - 1
    if x1 is not None and natural + extra + 1.2 * gaps > x1 - x0:
        raise SystemExit(f"line too long ({natural + extra + 1.2 * gaps:.0f} > {x1 - x0:.0f}): {text}")
    gap = (x1 - x0 - natural - extra) / max(1, gaps) if x1 is not None else 2.5
    x = x0
    for k, (p, s, f) in enumerate(zip(parts, sizes, fonts)):
        x += (wide or {}).get(k, 0.0)
        BOXES.append((x, y, s, f, p))
        x += width(p, s, f) + gap


def label(y: float, x: float, pieces: list[str], gap: float = 0.0, size: float = 9.0) -> float:
    """段落号、图号：几块之间隔 gap（识别框之间的空隙），返回最后一块的右端。"""
    for t in pieces:
        font = JP if any(ord(ch) > 127 for ch in t) else "Helvetica"
        BOXES.append((x, y, size, font, t))
        x += width(t, size, font) + gap
    return x - gap


# ---- 第 1 页：说明书 -------------------------------------------------------------------------------------------------
im = page(1)
y = 90.0
label(y, 72.2, ["[001", "8]"], gap=6.4, size=8.0)
line(y, 127.0, "なお、以下の説明では、カメラ装置を特に区別する必要がない場合、単に雲台3", 522.0)
y += PITCH
line(y, 115.5, "0_Nを特に区別する必要がない場合には、単に雲台と称し、制御部によって向きが", 513.0)  # 右端差一个字
y += PITCH
line(y, 114.2, "調整される。")
y += PITCH
label(y, 72.2, ["[0019]"], size=9.0)
line(y, 126.5, "映像処理装置では、取得部によって、各カメラ装置から入力画像フレ", 522.0, size=10.0)
y += PITCH
line(y, 114.0, "—ムFが順次取得され、前処理部に供給される。前処理部は、フレームに", 520.5, size=10.0)
y += PITCH
line(y, 117.6, "所定の前処理を施して、映像処理部に供給する。", size=10.0)  # 左端偏开 3.8pt
y += PITCH
label(y, 72.2, ["[0020]"], size=9.0)
line(y, 126.5, "なお、ストラクチャフロムモーションについては、例えば、「Noah Snave L", 521.5, size=9.5)
y += PITCH
line(y, 114.0, "y, Steven M. Se itz, Richard Szeliski, Photo tourism: Exploring photo col", 524.5, size=10.0, wide={3: 8.0, 5: 12.0})
y += PITCH
line(y, 114.5, "lections in 3D, ACM Transactions on Graphics, 2006」などに具体的", 525.0, size=10.0)
y += PITCH
line(y, 115.0, "に記載されている。", size=10.0)
y += PITCH
label(y, 72.2, ["[0021]"], size=9.0)
line(y, 127.2, "注視点算出部は、注目被写体の注目位置を、フレームごとに算出", 522.0, size=11.5)
y += PITCH
line(y, 114.7, "する。カメラ姿勢補正部は、注目位置に基づいて、補正後の入力画像フレ", 521.0, size=11.5)
place(im)

# ---- 第 2 页：跨页续行、附图说明、"構成"、符号说明 --------------------------------------------------------------------
im = page(2)
y = 90.0
line(y, 114.5, "一厶を、撮像された時系列の順に出力画像フレーム出力部に供給する。", size=10.0)  # 字号比上一页小
y += PITCH + 4
x = label(y, 114.7, ["[ 図", "5 ]"], gap=1.4, size=8.0)
line(y, x + 3.3, "各カメラ装置で生成される画像フレームを時系列で表した図である。", 522.5, size=10.0)
y += PITCH
x = label(y, 114.7, ["[ 図", "6 ]"], gap=1.4, size=8.0)
line(y, x + 3.3, "画像フレームと補間画像フレームの関係を時系列で表した図である。", 521.5, size=10.0)
y += PITCH + 4
label(y, 72.2, ["[0286]"], size=9.0)
label(y, 121.2, ["( 1 0 )"], size=10.0)
y += PITCH
line(y, 125.8, "前記注目被写体を設定する設定部をさらに備える", size=10.0)
y += PITCH
line(y, 133.2, "( 1 )乃至（9 ) のいずれかに記載の映像処理装置。", size=10.0)
y += PITCH
label(y, 121.2, ["( 1 1 )"], size=10.0)
y += PITCH
line(y, 125.8, "前記処理部が処理した入力画像フレームに基づいて、出力画像フレームを出", 520.9, size=10.0)
y += PITCH
line(y, 114.0, "力する出力部をさらに備える", size=10.0)
y += PITCH
line(y, 133.2, "( 1 )乃至（1 0 ) のいずれかに記載の映像処理装置。", size=10.0)
y += PITCH + 6
line(y, 113.8, "符号の説明", size=11.5)
y += PITCH + 4
line(y, 129.4, "1 ,1A ,1B 映像処理システム， 10 ，11 映像処理装置， 13 統合映像処理", 520.6, size=10.0,
     wide={3: 12.4, 6: 16.5, 8: 17.1})
y += PITCH
line(y, 115.0, "装置， 20 カメラ装置， 30 雲台， 40 表示装置， 50 映像処理サーバ", 520.6, size=10.0,
     wide={2: 15.8, 5: 16.6, 8: 15.7})
y += PITCH
line(y, 126.2, "， 80 記録装置， 101 制御部， 102 入力部", size=10.0, wide={2: 16.7, 5: 16.3})
place(im)

# ---- 第 3 页：权利要求 ---------------------------------------------------------------------------------------------
im = page(3)
y = 90.0
line(y, 266.9, "請求の範囲", size=12.5)
y += PITCH + 2
label(y, 72.2, ["[請求項1]"], size=10.0)
line(y, 171.6, "異なる複数の視点位置において時系列で撮像された被写体を含む入力画", 530.0, size=10.0)
y += PITCH
line(y, 160.1, "像フレームに含まれる注目被写体に対する視点位置情報を取得する第1の", 529.5, size=10.0)
y += PITCH
line(y, 160.8, "取得部と、", size=10.0)
y += PITCH
line(y, 171.6, "前記視点位置情報が示す範囲で、前記注目被写体が出力画像フレーム上", 530.2, size=10.0)
y += PITCH
line(y, 159.8, "の特定位置に位置するように、前記入力画像フレームを処理する処理部と", size=10.0)
y += PITCH
line(y, 172.8, "を備える映像処理装置。", size=10.0)
y += PITCH
x = label(y, 72.2, ["[ 請 求 項", "2 ]"], gap=4.0, size=10.0)
line(y, 171.6, "前記視点位置情報は、前記注目被写体に対する視点位置の移動の開始位置", 530.2, size=10.0)
y += PITCH
line(y, 159.8, "と終了位置を示す情報であり、", size=10.0)
y += PITCH
line(y, 171.6, "前記時間情報は、前記入力画像フレームが撮像された時系列における開始", 530.7, size=10.0)
y += PITCH
line(y, 160.6, "時刻と終了時刻を示す情報である", size=10.0)
y += PITCH
line(y, 171.8, "請求項1に記載の映像処理装置。", size=10.0)
# 最后一个要素停在页末、下一页页首一行写完这句（2026-12-10 会话 f0c400b3，WO2017038541A1 第 5、14 项）
y = 760.0
x = label(y, 72.2, ["[ 請 求 項", "3 ]"], gap=4.0, size=10.0)
line(y, 171.6, "前記処理部は、前記撮像装置の光軸が前記注目被写体の方向を向くよう", 530.2, size=10.0)
y += PITCH
line(y, 160.1, "に、前記入力画像フレームを補正する", size=10.0)
place(im)

# ---- 第 4 页：上一项的结尾，下一项 ---------------------------------------------------------------------------------
im = page(4)
y = 90.0
line(y, 171.8, "請求項2に記載の映像処理装置。", size=10.0)
y += PITCH
label(y, 72.2, ["[請求項4]"], size=10.0)
line(y, 171.6, "前記出力部は、前記出力画像フレームを表示装置に出力する請求項3に記", 530.2, size=10.0)
y += PITCH
line(y, 160.4, "載の映像処理装置。", size=10.0)
place(im)
c.save()

# 扫描图改成 1 位黑白（扫描件的做法；reportlab 存成 RGB）
writer = PdfWriter(clone_from=PdfReader(io.BytesIO(draft.getvalue())))
for pg in writer.pages:
    images = pg["/Resources"]["/XObject"]
    for name in list(images):
        old = images[name].get_object()
        if old.get("/Subtype") != "/Image":
            continue
        w, h = int(old["/Width"]), int(old["/Height"])
        raw = old.get_data()
        mode = "RGB" if len(raw) >= 3 * w * h else "L"
        bits = Image.frombytes(mode, (w, h), raw[: (3 if mode == "RGB" else 1) * w * h]).convert("L").point(lambda v: 255 if v >= 128 else 0).convert("1")
        new = DecodedStreamObject()
        new.set_data(bits.tobytes())
        for key, value in (("/Type", NameObject("/XObject")), ("/Subtype", NameObject("/Image")), ("/Width", NumberObject(w)), ("/Height", NumberObject(h)),
                           ("/ColorSpace", NameObject("/DeviceGray")), ("/BitsPerComponent", NumberObject(1))):
            new[NameObject(key)] = value
        images[NameObject(name)] = writer._add_object(new.flate_encode())
with open(out, "wb") as f:
    writer.write(f)
