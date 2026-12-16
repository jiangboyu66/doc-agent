"""生成测试夹具 slides.pptx / slides.ppt / photo.png / photo.jpg（上传时转换为 Word）。
  - 第 1 张：标题 + 副标题
  - 第 2 张：标题 + 多级项目符号（加粗、红色文字）+ 演讲者备注
  - 第 3 张：标题 + 表格 + 图片 + 普通文本框
  - 第 4 张：隐藏的幻灯片
  python slides.py test/fixtures
  soffice --headless --convert-to ppt --outdir test/fixtures test/fixtures/slides.pptx   # → slides.ppt
"""
import io, os, sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from PIL import Image, ImageDraw

OUT = sys.argv[1]

def image(fmt, w, h):
    im = Image.new("RGB", (w, h), (240, 248, 255))
    d = ImageDraw.Draw(im)
    d.rectangle([20, 20, w - 20, h - 20], outline=(30, 60, 120), width=6)
    d.ellipse([w // 3, h // 3, 2 * w // 3, 2 * h // 3], fill=(200, 60, 60))
    b = io.BytesIO(); im.save(b, fmt); return b.getvalue()

png = image("PNG", 640, 400)
open(os.path.join(OUT, "photo.png"), "wb").write(png)
open(os.path.join(OUT, "photo.jpg"), "wb").write(image("JPEG", 300, 900))

prs = Presentation()
s = prs.slides.add_slide(prs.slide_layouts[0])
s.shapes.title.text = "季度研究汇报"
s.placeholders[1].text = "课题组 · 2026 年第四季度"

s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = "主要进展"
tf = s.placeholders[1].text_frame
tf.text = "完成数据采集"
p = tf.add_paragraph(); p.text = "共 1200 份样本"; p.level = 1
p = tf.add_paragraph(); r = p.add_run(); r.text = "模型精度提升到 "; r2 = p.add_run(); r2.text = "92%"; r2.font.bold = True; r2.font.color.rgb = RGBColor(0xC0, 0, 0)
s.notes_slide.notes_text_frame.text = "这里强调样本量足够。"

s = prs.slides.add_slide(prs.slide_layouts[5])
s.shapes.title.text = "实验结果"
rows = [["方法", "精度"], ["基线", "85%"], ["本文", "92%"]]
t = s.shapes.add_table(3, 2, Inches(0.5), Inches(1.5), Inches(4), Inches(1.5)).table
for i, row in enumerate(rows):
    for j, v in enumerate(row):
        t.cell(i, j).text = v
s.shapes.add_picture(io.BytesIO(png), Inches(5), Inches(1.5), Inches(4), Inches(2.5))
tb = s.shapes.add_textbox(Inches(0.5), Inches(5.5), Inches(8), Inches(1))
tb.text_frame.text = "注：精度为五次实验的平均值。"

s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = "备用材料"
s.placeholders[1].text = "不在会上展示"
s._element.set("show", "0")

prs.save(os.path.join(OUT, "slides.pptx"))
