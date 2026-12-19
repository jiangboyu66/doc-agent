"""生成 pdf2word 图片输入（1.5.0）的测试夹具：
  scan-page.png        scan-turned.pdf 第 1 页的整页黑白扫描图（1 位，1275×1650），pHYs 记 150 dpi
                       → 包成的 PDF 页面与原页一样是 612×792，转出的 document.xml 与 scan-turned.pdf --pages 1 逐字节相同
  scan-page-exif.jpg   同一张图逆时针转 90° 存成灰度 JPEG，EXIF 方向 6（手机拍照的写法）→ 转正后同样分成 15 块
  interlaced-rgba.png / plain-rgba.png    16 位 RGBA，Adam7 隔行 / 不隔行（ImageMagick 生成，见下）
  interlaced-gray2.png / plain-gray2.png  2 位灰度，Adam7 隔行 / 不隔行

  python3 scan-page.py scan-turned.pdf
  convert -size 37x23 gradient:red-blue -alpha set -channel A -fx 'i/w' -interlace PNG interlaced-rgba.png
  convert -size 37x23 gradient:white-black -interlace PNG -define png:bit-depth=2 -define png:color-type=0 interlaced-gray2.png
  convert interlaced-rgba.png -interlace none plain-rgba.png
  convert interlaced-gray2.png -interlace none plain-gray2.png"""
import sys

from PIL import Image
from pypdf import PdfReader

src = sys.argv[1] if len(sys.argv) > 1 else "scan-turned.pdf"
im = PdfReader(src).pages[0].images[0].image
im.save("scan-page.png", dpi=(150, 150), optimize=True)
exif = Image.Exif()
exif[0x0112] = 6
im.convert("L").rotate(90, expand=True).save("scan-page-exif.jpg", exif=exif, quality=30, dpi=(150, 150))
