/**
 * PDF → 版面元素提取（pdf.js）
 *
 * 输出每页的：文字片段（位置/字体/字号/粗斜体/颜色）、水平与垂直线段（表格边框、下划线、分隔线）、
 * 填充矩形（底纹）、位图（编码为 PNG）。坐标统一为"页面左上角为原点、单位 pt、y 向下"。
 */

import { pdfjsDataOptions } from "./render.js";
import zlib from "node:zlib";
import { crc32 } from "../../documents/docx/zip.js";
import { symbolChar } from "../../documents/docx/symbolFont.js";
import { isSafeFamily, isSmallCapsFont, parseFontName, measureWord, type FontInfo } from "./fonts.js";
import { darkenFaint, deskewPixels, faintInk, printInk, skewOf, splitScan, type ScanSplit } from "./scanLayer.js";
/** 黑白扫描页歪到多少度才转正（见下，1.4.16） */
const MONO_DESKEW_MIN = 0.5;

export { parseFontName };

export interface Span {
  text: string;
  x0: number; x1: number;
  top: number; bottom: number; baseline: number;
  size: number;
  font: string;
  bold: boolean;
  italic: boolean;
  color: string; // RRGGBB
  /** 按字体字宽计算的自然宽度（pt）；实际宽度明显更大 → 两端对齐拉开的行；稳定偏差 → 字符间距 */
  natural?: number;
  /** 该字体一个空格的宽度（pt） */
  spaceW?: number;
  /** PDF 中的原字体名（去掉子集前缀） */
  rawFont?: string;
  /** 数学字体（Computer Modern 数学、Cambria Math 等） */
  math?: boolean;
  /** 在 Word 目标字体中的宽度（pt）：用于逐行不折行校验；无内置字宽时为空 */
  wordW?: number;
  /** Word 目标字体中空格的宽度（pt） */
  wordSpaceW?: number;
  underline?: boolean;
  strike?: boolean;
  /** 没有文字编码的墨迹（Type 3 位图字形组成的行内公式 / 符号）：作为行内图片随文字排版，text 为占位符 U+FFFC */
  img?: ImageBox;
  /** Type 3 字体（字形由 PDF 自己描述，字符编码常不可靠；Word 中也没有这个字体） */
  type3?: boolean;
  /** 小型大写字母（小写字母用的是比普通小写字形更宽的小型大写字形，如 Elsevier 的 "ARTICLE INFO"） */
  smallCaps?: boolean;
  /** 字距加宽的文字（"A R T I C L E"）每个字符之后的额外间距（pt） */
  tracking?: number;
  /** 文字底色（Word 的突出显示 / 字符底纹，PDF 里是紧贴文字的填充矩形），RRGGBB */
  bg?: string;
  /** 画出来的填写线改写成的一串下划线（layout.ts inlineFillLines，流式模式） */
  fill?: boolean;
  /** 叠印在一串下划线上的填写值，已写进下划线串中间（layout.ts spliceFilledValues，流式模式）：原文里这一串下划线是一个词 */
  overlay?: boolean;
}

/**
 * 图像蒙版（stencil mask）：Type 3 位图字体的字形（老式 TeX/DVI 生成的 PDF 中公式、符号常用这种字体）、模板图像。
 * 它们没有文字编码，也不在路径里——不单独收集的话，公式和行内符号会整片消失。
 */
export interface MaskBox {
  x0: number; y0: number; x1: number; y1: number;
  color: string;
  /** 1 位位图，按行打包（每行 ceil(w/8) 字节），0 = 墨迹；纯色蒙版（填满整个单位方块）为 null */
  bits: Uint8Array | null;
  w: number; h: number;
  /** 页面坐标 → 位图像素坐标：u = a(X−ox) + b(Y−oy)，v = c(X−ox) + d(Y−oy)；px = u·w，py = (1−v)·h */
  inv: { ox: number; oy: number; a: number; b: number; c: number; d: number };
  /** 没有位图的字形（Type 3 字体的矢量字形）：只能由画布渲染 */
  vector?: boolean;
}

export interface Seg { x0: number; y0: number; x1: number; y1: number; width: number; color: string; horizontal: boolean }
export interface FillRect { x0: number; y0: number; x1: number; y1: number; color: string }
export interface ImageBox {
  x0: number; y0: number; x1: number; y1: number;
  png: Buffer; pxW: number; pxH: number;
  behind?: boolean;
  /** 需要从 PDF 页面渲染的区域（矢量图、公式、首字下沉）：渲染后填入 png */
  render?: { page: number; kind: "figure" | "equation" | "dropcap" };
  /** 图片中包含的文字（替代文字，供屏幕阅读器与 Agent 理解） */
  alt?: string;
  /** 文字环绕时与旁边文字的间距（pt），按原 PDF 中图片与文字的实测距离；Word 默认只留 2pt，文字几乎贴着图片 */
  wrap?: { l: number; r: number; b: number };
  /** 从扫描页的位图层上裁下来的一块（见 scanLayer.ts）：graphic 是图、条码、线框，glyphs 是没被识别成文字的字 */
  scan?: "graphic" | "glyphs";
  /** 落在一行文字里的漏认字：那一行的基线与字号（作为行内图片插回这一行） */
  line?: { baseline: number; size: number };
  /** 固定在页面坐标上、不进入文字流（版心之外的页边装饰） */
  pinned?: boolean;
  /**
   * 写进 Word 时给调用方的标记（图片名 pdf2word-glyph / pdf2word-page N / pdf2word-form N）：glyph 是句子里没被识别成文字的字，
   * page 是第 N 页没有文字层、看得出是成行文字的整页图（调用方可以把它们识别成文字后替换掉）；
   * form 是第 N 页表单垫在文本框下面的格线图（格里的字已是文字，图不必再翻译）
   */
  role?: "glyph" | "page" | "form" | "scan" | "text";
  /** role 为 page、form、scan 时的页码（从 1 起）；role 为 text 时是"页码.块号"里的页码 */
  pageNo?: number;
  /** role 为 text（没有文字层的文字页上的一块文字，pdf2word-text 页.块）时的块号（从 1 起） */
  blockNo?: number;
}

/** 每页至多记下这么多条矢量路径的几何（超出的计入 vectorsLost）：图表密集的页面上几万条曲线不必都留着 */
export const VECTOR_CAP = 4000;

/** 矢量路径的一条绘制命令（页面坐标，pt，y 向下）：移到、直线到、三次贝塞尔曲线到（两个控制点 + 终点）、闭合 */
export type PathCmd = ["M", number, number] | ["L", number, number] | ["C", number, number, number, number, number, number] | ["Z"];

/**
 * 一次填充 / 描边的完整几何与样式（页面坐标）。关系图、流程图页按原样写成 Word 图形时用（见 diagram.ts）：
 * 方框、底色、连线、箭头逐条保留，文字另放进原位文本框
 */
export interface VectorPath {
  x0: number; y0: number; x1: number; y1: number;
  d: PathCmd[];
  /** 填充色 / 描边色（RRGGBB）；没有的一项不画 */
  fill?: string;
  stroke?: string;
  /** 线宽（pt，已乘上变换矩阵的缩放） */
  lw: number;
  /** 虚线的线段与间隔（pt）；实线时省略 */
  dash?: number[];
  /** 线端：0 平头、1 圆头、2 方头；转角：0 尖角、1 圆角、2 斜角（PDF 的取值） */
  cap: number;
  join: number;
  /** 奇偶填充规则（PDF 的 f* / B*） */
  evenOdd?: boolean;
  /** 填充、描边的不透明度（0–1，不透明时省略） */
  fillAlpha?: number;
  strokeAlpha?: number;
}

/** 一条已绘制的路径（用于识别矢量图） */
export interface PathBox {
  x0: number; y0: number; x1: number; y1: number;
  curved: boolean;
  /** 含斜线（非水平/垂直） */
  diagonal: boolean;
  filled: boolean;
  stroked: boolean;
  fillColor: string;
  strokeColor: string;
}

export interface PageModel {
  index: number;
  width: number;
  height: number;
  /** 按与页面 /Rotate 不同的方向读取时的视口旋转角（渲染图片区域时用同一方向） */
  rotation?: number;
  spans: Span[];
  segs: Seg[];
  fills: FillRect[];
  images: ImageBox[];
  /** 无法转换的矢量图形（曲线等）数量 */
  vectorShapes: number;
  /** 全部已绘制的路径（含曲线、斜线） */
  paths: PathBox[];
  /** 全部已绘制路径的完整几何与样式（按绘制顺序，每页至多 VECTOR_CAP 条） */
  vectors?: VectorPath[];
  /** 没能记下几何的绘制：超出 VECTOR_CAP 的路径、图案 / 渐变填充（关系图页据此判断能不能按原样写成 Word 图形） */
  vectorsLost?: number;
  /** 图像蒙版（Type 3 位图字形等） */
  masks: MaskBox[];
  rotatedText: number;
  /** 压在扫描图上的不可见文字（OCR 识别层，文字渲染模式 3 / 7）的字符数：不转成正文 */
  ocrChars?: number;
  /** 旋转文字（坐标轴的竖排标题等）的外接框与文字：本身不转换，但图区域要把它们包进来，渲染时一并画出。
   * inFigure：已被包进某个渲染成图片的区域（文字随图保留）；否则这段文字在 Word 里没有了，计入文字完整性的缺失 */
  rotated?: Array<{ x0: number; y0: number; x1: number; y1: number; size: number; text: string; inFigure?: boolean }>;
  /** 铺满页面的黑白扫描图拆开后的结果（见 scanLayer.ts）；image 是 images 里的那张整页图 */
  scan?: ScanSplit & { image: ImageBox };
  /** 转了 90° 的倍数、或镜像放置、已按页面方向转正的图片张数 */
  turnedImages?: number;
  /** 页面框与唯一的整页扫描图横竖互换：按扫描图的大小和方向取了这一页（宽高与 PDF 的页面框不同） */
  reoriented?: boolean;
  /** 分层压缩的扫描页（彩色底图 + 蒙版文字层）：蒙版已合成进底图，按扫描图处理（见 flattenLayers） */
  layeredScan?: boolean;
  /** 彩色的整页扫描按印刷墨迹拆块（1.4.5）前转正的角度（°，字行往右上方斜为正）；没转的不出现 */
  deskewed?: number;
  /** 页面比纸大得多的整页照片（1.4.19）：整页等比缩到 A4 或 Letter 纸上的比例与纸名；没缩的不出现 */
  rescaled?: { scale: number; paper: "A4" | "Letter"; inches: [number, number] };
  /** 拍照、灰度扫描的页上笔画浅的字（1.4.19）：拆块前取墨迹的灰度上限（见 faintInk）；没加深的不出现 */
  faintInk?: number;
}

type M = [number, number, number, number, number, number];
const mul = (m: M, n: M): M => [
  m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1],
  m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
  m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5],
];
const apply = (m: M, x: number, y: number): [number, number] => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
const hex = (c: any): string => {
  if (typeof c === "string") return c.replace("#", "").toUpperCase().padStart(6, "0");
  const r = Number(c?.[0] ?? 0), g = Number(c?.[1] ?? 0), b = Number(c?.[2] ?? 0);
  return [r, g, b].map((v) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, "0")).join("").toUpperCase();
};
const isWhite = (c: string) => {
  const n = parseInt(c, 16);
  return ((n >> 16) & 255) > 245 && ((n >> 8) & 255) > 245 && (n & 255) > 245;
};

/** Symbol 类字体用私有码位（U+F0xx）编码符号：映射回真实的 Unicode（Φ、→、×…），并改用常规字体显示 */
function mapSymbolFont(text: string, font: string): { text: string; font: string } {
  if (!/symbol/i.test(font) || !/[\uf020-\uf0ff]/.test(text)) return { text, font };
  const out = text.replace(/[\uf020-\uf0ff]/g, (c) => symbolChar("Symbol", c.charCodeAt(0).toString(16)) ?? c);
  return /[\uf020-\uf0ff]/.test(out) ? { text: out, font } : { text: out, font: "Cambria Math" };
}

const LIGATURES: Record<string, string> = { "\ufb00": "ff", "\ufb01": "fi", "\ufb02": "fl", "\ufb03": "ffi", "\ufb04": "ffl", "\ufb05": "st", "\ufb06": "st" };
const expandLigatures = (s: string) => s.replace(/[\ufb00-\ufb06]/g, (c) => LIGATURES[c] ?? c);

// ---------------------------------------------------------------------------
// PNG 编码（不依赖原生库）
// ---------------------------------------------------------------------------

function pngChunk(type: string, data: Buffer): Buffer {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const td = Buffer.concat([Buffer.from(type, "latin1"), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(td) >>> 0, 0);
  return Buffer.concat([len, td, crc]);
}

export function encodePng(width: number, height: number, rgba: Uint8Array | Uint8ClampedArray, channels: 1 | 3 | 4, clearWhite = false): Buffer {
  const colorType = channels === 4 ? 6 : channels === 3 ? 2 : 0;
  const stride = width * channels;
  const raw = Buffer.alloc((stride + 1) * height);
  for (let y = 0; y < height; y++) {
    raw[y * (stride + 1)] = 0;
    Buffer.from(rgba.buffer, rgba.byteOffset + y * stride, stride).copy(raw, y * (stride + 1) + 1);
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;
  ihdr[9] = colorType;
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    pngChunk("IHDR", ihdr),
    ...(clearWhite && channels === 1 ? [pngChunk("tRNS", Buffer.from([0, 255]))] : []),
    pngChunk("IDAT", zlib.deflateSync(raw, { level: 6 })),
    pngChunk("IEND", Buffer.alloc(0)),
  ]);
}

/**
 * 灰度位图编码成 PNG：只有纯黑、纯白两种值时（黑白扫描）用 1 位深度，体积约为 8 位的八分之一；否则 8 位灰度。
 * clearWhite：白色透明（tRNS），图叠在别的图上时只盖住自己的墨迹
 * 没有文字层的文字页一页要放一张底图和几十块文字小图，按 8 位存，25 页的专利转出来就有二三十 MB
 */
export function encodePngBits(width: number, height: number, gray: Uint8Array | Uint8ClampedArray, clearWhite = false): Buffer {
  for (let k = 0; k < gray.length; k++) if (gray[k] !== 0 && gray[k] !== 255) return encodePng(width, height, gray, 1, clearWhite);
  const stride = Math.ceil(width / 8);
  const raw = Buffer.alloc((stride + 1) * height);
  for (let y = 0; y < height; y++) {
    const at = y * (stride + 1), row = y * width;
    for (let x = 0; x < width; x++) if (gray[row + x]) raw[at + 1 + (x >> 3)] |= 0x80 >> (x & 7);
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 1;
  ihdr[9] = 0;
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    pngChunk("IHDR", ihdr),
    // 1 位灰度的透明色：白（1）
    ...(clearWhite ? [pngChunk("tRNS", Buffer.from([0, 1]))] : []),
    pngChunk("IDAT", zlib.deflateSync(raw, { level: 6 })),
    pngChunk("IEND", Buffer.alloc(0)),
  ]);
}

/** 位图解码为逐像素数据（1 / 3 / 4 通道）；1 位灰度展开成每像素 1 字节 */
function decodeImage(img: any): { data: Uint8Array | Uint8ClampedArray; w: number; h: number; ch: 1 | 3 | 4 } | null {
  if (!img || !img.width || !img.height || !img.data) return null;
  const { width: w, height: h, data, kind } = img;
  if (kind === 3 || data.length === w * h * 4) return { data, w, h, ch: 4 };
  if (kind === 2 || data.length === w * h * 3) return { data, w, h, ch: 3 };
  if (kind === 1) {
    // 1 位灰度，按行打包
    const rowBytes = Math.ceil(w / 8);
    const out = new Uint8Array(w * h);
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) out[y * w + x] = data[y * rowBytes + (x >> 3)] & (0x80 >> (x & 7)) ? 255 : 0;
    return { data: out, w, h, ch: 1 };
  }
  return null;
}

/**
 * 按页面方向转正的像素。图片的单位方块：u 轴是像素列的方向，v 轴向上（像素行从上到下）。u、v 在页面上一横一竖、但不是"u 向右、
 * v 向上"（转了 90°、180°、270°，或镜像）时，按页面上从左到右、从上到下重新排列像素，返回转正后的位图；本来就正放的、
 * 斜放的（不是 90° 的倍数）返回 null。
 * 扫描件常这样放：横幅的附图页扫成竖幅位图、再转 90° 画到横向页面上（US20040163766A1 的 incoPat 文本，2026-11-27）。
 * 原样写进 Word 是横躺的图；扫描页的拆分也只能按看到的方向做。
 */
function uprightPixels(d: { data: Uint8Array | Uint8ClampedArray; w: number; h: number; ch: 1 | 3 | 4 }, corners: Array<[number, number]>): { data: Uint8Array; w: number; h: number; ch: 1 | 3 | 4 } | null {
  const [o, a, b] = corners;
  const U = [a[0] - o[0], a[1] - o[1]], V = [b[0] - o[0], b[1] - o[1]];
  const lu = Math.hypot(U[0], U[1]), lv = Math.hypot(V[0], V[1]);
  if (lu < 1e-6 || lv < 1e-6) return null;
  const flat = Math.abs(U[1]) <= 0.01 * lu && Math.abs(V[0]) <= 0.01 * lv;
  const swap = Math.abs(U[0]) <= 0.01 * lu && Math.abs(V[1]) <= 0.01 * lv;
  if (!flat && !swap) return null;
  if (flat && U[0] > 0 && V[1] < 0) return null;
  const { w, h, ch, data } = d;
  const ow = flat ? w : h, oh = flat ? h : w;
  const out = new Uint8Array(ow * oh * ch);
  for (let oy = 0; oy < oh; oy++) {
    for (let ox = 0; ox < ow; ox++) {
      // 页面横坐标跟着 u（flat）或 v（swap）走；v 向上而像素行向下，所以沿 v 增大的方向行号减小
      const c = flat ? (U[0] > 0 ? ox : w - 1 - ox) : (U[1] > 0 ? oy : w - 1 - oy);
      const r = flat ? (V[1] < 0 ? oy : h - 1 - oy) : (V[0] > 0 ? h - 1 - ox : ox);
      const s = (r * w + c) * ch, t = (oy * ow + ox) * ch;
      for (let k = 0; k < ch; k++) out[t + k] = data[s + k];
    }
  }
  return { data: out, w: ow, h: oh, ch };
}

/** 取像素区域 [c0,c1) × [r0,r1)（图像行从上到下） */
function cropPixels(d: { data: Uint8Array | Uint8ClampedArray; w: number; h: number; ch: 1 | 3 | 4 }, c0: number, r0: number, c1: number, r1: number) {
  const w = c1 - c0, h = r1 - r0, out = new Uint8Array(w * h * d.ch);
  for (let y = 0; y < h; y++) out.set(d.data.subarray(((r0 + y) * d.w + c0) * d.ch, ((r0 + y) * d.w + c1) * d.ch), y * w * d.ch);
  return { data: out, w, h, ch: d.ch };
}

/**
 * 分层压缩扫描页的合成：把落在底图上的 1 位图像蒙版按各自的墨色画进底图的像素（底图已转正，box 是它在页面上的位置，
 * y 向下）。蒙版的约定与 compositeMasks 相同：位为 0 处着色。返回合成后的 PNG、灰度位图（墨迹 < 128）和用掉的蒙版；
 * 没有一张蒙版落在底图上时返回 null。
 */
export function flattenLayers(pixels: { data: Uint8Array | Uint8ClampedArray; w: number; h: number; ch: 1 | 3 | 4 }, box: { x0: number; y0: number; x1: number; y1: number },
  masks: MaskBox[]): { png: Buffer; gray: Uint8Array; w: number; h: number; used: Set<MaskBox> } | null {
  const { w, h, ch } = pixels;
  const bw = box.x1 - box.x0, bh = box.y1 - box.y0;
  if (w <= 0 || h <= 0 || bw <= 0 || bh <= 0) return null;
  const tol = 0.02 * Math.max(bw, bh);
  const layers = masks.filter((m) => !m.vector && m.x0 >= box.x0 - tol && m.x1 <= box.x1 + tol && m.y0 >= box.y0 - tol && m.y1 <= box.y1 + tol);
  if (!layers.length) return null;
  const out = new Uint8Array(w * h * 3);
  for (let i = 0, j = 0; i < w * h; i++, j += ch) {
    if (ch === 1) { out[3 * i] = out[3 * i + 1] = out[3 * i + 2] = pixels.data[j]; }
    else { out[3 * i] = pixels.data[j]; out[3 * i + 1] = pixels.data[j + 1]; out[3 * i + 2] = pixels.data[j + 2]; }
  }
  for (const m of layers) {
    const col = /^[0-9a-f]{6}$/i.test(m.color) ? m.color : "000000";
    const r = parseInt(col.slice(0, 2), 16), g = parseInt(col.slice(2, 4), 16), b = parseInt(col.slice(4, 6), 16);
    const c0 = Math.max(0, Math.floor(((m.x0 - box.x0) / bw) * w)), c1 = Math.min(w, Math.ceil(((m.x1 - box.x0) / bw) * w));
    const r0 = Math.max(0, Math.floor(((m.y0 - box.y0) / bh) * h)), r1 = Math.min(h, Math.ceil(((m.y1 - box.y0) / bh) * h));
    const rb = Math.ceil(m.w / 8);
    const { ox, oy, a, b: bb, c, d } = m.inv;
    for (let py = r0; py < r1; py++) {
      const Y = box.y0 + ((py + 0.5) / h) * bh - oy;
      for (let px = c0; px < c1; px++) {
        const X = box.x0 + ((px + 0.5) / w) * bw - ox;
        const u = a * X + bb * Y, v = c * X + d * Y;
        if (u < 0 || u >= 1 || v < 0 || v >= 1) continue;
        if (m.bits) {
          const mx = Math.min(m.w - 1, Math.floor(u * m.w)), my = Math.min(m.h - 1, Math.floor((1 - v) * m.h));
          if (m.bits[my * rb + (mx >> 3)] & (0x80 >> (mx & 7))) continue;
        }
        const k = 3 * (py * w + px);
        out[k] = r; out[k + 1] = g; out[k + 2] = b;
      }
    }
  }
  const gray = new Uint8Array(w * h);
  for (let i = 0; i < w * h; i++) gray[i] = Math.round(0.299 * out[3 * i] + 0.587 * out[3 * i + 1] + 0.114 * out[3 * i + 2]);
  return { png: encodePng(w, h, out, 3), gray, w, h, used: new Set(layers) };
}

/**
 * 铺满页面的 1 位图像蒙版 → 单通道灰度位图（墨色取填充色的亮度，其余为白）。扫描仪（eCopy 等）常把黑白扫描页写成
 * /ImageMask：整页扫描的判定原先只在普通图像的分支里，这样的页 0 段、0 张图（研发测试包 10 号股东协议，2026-11-30）。
 * 只认整页扫描，判据与图像分支相同：放置成水平或竖直、覆盖页面（或横竖互换的页面）宽高的 85% 以上；另要每英寸至少
 * 50 像素、墨色不浅于亮度 200。其他蒙版（公式、符号、印章、底纹）返回 null，照旧按蒙版合成。
 * 蒙版的约定与 compositeMasks 相同：位为 0 处着色（pdf.js 已按 /Decode 统一）。
 */
export function maskAsScan(img: any, corners: Array<[number, number]>, pageW: number, pageH: number, fill: string,
  clip?: { x0: number; y0: number; x1: number; y1: number }): { data: Uint8Array; w: number; h: number; ch: 1 } | null {
  const w = img?.width | 0, h = img?.height | 0;
  if (w <= 0 || h <= 0 || !(img?.data instanceof Uint8Array || img?.data instanceof Uint8ClampedArray)) return null;
  const rb = Math.ceil(w / 8);
  if (img.data.length < rb * h) return null;
  const [o, a, b] = corners;
  const U = [a[0] - o[0], a[1] - o[1]], V = [b[0] - o[0], b[1] - o[1]];
  const lu = Math.hypot(U[0], U[1]), lv = Math.hypot(V[0], V[1]);
  if (lu < 1e-6 || lv < 1e-6) return null;
  const flat = Math.abs(U[1]) <= 0.01 * lu && Math.abs(V[0]) <= 0.01 * lv;
  const swap = Math.abs(U[0]) <= 0.01 * lu && Math.abs(V[1]) <= 0.01 * lv;
  if (!flat && !swap) return null;
  const xs = corners.map((c) => c[0]), ys = corners.map((c) => c[1]);
  const bw = Math.max(...xs) - Math.min(...xs), bh = Math.max(...ys) - Math.min(...ys);
  // 覆盖面按看得见的部分算：放置框与取景框（clip）、页面的交集。一张整页大小的蒙版被裁得只剩一角时，看得见的只是一小块
  const vx = Math.min(Math.max(...xs), clip?.x1 ?? Infinity, pageW) - Math.max(Math.min(...xs), clip?.x0 ?? -Infinity, 0);
  const vy = Math.min(Math.max(...ys), clip?.y1 ?? Infinity, pageH) - Math.max(Math.min(...ys), clip?.y0 ?? -Infinity, 0);
  const swapped = (bw >= 0.85 * pageH && bh >= 0.85 * pageW) && !(bw >= 0.85 * pageW && bh >= 0.85 * pageH);
  // 横竖互换的页面（页面框弄反了）只看放置框；其余按看得见的部分
  const covers = swapped || (vx >= 0.85 * pageW && vy >= 0.85 * pageH);
  if (!covers) return null;
  // 与图像分支一样只看是否铺满页面，不设像素门槛（150 dpi 的 A4 只有 217 万像素）；但每英寸不到 50 像素的
  // 蒙版是拉大的图案或底纹，不是能读的扫描页
  const [pw, ph] = flat ? [bw, bh] : [bh, bw];
  if ((w * 72) / pw < 50 || (h * 72) / ph < 50) return null;
  const col = /^[0-9a-f]{6}$/i.test(fill) ? fill : "000000";
  const ink = Math.round(0.299 * parseInt(col.slice(0, 2), 16) + 0.587 * parseInt(col.slice(2, 4), 16) + 0.114 * parseInt(col.slice(4, 6), 16));
  if (ink > 200) return null; // 白色或很浅的"墨"：不是扫描页
  const out = new Uint8Array(w * h);
  for (let y = 0; y < h; y++) {
    const row = y * rb;
    for (let x = 0; x < w; x++) out[y * w + x] = img.data[row + (x >> 3)] & (0x80 >> (x & 7)) ? 255 : ink;
  }
  return { data: out, w, h, ch: 1 };
}

// ---------------------------------------------------------------------------

let pdfjsPromise: Promise<any> | null = null;
const loadPdfjs = () => (pdfjsPromise ??= import("pdfjs-dist/legacy/build/pdf.mjs"));

const getObj = (store: any, id: string): Promise<any> =>
  new Promise((resolve) => {
    try {
      if (store.has(id)) return resolve(store.get(id));
      store.get(id, resolve);
      setTimeout(() => resolve(null), 5000);
    } catch {
      resolve(null);
    }
  });

/** 单次转换的页数上限：再多的话 Word 文件与预览都过于庞大，按页码范围分批转换 */
export const MAX_PDF_PAGES = 500;

/**
 * 页码范围："1-20"、"1-5, 8, 10-12"、"5-"（到最后一页）、"-20"（到第 20 页），也接受 "1–20"、"1~20"、"第1至20页"、"1，3"。
 * 返回从 1 开始、升序去重、落在 [1, total] 内的页码；没有一页有效时报错
 */
export function parsePageRange(spec: string | number[], total: number): number[] {
  const out = new Set<number>();
  if (Array.isArray(spec)) {
    for (const p of spec) if (Number.isInteger(p) && p >= 1 && p <= total) out.add(p);
  } else {
    const norm = spec.replace(/[０-９]/g, (c) => String(c.charCodeAt(0) - 0xff10)).replace(/[第页頁\s]/g, "")
      .replace(/[–—－~～至到]/g, "-").replace(/[，、;；]/g, ",").replace(/前(\d+)/g, "1-$1");
    for (const part of norm.split(",").filter(Boolean)) {
      const m = /^(\d+)?(-)?(\d+)?$/.exec(part);
      if (!m || (!m[1] && !m[3])) throw new Error(`页码范围 "${spec}" 无法识别：请写成 "1-20" 或 "1-5,8,10-12"。`);
      const a = m[1] ? Number(m[1]) : 1, b = m[2] ? (m[3] ? Number(m[3]) : total) : a;
      for (let p = Math.max(1, Math.min(a, b)); p <= Math.min(total, Math.max(a, b)); p++) out.add(p);
    }
  }
  if (!out.size) throw new Error(`页码范围 "${Array.isArray(spec) ? spec.join(",") : spec}" 不在这份 PDF 的页码内（共 ${total} 页）。`);
  return [...out].sort((a, b) => a - b);
}

/** 页码列表 → 简短写法："1–20"、"1–5、8、10–12" */
export function formatPageRange(pages: number[]): string {
  const parts: string[] = [];
  for (let i = 0; i < pages.length; ) {
    let j = i;
    while (j + 1 < pages.length && pages[j + 1] === pages[j] + 1) j++;
    parts.push(j > i ? `${pages[i]}–${pages[j]}` : `${pages[i]}`);
    i = j + 1;
  }
  return parts.join("、");
}

/**
 * 提取 PDF 各页的版面元素。
 * pages：只提取这些页（页码范围或从 1 开始的页码列表）；省略时从第 1 页起。单次最多 maxPages 页（默认 MAX_PDF_PAGES），
 * 超出的不提取——info 里记下 PDF 总页数、实际提取的页码、是否因上限被截断，由调用方如实告诉用户
 */
export async function extractPdf(buf: Buffer, opts: { maxPages?: number; pages?: string | number[]; info?: { total: number; pages: number[]; truncated: boolean }; scanBlocks?: boolean } = {}): Promise<PageModel[]> {
  const pdfjs = await loadPdfjs();
  const { OPS, Util } = pdfjs;
  const doc = await pdfjs.getDocument({ data: new Uint8Array(buf), isOffscreenCanvasSupported: false, disableFontFace: true, useSystemFonts: false, verbosity: 0, ...pdfjsDataOptions() }).promise;
  const pages: PageModel[] = [];
  try {
    const all = opts.pages !== undefined && (Array.isArray(opts.pages) ? opts.pages.length : opts.pages.trim())
      ? parsePageRange(opts.pages, doc.numPages)
      : Array.from({ length: doc.numPages }, (_, i) => i + 1);
    const list = all.slice(0, opts.maxPages ?? MAX_PDF_PAGES);
    if (opts.info) Object.assign(opts.info, { total: doc.numPages, pages: list, truncated: list.length < all.length });
    for (const p of list) pages.push(await extractPage(await doc.getPage(p), p - 1, OPS, Util, { scanBlocks: opts.scanBlocks }));
  } finally {
    await doc.destroy().catch(() => {});
  }
  return pages;
}

async function extractPage(page: any, index: number, OPS: any, Util: any, opts: { scanBlocks?: boolean } = {}): Promise<PageModel> {
  let vp = page.getViewport({ scale: 1 });
  let rotation: number | undefined;
  // 页面带 /Rotate 90 / 270、内容却按未旋转的版面排（合并、扫描时转了页面方向）：显示出来整页文字都横躺着，
  // 横躺的文字转换不了，整页会丢。这样的页面按文字自己的方向读，页面宽高随之互换
  if ((((page.rotate ?? 0) % 360) + 360) % 180 === 90) {
    const items = ((await page.getTextContent({ includeMarkedContent: false, disableNormalization: true })).items as any[]).filter((it) => it.str?.trim());
    const upright = (T: M) => {
      let up = 0, all = 0;
      for (const it of items) {
        const t = Util.transform(T, it.transform) as M, s = Math.hypot(t[2], t[3]), n = it.str.trim().length;
        all += n;
        if (Math.abs(t[1]) <= 0.01 * s && Math.abs(t[2]) <= 0.01 * s) up += n;
      }
      return all ? up / all : 1;
    };
    const flat = page.getViewport({ scale: 1, rotation: 0 });
    if (upright(vp.transform) < 0.2 && upright(flat.transform) >= 0.8) { vp = flat; rotation = 0; }
  }
  const VT = vp.transform as M;
  const ops = await page.getOperatorList();
  const model: PageModel = { index, width: vp.width, height: vp.height, ...(rotation !== undefined ? { rotation } : {}), spans: [], segs: [], fills: [], images: [], vectorShapes: 0, rotatedText: 0, paths: [], masks: [] };
  // 铺满页面的黑白扫描图（只有一张时）：像素留到文字读完
  // 在 placeImage 里赋值：用类型断言声明，免得 TypeScript 把它收窄成 null
  let scanned = null as { gray: { data: Uint8Array | Uint8ClampedArray; w: number; h: number }; box: { x0: number; y0: number; x1: number; y1: number }; image: ImageBox } | null;
  let scanPages = 0;
  let lone = null as { gray: { data: Uint8Array | Uint8ClampedArray; w: number; h: number }; image: ImageBox } | null;
  // 铺满页面的彩色 / 灰阶底图（只有一张时）：分层压缩的扫描页的底层，像素留到页末与蒙版层合成（见 flattenLayers）
  let colorPage = null as { pixels: { data: Uint8Array | Uint8ClampedArray; w: number; h: number; ch: 1 | 3 | 4 }; box: { x0: number; y0: number; x1: number; y1: number }; image: ImageBox; swapped: boolean } | null;
  let colorPages = 0;

  // ---------- 操作符遍历：图形、图片、文字颜色 ----------
  // dash / cap / join / ca / CA / pattern：只用于记下矢量路径的样式（VectorPath），不影响文字与图形的识别
  interface GState {
    ctm: M; fill: string; stroke: string; lw: number; trm: number; clip?: { x0: number; y0: number; x1: number; y1: number };
    dash?: number[]; cap: number; join: number; fillAlpha: number; strokeAlpha: number; fillPattern?: boolean; strokePattern?: boolean;
  }
  let gs: GState = { ctm: [1, 0, 0, 1, 0, 0], fill: "000000", stroke: "000000", lw: 1, trm: 0, cap: 0, join: 0, fillAlpha: 1, strokeAlpha: 1 };
  const stack: GState[] = [];
  const textColors: Array<{ ch: string; color: string; fakeBold: boolean; adv: number; spaceBefore: number; font: string; hidden: boolean }> = [];
  const spaceEm = new Map<string, number>(); // 各字体空格的字宽（em）
  let curFont = "";
  // 字形宽度的单位由字体矩阵决定：多数字体是 1/1000 em，但也有 1/2048（Elsevier 排版的 Charis SIL 等）、
  // Type 3 字体任意。按 1/1000 计会把字宽算成 2 倍，进而把字符间距压成每字 −3 磅，文字挤成一团
  const scaleOf = new Map<string, number>();
  const advScale = (name: string) => {
    if (!scaleOf.has(name)) {
      let k = 0.001;
      try {
        const fm = page.commonObjs.has(name) ? page.commonObjs.get(name)?.fontMatrix : undefined;
        if (Array.isArray(fm) && typeof fm[0] === "number" && fm[0] > 0 && Math.abs(fm[1] ?? 0) < 1e-9) k = fm[0];
      } catch { /* 取不到字体矩阵时按 1/1000 */ }
      scaleOf.set(name, k);
    }
    return scaleOf.get(name)!;
  };
  let curScale = 0.001;
  let pendingPath: Array<{ kind: "rect"; pts: Array<[number, number]> } | { kind: "poly"; pts: Array<[number, number]>; ctrl: Array<[number, number]>; curved: boolean; closed: boolean }> = [];
  // 与 pendingPath 同一条路径的绘制命令（页面坐标，按原顺序）：填充 / 描边时记成 VectorPath
  let pendingGeom: PathCmd[] = [];
  const vectors: VectorPath[] = [];
  let vectorsLost = 0;

  const toPage = (x: number, y: number) => apply(VT, ...apply(gs.ctm, x, y));
  const scale = () => Math.sqrt(Math.abs(gs.ctm[0] * gs.ctm[3] - gs.ctm[1] * gs.ctm[2])) || 1;

  // 记下这次填充 / 描边的完整几何与样式。图案、渐变填充没有单一颜色：不记填充，计入 vectorsLost
  const keepVector = (stroke: boolean, fill: boolean, evenOdd: boolean) => {
    const d = pendingGeom;
    if (!d.length || (!stroke && !fill)) return;
    if ((fill && gs.fillPattern) || (stroke && gs.strokePattern)) vectorsLost++;
    const doFill = fill && !gs.fillPattern, doStroke = stroke && !gs.strokePattern;
    if (!doFill && !doStroke) return;
    if (vectors.length >= VECTOR_CAP) { vectorsLost++; return; }
    let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity;
    for (const c of d) for (let k = 1; k < c.length; k += 2) {
      const x = c[k] as number, y = c[k + 1] as number;
      if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y;
    }
    if (!Number.isFinite(x0)) return;
    // 整个落在裁剪区域之外的（PowerPoint 给每个图形都套一层裁剪）：看不见，不记
    const cl = gs.clip;
    if (cl && (x1 < cl.x0 - 0.5 || x0 > cl.x1 + 0.5 || y1 < cl.y0 - 0.5 || y0 > cl.y1 + 0.5)) return;
    const k = scale();
    vectors.push({
      x0, y0, x1, y1, d: d.slice(),
      ...(doFill ? { fill: gs.fill } : {}), ...(doStroke ? { stroke: gs.stroke } : {}),
      lw: Math.max(0, gs.lw * k),
      ...(doStroke && gs.dash?.length && gs.dash.some((v) => v > 0) ? { dash: gs.dash.map((v) => v * k) } : {}),
      cap: gs.cap, join: gs.join,
      ...(evenOdd ? { evenOdd: true } : {}),
      ...(doFill && gs.fillAlpha < 0.999 ? { fillAlpha: gs.fillAlpha } : {}),
      ...(doStroke && gs.strokeAlpha < 0.999 ? { strokeAlpha: gs.strokeAlpha } : {}),
    });
  };

  const paint = (stroke: boolean, fill: boolean, evenOdd = false) => {
    keepVector(stroke, fill, evenOdd);
    pendingGeom = [];
    for (const sp of pendingPath) {
      const xs = sp.pts.map((p) => p[0]), ys = sp.pts.map((p) => p[1]);
      const x0 = Math.min(...xs), x1 = Math.max(...xs), y0 = Math.min(...ys), y1 = Math.max(...ys);
      const w = x1 - x0, h = y1 - y0;
      // 每一小段都是水平或竖直的（按段长的比例判断：曲线图的折线由大量很短的斜段组成，不能用绝对阈值）
      const axisAligned = sp.kind === "rect" || (!sp.curved && sp.pts.every((pt, i) => {
        if (i === 0) return true;
        const dx = Math.abs(pt[0] - sp.pts[i - 1][0]), dy = Math.abs(pt[1] - sp.pts[i - 1][1]);
        return Math.min(dx, dy) <= 0.1 * Math.max(dx, dy) + 0.05;
      }));
      if ((stroke || fill) && (w > 0.3 || h > 0.3) && !(fill && !stroke && isWhite(gs.fill))) {
        const bb = sp.kind === "poly" && sp.ctrl.length ? [...sp.pts, ...sp.ctrl] : sp.pts;
        const bx = bb.map((p) => p[0]), by = bb.map((p) => p[1]);
        model.paths.push({
          x0: Math.min(...bx), y0: Math.min(...by), x1: Math.max(...bx), y1: Math.max(...by),
          curved: sp.kind === "poly" && sp.curved, diagonal: !axisAligned && !(sp.kind === "poly" && sp.curved),
          filled: fill, stroked: stroke, fillColor: gs.fill, strokeColor: gs.stroke,
        });
      }
      if (!axisAligned) {
        if ((stroke || fill) && w * h > 4) model.vectorShapes++;
        continue;
      }
      const isRectLike = sp.kind === "rect" || sp.pts.length >= 4;
      if (fill) {
        if (Math.min(w, h) <= 2.5 && Math.max(w, h) > 2) {
          model.segs.push({ x0, y0, x1, y1, width: Math.min(w, h) || 0.5, color: gs.fill, horizontal: w >= h });
        } else if (isRectLike && w > 2 && h > 2 && !isWhite(gs.fill)) {
          model.fills.push({ x0, y0, x1, y1, color: gs.fill });
        }
      }
      if (stroke) {
        const lw = Math.max(0.25, gs.lw * scale());
        const pts = sp.pts.slice();
        if (sp.kind === "rect" || (sp.kind === "poly" && sp.closed)) pts.push(pts[0]);
        for (let i = 1; i < pts.length; i++) {
          const [ax, ay] = pts[i - 1], [bx, by] = pts[i];
          const horiz = Math.abs(ay - by) < 0.6, vert = Math.abs(ax - bx) < 0.6;
          if (!horiz && !vert) continue;
          const len = horiz ? Math.abs(bx - ax) : Math.abs(by - ay);
          if (len < 1) continue;
          // 很粗的"线"其实是色块（出版社用一根 60 多磅宽的线画刊头的灰底）：按色块处理。
          // 当作线会被识别成穿过刊名的删除线，也不会画出底色
          if (lw > 4 && len > 4 * lw / 4 && !isWhite(gs.stroke)) {
            const mx = (ax + bx) / 2, my = (ay + by) / 2;
            model.fills.push(horiz
              ? { x0: Math.min(ax, bx), y0: my - lw / 2, x1: Math.max(ax, bx), y1: my + lw / 2, color: gs.stroke }
              : { x0: mx - lw / 2, y0: Math.min(ay, by), x1: mx + lw / 2, y1: Math.max(ay, by), color: gs.stroke });
            continue;
          }
          model.segs.push({ x0: Math.min(ax, bx), y0: Math.min(ay, by), x1: Math.max(ax, bx), y1: Math.max(ay, by), width: lw, color: gs.stroke, horizontal: horiz });
        }
      }
    }
    pendingPath = [];
  };

  // 图像蒙版：单位方块经 ctm、视口变换映射到页面；记下外接框与反向映射，供合成图片
  const addMask = (ctm: M, img: any) => {
    const F = (u: number, v: number) => apply(VT, ...apply(ctm, u, v));
    const [ox, oy] = F(0, 0), [ux, uy] = F(1, 0), [vx, vy] = F(0, 1), [qx, qy] = F(1, 1);
    const det = (ux - ox) * (vy - oy) - (vx - ox) * (uy - oy);
    if (Math.abs(det) < 1e-9) return;
    const x0 = Math.min(ox, ux, vx, qx), x1 = Math.max(ox, ux, vx, qx), y0 = Math.min(oy, uy, vy, qy), y1 = Math.max(oy, uy, vy, qy);
    if (x1 - x0 < 0.05 && y1 - y0 < 0.05) return;
    const w = img?.width | 0, h = img?.height | 0;
    // pdf.js 解出的 JBIG2 蒙版是 Uint8ClampedArray（其他编码是 Uint8Array）。原来只认 Uint8Array，JBIG2 蒙版因此没有位图、
    // 被当成"填满整个单位方块"的纯色蒙版，按填充色整块涂满：分层压缩的扫描签署页上，墨色为黑的文字层成了一块块黑色矩形
    // （Project Panther APA 第 100、101 页，2026-12-03）。有图却读不出位图的蒙版不画：丢一层字也比盖上一块黑强
    const raw = img?.data instanceof Uint8Array || img?.data instanceof Uint8ClampedArray ? img.data : null;
    if (img && !raw) return;
    const bits = raw && w > 0 && h > 0 && raw.length >= Math.ceil(w / 8) * h ? new Uint8Array(raw.buffer, raw.byteOffset, raw.length) : null;
    if (img && !bits) return;
    model.masks.push({
      x0, y0, x1, y1, color: gs.fill, bits, w: bits ? w : 1, h: bits ? h : 1,
      inv: { ox, oy, a: (vy - oy) / det, b: -(vx - ox) / det, c: -(uy - oy) / det, d: (ux - ox) / det },
    });
  };
  const maskData = async (a: any) => (a && typeof a.data === "string" ? await getObj(String(a.data).startsWith("g_") ? page.commonObjs : page.objs, a.data) : a);

  // 一张解码后的位图按当前 ctm 放到页面上：转正、按取景框裁剪、记入图片；铺满页面的单通道位图记为扫描页。
  // 普通图像与铺满页面的 1 位图像蒙版（扫描仪常把黑白扫描页写成 /ImageMask，见 extractPage 里的蒙版分支）共用
  const placeImage = (decoded: { data: Uint8Array | Uint8ClampedArray; w: number; h: number; ch: 1 | 3 | 4 } | null) => {
    let dec = decoded;
    let corners: Array<[number, number]> = [toPage(0, 0), toPage(1, 0), toPage(0, 1), toPage(1, 1)];
    const xs = corners.map((c) => c[0]), ys = corners.map((c) => c[1]);
    let box = { x0: Math.min(...xs), y0: Math.min(...ys), x1: Math.max(...xs), y1: Math.max(...ys) };
    // 转了 90° 的倍数、或镜像放置的图：像素按页面方向转正（见 uprightPixels），之后与正放的图一样处理
    if (dec) {
      const turned = uprightPixels(dec, corners);
      if (turned) {
        dec = turned;
        corners = [[box.x0, box.y1], [box.x1, box.y1], [box.x0, box.y0], [box.x1, box.y0]];
        model.turnedImages = (model.turnedImages ?? 0) + 1;
      }
    }
    // 照片常以更大的尺寸放置、再用取景框裁剪（IEEE 作者照片：方形原图裁成 1 × 1.25 英寸的竖幅）。
    // 只取取景框内可见的部分，否则图片比实际显示的大，会盖住旁边的文字、与相邻照片被误并
    const cl = gs.clip;
    if (dec && cl && box.x1 - box.x0 > 2 && box.y1 - box.y0 > 2) {
      const vis = { x0: Math.max(box.x0, cl.x0), y0: Math.max(box.y0, cl.y0), x1: Math.min(box.x1, cl.x1), y1: Math.min(box.y1, cl.y1) };
      if (vis.x1 - vis.x0 <= 2 || vis.y1 - vis.y0 <= 2) return; // 完全被裁掉
      const axisAligned = Math.abs(corners[1][1] - corners[0][1]) < 0.05 && Math.abs(corners[2][0] - corners[0][0]) < 0.05;
      const cut = vis.x0 - box.x0 > 0.5 || box.x1 - vis.x1 > 0.5 || vis.y0 - box.y0 > 0.5 || box.y1 - vis.y1 > 0.5;
      if (axisAligned && cut) {
        // 页面坐标 → 图像单位方块：u 向右、v 向上；像素行从上到下
        const [ox, oy] = corners[0], du = corners[1][0] - ox, dv = corners[2][1] - oy;
        const us = [(vis.x0 - ox) / du, (vis.x1 - ox) / du].sort((a, b) => a - b);
        const vs = [(vis.y0 - oy) / dv, (vis.y1 - oy) / dv].sort((a, b) => a - b);
        const c0 = Math.max(0, Math.floor(us[0] * dec.w + 1e-6)), c1 = Math.min(dec.w, Math.ceil(us[1] * dec.w - 1e-6));
        const r0 = Math.max(0, Math.floor((1 - vs[1]) * dec.h + 1e-6)), r1 = Math.min(dec.h, Math.ceil((1 - vs[0]) * dec.h - 1e-6));
        if (c1 - c0 >= 1 && r1 - r0 >= 1) {
          dec = cropPixels(dec, c0, r0, c1, r1);
          box = vis;
        }
      }
    }
    const png = dec && { png: encodePng(dec.w, dec.h, dec.data, dec.ch), w: dec.w, h: dec.h };
    if (png && box.x1 - box.x0 > 2 && box.y1 - box.y0 > 2) {
      const im: ImageBox = { ...box, png: png.png, pxW: png.w, pxH: png.h };
      model.images.push(im);
      // 铺满页面的单通道位图（黑白扫描）：留着像素，等文字读完后把它拆开；一页有两张以上（上下拼条）的不拆
      const straight = Math.abs(corners[1][1] - corners[0][1]) < 0.05 && Math.abs(corners[2][0] - corners[0][0]) < 0.05 && corners[1][0] > corners[0][0] && corners[2][1] < corners[0][1];
      if (dec!.ch === 1 && straight && box.x1 - box.x0 >= 0.85 * model.width && box.y1 - box.y0 >= 0.85 * model.height) {
        scanPages++;
        scanned = scanPages === 1 ? { gray: { data: dec!.data, w: dec!.w, h: dec!.h }, box, image: im } : null;
      } else if (dec!.ch === 1 && straight && box.x1 - box.x0 >= 0.85 * model.height && box.y1 - box.y0 >= 0.85 * model.width) {
        // 铺满"横竖互换的页面"的扫描图：页面框可能弄反了，读完整页再看（见页末）
        lone = { gray: { data: dec!.data, w: dec!.w, h: dec!.h }, image: im };
      }
      if (dec!.ch !== 1 && straight) {
        const normal = box.x1 - box.x0 >= 0.85 * model.width && box.y1 - box.y0 >= 0.85 * model.height;
        const swapped = !normal && box.x1 - box.x0 >= 0.85 * model.height && box.y1 - box.y0 >= 0.85 * model.width;
        if (normal || swapped) {
          colorPages++;
          colorPage = colorPages === 1 ? { pixels: dec!, box, image: im, swapped } : null;
        }
      }
    } else if (!png) model.vectorShapes++;
  };


  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i];
    const args = ops.argsArray[i];
    switch (fn) {
      case OPS.save: stack.push({ ...gs, ctm: [...gs.ctm] as M }); break;
      case OPS.restore: gs = stack.pop() ?? gs; break;
      case OPS.transform: gs.ctm = mul(gs.ctm, args as M); break;
      case OPS.setFillRGBColor: gs.fill = hex(args); gs.fillPattern = false; break;
      case OPS.setStrokeRGBColor: gs.stroke = hex(args); gs.strokePattern = false; break;
      case OPS.setFillGray: gs.fill = hex([args[0] * 255, args[0] * 255, args[0] * 255]); gs.fillPattern = false; break;
      case OPS.setStrokeGray: gs.stroke = hex([args[0] * 255, args[0] * 255, args[0] * 255]); gs.strokePattern = false; break;
      // 图案 / 渐变（pdf.js 只在这种情况下发 setFillColorN；普通颜色都已换算成 RGB）
      case OPS.setFillColorN: gs.fillPattern = true; break;
      case OPS.setStrokeColorN: gs.strokePattern = true; break;
      case OPS.shadingFill: vectorsLost++; break;
      case OPS.setLineWidth: gs.lw = args[0]; break;
      case OPS.setDash: gs.dash = Array.isArray(args?.[0]) ? (args[0] as number[]).map(Number).filter((v) => Number.isFinite(v) && v >= 0) : undefined; break;
      case OPS.setLineCap: gs.cap = Number(args?.[0]) || 0; break;
      case OPS.setLineJoin: gs.join = Number(args?.[0]) || 0; break;
      case OPS.setGState: {
        for (const [key, value] of (args?.[0] ?? []) as Array<[string, any]>) {
          if (key === "ca" && typeof value === "number") gs.fillAlpha = value;
          else if (key === "CA" && typeof value === "number") gs.strokeAlpha = value;
          else if (key === "LW" && typeof value === "number") gs.lw = value;
          else if (key === "LC" && typeof value === "number") gs.cap = value;
          else if (key === "LJ" && typeof value === "number") gs.join = value;
          else if (key === "D" && Array.isArray(value) && Array.isArray(value[0])) gs.dash = (value[0] as number[]).map(Number);
        }
        break;
      }
      case OPS.setTextRenderingMode: gs.trm = args[0]; break;
      case OPS.setFont: curFont = String(args[0]); curScale = advScale(curFont); break;
      case OPS.showText:
      case OPS.showSpacedText: {
        const glyphs = args[0] ?? [];
        let pendingSpace = 0;
        for (const g of glyphs) {
          if (!g || typeof g !== "object") continue;
          const w = typeof g.width === "number" ? g.width * curScale : 0;
          // 注意：pdf.js 把字符码 32 一律标为 isSpace，但子集字体里码 32 可能是任意字母（如 m、A），只能以 Unicode 判断
          const uni = String(g.unicode ?? "");
          if (!uni.trim()) {
            if (uni === " " || (g.isSpace && !uni)) { pendingSpace += w; if (w > 0) spaceEm.set(curFont, w); }
            continue;
          }
          // 按 UTF-16 码元逐个记录，与字符串 indexOf 的下标一一对应
          const u = uni;
          for (let k = 0; k < u.length; k++) {
            if (!u[k].trim()) continue;
            textColors.push({ ch: u[k], color: gs.trm === 1 ? gs.stroke : gs.fill, fakeBold: gs.trm === 2, adv: k === 0 ? w : 0, spaceBefore: k === 0 ? pendingSpace : 0, font: curFont, hidden: gs.trm === 3 || gs.trm === 7 });
          }
          pendingSpace = 0;
        }
        break;
      }
      case OPS.constructPath: {
        const [subOps, coords] = args as [number[], number[]];
        let k = 0;
        let cur: { kind: "poly"; pts: Array<[number, number]>; ctrl: Array<[number, number]>; curved: boolean; closed: boolean } | null = null;
        // 当前点、子路径起点（用户坐标）：v / y 形式的曲线、闭合后的当前点要用
        let curPt: [number, number] = [0, 0], startPt: [number, number] = [0, 0];
        for (const op of subOps) {
          if (op === OPS.rectangle) {
            const [x, y, w, h] = coords.slice(k, k + 4);
            k += 4;
            const r: Array<[number, number]> = [toPage(x, y), toPage(x + w, y), toPage(x + w, y + h), toPage(x, y + h)];
            pendingPath.push({ kind: "rect", pts: r });
            pendingGeom.push(["M", ...r[0]], ["L", ...r[1]], ["L", ...r[2]], ["L", ...r[3]], ["Z"]);
            curPt = [x, y];
          } else if (op === OPS.moveTo) {
            cur = { kind: "poly", pts: [toPage(coords[k], coords[k + 1])], ctrl: [], curved: false, closed: false };
            pendingPath.push(cur);
            pendingGeom.push(["M", ...cur.pts[0]]);
            curPt = startPt = [coords[k], coords[k + 1]];
            k += 2;
          } else if (op === OPS.lineTo) {
            if (!cur) { cur = { kind: "poly", pts: [], ctrl: [], curved: false, closed: false }; pendingPath.push(cur); }
            const q = toPage(coords[k], coords[k + 1]);
            cur.pts.push(q);
            pendingGeom.push([pendingGeom.length ? "L" : "M", ...q]);
            curPt = [coords[k], coords[k + 1]];
            k += 2;
          } else if (op === OPS.curveTo) {
            if (cur) { cur.curved = true; cur.ctrl.push(toPage(coords[k], coords[k + 1]), toPage(coords[k + 2], coords[k + 3])); cur.pts.push(toPage(coords[k + 4], coords[k + 5])); }
            pendingGeom.push(["C", ...toPage(coords[k], coords[k + 1]), ...toPage(coords[k + 2], coords[k + 3]), ...toPage(coords[k + 4], coords[k + 5])]);
            curPt = [coords[k + 4], coords[k + 5]];
            k += 6;
          } else if (op === OPS.curveTo2 || op === OPS.curveTo3) {
            if (cur) { cur.curved = true; cur.ctrl.push(toPage(coords[k], coords[k + 1])); cur.pts.push(toPage(coords[k + 2], coords[k + 3])); }
            // v：第一个控制点是当前点；y：第二个控制点是终点
            const c1 = op === OPS.curveTo2 ? curPt : [coords[k], coords[k + 1]] as [number, number];
            const c2 = op === OPS.curveTo2 ? [coords[k], coords[k + 1]] as [number, number] : [coords[k + 2], coords[k + 3]] as [number, number];
            pendingGeom.push(["C", ...toPage(c1[0], c1[1]), ...toPage(c2[0], c2[1]), ...toPage(coords[k + 2], coords[k + 3])]);
            curPt = [coords[k + 2], coords[k + 3]];
            k += 4;
          } else if (op === OPS.closePath) {
            if (cur) cur.closed = true;
            pendingGeom.push(["Z"]);
            curPt = startPt;
          }
        }
        break;
      }
      case OPS.stroke: paint(true, false); break;
      case OPS.closeStroke: pendingGeom.push(["Z"]); paint(true, false); break;
      case OPS.fill: paint(false, true); break;
      case OPS.eoFill: paint(false, true, true); break;
      case OPS.fillStroke: paint(true, true); break;
      case OPS.eoFillStroke: paint(true, true, true); break;
      case OPS.closeFillStroke: pendingGeom.push(["Z"]); paint(true, true); break;
      case OPS.closeEOFillStroke: pendingGeom.push(["Z"]); paint(true, true, true); break;
      case OPS.endPath: pendingPath = []; pendingGeom = []; break;
      case OPS.clip: case OPS.eoClip: {
        // 裁剪区域只取水平 / 竖直的矩形（照片的取景框）；其他形状的裁剪不处理
        // 只有一个点的子路径（pdfTeX 在 closepath 之后又写了一个 moveto）不构成形状，忽略
        const subs = pendingPath.filter((sp) => sp.kind === "rect" || sp.pts.length >= 2);
        const pts = subs.flatMap((sp) => sp.pts);
        const rectLike = subs.length > 0 && subs.every((sp) => sp.kind === "rect" || (!sp.curved && sp.pts.length >= 4 && sp.pts.every((pt, i) => {
          const q = sp.pts[(i + 1) % sp.pts.length];
          return Math.abs(pt[0] - q[0]) < 0.05 || Math.abs(pt[1] - q[1]) < 0.05;
        })));
        if (rectLike && pts.length) {
          const c = { x0: Math.min(...pts.map((p) => p[0])), y0: Math.min(...pts.map((p) => p[1])), x1: Math.max(...pts.map((p) => p[0])), y1: Math.max(...pts.map((p) => p[1])) };
          const o = gs.clip;
          gs = { ...gs, clip: o ? { x0: Math.max(o.x0, c.x0), y0: Math.max(o.y0, c.y0), x1: Math.min(o.x1, c.x1), y1: Math.min(o.y1, c.y1) } : c };
        }
        break;
      }
      // 表单 XObject（LaTeX \includegraphics[trim, clip] 插入的 PDF / 图片都包在其中）：自带变换矩阵，
      // 并按 BBox 裁剪。不处理时，裁剪掉的部分也会被当成图片的一部分，图片比原文大一圈、盖住旁边的图和文字
      case OPS.paintFormXObjectBegin: {
        stack.push({ ...gs, ctm: [...gs.ctm] as M });
        const [matrix, bbox] = (args ?? []) as [ArrayLike<number> | null, ArrayLike<number> | null];
        if (matrix && matrix.length === 6) gs.ctm = mul(gs.ctm, Array.from(matrix) as M);
        if (bbox && bbox.length === 4) {
          const [bx0, by0, bx1, by1] = Array.from(bbox);
          const cs = [toPage(bx0, by0), toPage(bx1, by0), toPage(bx1, by1), toPage(bx0, by1)];
          // 只取映射后仍是水平 / 竖直矩形的 BBox（旋转的表单不裁剪）
          const axis = Math.abs(cs[0][1] - cs[1][1]) < 0.05 || Math.abs(cs[0][0] - cs[1][0]) < 0.05;
          if (axis) {
            const c = { x0: Math.min(...cs.map((p) => p[0])), y0: Math.min(...cs.map((p) => p[1])), x1: Math.max(...cs.map((p) => p[0])), y1: Math.max(...cs.map((p) => p[1])) };
            const o = gs.clip;
            gs = { ...gs, clip: o ? { x0: Math.max(o.x0, c.x0), y0: Math.max(o.y0, c.y0), x1: Math.min(o.x1, c.x1), y1: Math.min(o.y1, c.y1) } : c };
          }
        }
        break;
      }
      case OPS.paintFormXObjectEnd: gs = stack.pop() ?? gs; break;
      case OPS.paintImageMaskXObject: {
        try {
          const data = await maskData(args[0]);
          // 铺满页面的 1 位图像蒙版就是一页黑白扫描（eCopy 等扫描软件把每页写成 /ImageMask，填充色即墨色）：
          // 按扫描图处理，否则它只会被当成公式蒙版合成成图，整页既不进扫描层、也不做文字识别，转换结果 0 段落
          // （研发测试包 10 号股东协议，2026-11-30）
          const scan = maskAsScan(data, [toPage(0, 0), toPage(1, 0), toPage(0, 1), toPage(1, 1)], model.width, model.height, gs.fill, gs.clip);
          if (scan) placeImage(scan);
          else addMask(gs.ctm, data);
        } catch { /* 忽略损坏的蒙版 */ }
        break;
      }
      case OPS.paintImageMaskXObjectGroup: {
        for (const im of (args[0] ?? []) as any[]) {
          try { addMask(im?.transform ? mul(gs.ctm, im.transform as M) : gs.ctm, await maskData(im)); } catch { /* 忽略 */ }
        }
        break;
      }
      case OPS.paintImageMaskXObjectRepeat: {
        const [im, sx, kx, ky, sy, pos] = args as [any, number, number, number, number, number[]];
        try {
          const data = await maskData(im);
          for (let k = 0; k + 1 < (pos?.length ?? 0); k += 2) addMask(mul(gs.ctm, [sx, kx, ky, sy, pos[k], pos[k + 1]]), data);
        } catch { /* 忽略 */ }
        break;
      }
      case OPS.paintSolidColorImageMask: addMask(gs.ctm, null); break;
      case OPS.paintImageXObject:
      case OPS.paintInlineImageXObject: {
        const img = fn === OPS.paintInlineImageXObject ? args[0] : await getObj(String(args[0]).startsWith("g_") ? page.commonObjs : page.objs, args[0]);
        placeImage(decodeImage(img));
        break;
      }
    }
  }

  if (vectors.length) model.vectors = vectors;
  if (vectorsLost) model.vectorsLost = vectorsLost;

  // ---------- 文字 ----------
  // 不做 Unicode 规范化，保证与操作符流中的字形一一对应；连字（ﬁ ﬂ）单独展开
  const tc = await page.getTextContent({ includeMarkedContent: false, disableNormalization: true });
  const fontInfo = new Map<string, FontInfo>();
  const rawNames = new Map<string, string>();
  const type3 = new Map<string, boolean>();
  const isType3 = (fontName: string) => {
    if (!type3.has(fontName)) {
      let t = false;
      try { t = page.commonObjs.has(fontName) && !!page.commonObjs.get(fontName)?.isType3Font; } catch { /* 忽略 */ }
      type3.set(fontName, t);
    }
    return type3.get(fontName)!;
  };
  const infoOf = (fontName: string): FontInfo => {
    if (!fontInfo.has(fontName)) {
      let raw: string | undefined;
      try { raw = page.commonObjs.has(fontName) ? page.commonObjs.get(fontName)?.name : undefined; } catch { /* 忽略 */ }
      rawNames.set(fontName, (raw ?? "").replace(/^[A-Z]{6}\+/, ""));
      const info = parseFontName(raw ?? tc.styles[fontName]?.fontFamily);
      // 出版社的定制字体（Gulliver、Charter 变体、……）：族名不在 Word 常见字体里时，按 PDF 里字体的类别（衬线 / 无衬线 / 等宽）
      // 回退到同类的 Word 字体，否则读者的电脑上会被随意替换成宽度完全不同的字体，整页折行错乱
      if (!info.math && !isSafeFamily(info.family) && !isType3(fontName)) {
        const cls = tc.styles[fontName]?.fontFamily;
        info.family = cls === "monospace" ? "Courier New" : cls === "sans-serif" ? "Arial" : "Times New Roman";
      }
      fontInfo.set(fontName, info);
    }
    return fontInfo.get(fontName)!;
  };


  // 每个字体（按原字体名，跨子集）里每个小写字母最常见的字宽：小型大写字形的字宽明显不同
  const advMode = new Map<string, number>();
  {
    const counts = new Map<string, Map<number, number>>();
    for (const t of textColors) {
      if (!/^[a-z]$/.test(t.ch) || !t.adv) continue;
      infoOf(t.font);
      const k = `${rawNames.get(t.font) ?? t.font}|${t.ch}`;
      const a = Math.round(t.adv * 1000);
      if (!counts.has(k)) counts.set(k, new Map());
      counts.get(k)!.set(a, (counts.get(k)!.get(a) ?? 0) + 1);
    }
    for (const [k, m] of counts) advMode.set(k, [...m.entries()].sort((a, b) => b[1] - a[1])[0][0] / 1000);
  }

  let ci = 0; // textColors 游标
  const opText = textColors.map((t) => t.ch).join("");
  for (const it of tc.items as any[]) {
    if (!it.str || !it.str.trim()) continue;
    const t = Util.transform(VT, it.transform) as M;
    // 只倾斜、不旋转的文字：浏览器给没有斜体字形的字体（中文字体）合成斜体时，用倾斜矩阵画正文（[s, 0, 0.25s, -s]）。
    // 它是横排正文，按斜体转换；字号取竖直方向的缩放。（2026-11-27 LTB-05：扉页斜体的 IPC 分类号 F16H 25/22 被当成
    // 旋转文字丢掉，文字完整性仍报 100%）
    const sheared = t[0] > 0 && t[3] < 0 && Math.abs(t[1]) <= 0.01 * t[0] && Math.abs(t[2]) > 0.01 * -t[3] && Math.abs(t[2]) <= 0.7 * -t[3];
    const size = sheared ? -t[3] : Math.hypot(t[2], t[3]);
    if (size < 0.5) continue;
    if (!sheared && (Math.abs(t[1]) > 0.01 * size || Math.abs(t[2]) > 0.01 * size)) {
      model.rotatedText++;
      const em = Math.hypot(it.transform[0], it.transform[1]) || size;
      const wEm = (it.width || em * it.str.length * 0.5) / em;
      const cs = [apply(t, 0, -0.22), apply(t, wEm, -0.22), apply(t, 0, 0.85), apply(t, wEm, 0.85)];
      (model.rotated ??= []).push({ x0: Math.min(...cs.map((c) => c[0])), y0: Math.min(...cs.map((c) => c[1])), x1: Math.max(...cs.map((c) => c[0])), y1: Math.max(...cs.map((c) => c[1])), size, text: it.str });
      continue;
    }
    const style = tc.styles[it.fontName] ?? {};
    const ascent = typeof style.ascent === "number" && style.ascent > 0.5 ? Math.min(style.ascent, 1.05) : 0.85;
    const descent = typeof style.descent === "number" && style.descent < 0 ? Math.max(style.descent, -0.35) : -0.22;
    const baseline = t[5];
    const x0 = t[4];
    const width = it.width || size * it.str.length * 0.5;
    const fi = infoOf(it.fontName);

    // 与操作符流中的字符对齐，取得颜色与"伪粗体"（描边加粗）：用前几个字符在操作符字符流里定位
    let color = "000000", fakeBold = false, smallCaps = false, hidden = false;
    let natural: number | undefined;
    // 一个文字项里颜色 / 伪粗体有变化（行首蓝色的引用编号 "[23]" 接着黑色正文）：pdf.js 按字体合并文字项、不看颜色，
    // 整项取第一个字的颜色会把整行正文染成引用的蓝色。按变化处切成几段，各自的颜色、位置、自然字宽
    let pieces: Array<{ str: string; x0: number; x1: number; color: string; fakeBold: boolean; natural?: number }> = [];
    // 字距加宽的文字（"a r t i c l e"）：pdf.js 按间距在每个字母之间插入了空格，还原成一个词，加宽由字符间距体现
    const spaced = /^(?:\S ){3,}\S$/u.test(it.str);
    const chars = [...it.str].filter((c) => c.trim());
    if (chars.length) {
      const joined = chars.join("");
      // 文字项与操作符流的顺序一致：优先在游标处原位匹配；对不上时只在附近小范围内重新同步，
      // 避免"•"这类短文字误配到后面很远的同一字符上
      const probe = joined.slice(0, Math.min(6, joined.length));
      const fits = (pos: number) => opText.startsWith(probe, pos);
      let at = -1;
      if (fits(ci)) at = ci;
      else {
        for (let d = 1; d <= 80 && at === -1; d++) {
          if (fits(ci + d)) at = ci + d;
          else if (probe.length >= 3 && ci - d >= 0 && fits(ci - d)) at = ci - d;
        }
        if (at === -1 && probe.length >= 6) {
          const far = opText.indexOf(joined.slice(0, Math.min(16, joined.length)), ci);
          if (far !== -1 && far - ci < 4000) at = far;
        }
      }
      if (at !== -1) {
        color = textColors[at].color;
        fakeBold = textColors[at].fakeBold;
        // 逐字核对并累计自然字宽；记下每个字形的起点（em）与它之前已计入的空格字形数
        let pos = at, em = 0, spaces = 0, matched = 0, lower = 0, wide = 0;
        const starts: number[] = [], spacesAt: number[] = [];
        for (const ch of joined) {
          if (opText[pos] !== ch) break;
          if (/^[a-z]$/.test(ch) && textColors[pos].adv) {
            const mode = advMode.get(`${rawNames.get(textColors[pos].font) ?? textColors[pos].font}|${ch}`);
            lower++;
            if (mode && textColors[pos].adv > 1.06 * mode) wide++;
          }
          const lead = pos > at ? textColors[pos].spaceBefore : 0;
          if (lead > 0) spaces++;
          starts.push(em + lead);
          spacesAt.push(spaces);
          em += textColors[pos].adv + lead;
          pos++;
          matched++;
        }
        ci = pos;
        // 不可见的文字（渲染模式 3 / 7：扫描件的 OCR 识别层）
        if (matched > 0) hidden = textColors.slice(at, at + matched).filter((t) => t.hidden).length > 0.5 * matched;
        if (matched === joined.length && em > 0) {
          // 用 TJ 位移代替空格字形的 PDF：按字体空格宽度补上词间空格
          const inner = spaced ? 0 : (it.str.trim().match(/\s+/g) ?? []).length;
          const spEm = spaceEm.get(it.fontName) ?? 0.25;
          const missing = spaces < inner;
          if (missing) em += (inner - spaces) * spEm;
          natural = em * size;
          // 同一字形的字宽总是相同，普通文字不会出现偏差；有一半以上的小写字母变宽即为小型大写
          smallCaps = lower >= 3 && wide >= Math.max(2, 0.6 * lower);
          // 按颜色 / 伪粗体切段（只处理 BMP 字符：操作符流按 UTF-16 码元记录）
          const keyOf = (j: number) => `${textColors[at + j].color}|${textColors[at + j].fakeBold ? 1 : 0}`;
          // 跨过表格竖线的文字项：相邻两格的文字间距不大时，pdf.js 当作词间空格把它们合成一项（"…testing 2027-02-14"），
          // 整项按中心落进左边一格、右边一格变空。在竖线所在的词间空白处切开
          const mid = baseline - 0.3 * size;
          const vlines = model.segs.filter((g) => !g.horizontal && g.x0 > x0 && g.x1 < x0 + width && g.y1 - g.y0 >= 0.8 * size && g.y0 <= mid && g.y1 >= mid);
          if (!spaced && !/[\ud800-\udfff]/.test(it.str) && joined.length > 1 && (vlines.length || [...joined].some((_, j) => j > 0 && keyOf(j) !== keyOf(j - 1)))) {
            // 每个非空白字符在 it.str 中的下标，以及它前面 it.str 里的空白段数（TJ 位移代替空格时据此补上空格宽度）
            const idx: number[] = [], gapsBefore: number[] = [];
            let gaps = 0, prevSpace = false;
            for (let k = 0; k < it.str.length; k++) {
              if (!it.str[k].trim()) { if (!prevSpace && idx.length) gaps++; prevSpace = true; continue; }
              prevSpace = false;
              idx.push(k);
              gapsBefore.push(gaps);
            }
            const startEm = (j: number) => starts[j] + (missing ? Math.max(0, gapsBefore[j] - spacesAt[j]) * spEm : 0);
            const atRule = (j: number) => {
              if (!vlines.length || gapsBefore[j] === gapsBefore[j - 1]) return false;
              const a = x0 + (width * (startEm(j - 1) + textColors[at + j - 1].adv)) / em, b = x0 + (width * startEm(j)) / em;
              // 两个操作合成的一项里，两段之间的真实间距按一个空格估算，位置会差几磅：两边各放宽半个字号
              return vlines.some((g) => (g.x0 + g.x1) / 2 > a - 0.5 * size && (g.x0 + g.x1) / 2 < b + 0.5 * size);
            };
            const cuts = [0, ...[...joined].map((_, j) => j).filter((j) => j > 0 && (keyOf(j) !== keyOf(j - 1) || atRule(j)))];
            if (cuts.length > 1) pieces = cuts.map((j, k) => {
              const next = cuts[k + 1];
              const f0 = k === 0 ? 0 : startEm(j) / em, f1 = next === undefined ? 1 : startEm(next) / em;
              return {
                str: it.str.slice(k === 0 ? 0 : idx[j], next === undefined ? it.str.length : idx[next]),
                x0: x0 + width * f0, x1: x0 + width * f1,
                color: textColors[at + j].color, fakeBold: textColors[at + j].fakeBold, natural: natural! * (f1 - f0),
              };
            });
          }
        }
      } else if (textColors[ci]) {
        color = textColors[ci].color;
      }
    }

    if (!pieces.length) pieces = [{ str: it.str, x0, x1: x0 + width, color, fakeBold, natural }];
    // 扫描图上的 OCR 识别层：看不见的文字压在整页扫描图上，转成正文会与图里的字重叠成两层；不转换，只计数
    if (hidden) {
      const cx = x0 + width / 2, cy = baseline - 0.3 * size;
      if (model.images.some((im) => cx >= im.x0 && cx <= im.x1 && cy >= im.y0 && cy <= im.y1)) {
        model.ocrChars = (model.ocrChars ?? 0) + it.str.replace(/\s/g, "").length;
        continue;
      }
    }
    for (const pc of pieces) {
      const sym = mapSymbolFont(expandLigatures((spaced ? pc.str.replace(/ /g, "") : pc.str).replace(/\u00ad/g, "")), fi.family);
      if (!sym.text.trim()) continue;
      const bold = fi.bold || pc.fakeBold, w = pc.x1 - pc.x0, nat = pc.natural;
      const wordW = measureWord(sym.text, sym.font, bold, fi.italic || sheared, Math.round(size * 2) / 2) ?? undefined;
      const chars = Math.max(1, sym.text.length);
      // 等宽字体被替换成更宽的 Courier New（TeX 的打字机字体 CMTT / SFTT 每字 0.525 em，Courier New 是 0.6 em）：
      // 按差值收紧字符间距，使文字仍占原来的宽度，否则并排的作者邮箱、居中的网址会互相挤压、折到下一行。
      // 等宽字体每个字的差值相同，同字号的片段收紧量一致，不会把文字切成碎片；比例字体由段落的不折行校验处理
      const fit = sym.font === "Courier New" && nat && wordW && !spaced && wordW > 1.04 * Math.min(w, nat)
        ? Math.max(-0.12 * size, (Math.min(w, nat) - wordW) / chars) : undefined;
      model.spans.push({
        text: sym.text,
        x0: pc.x0, x1: pc.x1,
        top: baseline - ascent * size,
        bottom: baseline - descent * size,
        baseline,
        size: Math.round(size * 2) / 2,
        font: sym.font,
        bold,
        italic: fi.italic || sheared,
        color: pc.color,
        natural: nat,
        spaceW: (spaceEm.get(it.fontName) ?? 0.25) * size,
        rawFont: rawNames.get(it.fontName),
        math: fi.math,
        type3: isType3(it.fontName) || undefined,
        wordW,
        wordSpaceW: measureWord(" ", sym.font, bold, fi.italic || sheared, Math.round(size * 2) / 2) ?? undefined,
        smallCaps: smallCaps || (isSmallCapsFont(rawNames.get(it.fontName)) && /[a-z]/.test(sym.text) && !/[A-Z]/.test(sym.text)) || undefined,
        // 字距加宽 / 紧缩：pdf.js 插了空格的逐字母排列，或单个词（不受两端对齐的词间距影响）的实际宽度明显偏离自然宽度
        tracking: nat && (spaced || (!/\s/.test(sym.text) && sym.text.length >= 3 && Math.abs(w / nat - 1) > 0.12))
          ? (w - (wordW && wordW > 1.04 * nat ? wordW : nat)) / chars : fit,
      });
    }
  }
  model.spans = mergeLetterSpaced(model.spans);
  // 分层压缩的扫描页（MRC：一张铺满页面的彩色底图，上面用 1 位图像蒙版按墨色画出文字层、签名层）：没有一层单独是这一页。
  // 原来底图当整页图保留、蒙版各自合成成小图叠在上面，这一页既不算扫描页、不拆块，文字识别后整页图换成段落，叠在上面的
  // 小图却留在原处，与标签分开、跑到下一页（Project Panther APA 的两张签署页，2026-12-03）。没有文字层时把蒙版合成进底图，
  // 合成后的一页按扫描图处理（拆块、文字识别）
  if (!scanned && colorPage && model.masks.length && !model.spans.some((sp) => sp.text.trim())) {
    const layered = flattenLayers(colorPage.pixels, colorPage.box, model.masks);
    if (layered) {
      model.masks = model.masks.filter((m) => !layered.used.has(m));
      colorPage.image.png = layered.png;
      colorPage.image.pxW = layered.w;
      colorPage.image.pxH = layered.h;
      if (!colorPage.swapped) scanned = { gray: { data: layered.gray, w: layered.w, h: layered.h }, box: colorPage.box, image: colorPage.image };
      else lone = { gray: { data: layered.gray, w: layered.w, h: layered.h }, image: colorPage.image };
      model.layeredScan = true;
    }
  }
  // 页上只有一张扫描图、图框正好是页面框横竖互换（PDF 工具换了页面的宽高、没转图）：阅读器里这页只显示一部分，
  // 一边空着、另一边被裁掉（US20040163766A1 的第 2、6、9、11、12、16 页，2026-11-27）。这一页按扫描图的大小和方向取，
  // 图完整保留，也能像别的扫描页一样拆开
  if (!scanned && lone && model.images.length === 1 && !model.spans.some((sp) => sp.text.trim()) && !model.paths.length && !model.segs.length && !model.fills.length && !model.masks.length) {
    const im = lone.image, bw = im.x1 - im.x0, bh = im.y1 - im.y0;
    if (Math.abs(model.width - model.height) > 0.1 * Math.max(model.width, model.height) && Math.abs(bw - model.height) <= 0.03 * model.height && Math.abs(bh - model.width) <= 0.03 * model.width) {
      const dx = im.x0, dy = im.y0;
      im.x0 -= dx; im.x1 -= dx; im.y0 -= dy; im.y1 -= dy;
      model.width = bw;
      model.height = bh;
      model.reoriented = true;
      scanned = { gray: lone.gray, box: { x0: im.x0, y0: im.y0, x1: im.x1, y1: im.y1 }, image: im };
    }
  }
  // 页面大得不像纸的整页照片（1.4.19）：没存分辨率的照片、截图按每英寸 72 像素放进 PDF，一张 1980×2777 像素的照片成了
  // 27.5×38.6 英寸的一页（2026-12-09 会话 60464e6d，ABB 登记摘录）。拆块按磅数认字形（长宽超过 30 pt 的算图形、不到 1.3 pt 的
  // 算噪点），这页上的字有二三十磅高，一大半认成了图形，留在底图上没有翻译；Word 的页面也最大只有 22 英寸。页上只有这一张
  // 整页图、没有文字和矢量图形，页面的长边超过 22 英寸、图的分辨率不到每英寸 100 像素时，按页面的宽高比取 A4 或 Letter 纸，
  // 整页等比缩到纸上（图的像素不变）。印成大幅面的图纸按 150 dpi 以上扫描，不受影响
  const sheet = scanned ?? (colorPage && !colorPage.swapped ? colorPage : null);
  if (sheet && opts.scanBlocks && model.images.length === 1 && !model.spans.some((sp) => sp.text.trim()) && !model.paths.length && !model.segs.length && !model.fills.length && !model.masks.length) {
    const fit = paperFit(model.width, model.height, sheet.image);
    if (fit) {
      const inches: [number, number] = [Math.round((model.width / 72) * 10) / 10, Math.round((model.height / 72) * 10) / 10];
      for (const b of [sheet.box, sheet.image]) { b.x0 *= fit.scale; b.y0 *= fit.scale; b.x1 *= fit.scale; b.y1 *= fit.scale; }
      model.width *= fit.scale;
      model.height *= fit.scale;
      model.rescaled = { scale: Math.round(fit.scale * 1000) / 1000, paper: fit.paper, inches };
    }
  }
  // 彩色的整页扫描（2026-12-03 Series B 认购协议第 33、34 页：淡紫色底、红色印章压着公司名、蓝黑签名的签署页）：原来只有
  // 单通道的扫描图拆块，彩色的整页保留、标成 unknown，调用方识别文字后整页图换成段落，签名、印章只剩
  // “〔手写签名：无法辨认〕”“〔印章：…〕”，看不出签了没有。要求分块、没有文字层也没有叠层蒙版时，按印刷墨迹的灰度（printInk：
  // 红色不算墨迹）拆块，底图用彩色原图抹掉分了块的字形，签名、印章照原样留在底图上
  let colorScan: { data: Uint8Array | Uint8ClampedArray; ch: 1 | 3 | 4 } | undefined;
  // 加深了浅笔画的页（见 faintInk）：拆块时块图也画上比墨迹浅、比纸色深的笔画（1.4.22，见 scanTextBlocks 的 faintOf）
  let faintScan: { otsu: number; cut: number } | undefined;
  if (!scanned && opts.scanBlocks && colorPage && !colorPage.swapped && !model.masks.length && !model.spans.some((sp) => sp.text.trim())) {
    // 歪着扫的（手放的签署页常歪一两度）先转正：歪得多了，一行字的两半连不成一行，一句话拆成两块分开翻译
    let pixels = colorPage.pixels;
    let ink = printInk(pixels);
    // 拍照的页上笔画浅的字先加深（1.4.19，见 faintInk）：只改拆块看的墨迹灰度，彩色底图照旧。块图是按这份灰度重画的：
    // 1.4.22 起比墨迹浅的笔画也画进块图（faintScan）
    const faint = faintInk(ink);
    if (faint) {
      darkenFaint(ink.data, faint);
      model.faintInk = faint.cut;
      faintScan = faint;
    }
    const skew = skewOf(ink);
    if (skew) {
      pixels = deskewPixels(pixels, skew);
      ink = printInk(pixels);
      if (faint) darkenFaint(ink.data, faint);
      model.deskewed = Math.round(skew * 100) / 100;
    }
    scanned = { gray: ink, box: colorPage.box, image: colorPage.image };
    colorScan = { data: pixels.data, ch: pixels.ch };
  }
  // 黑白的整页扫描也先转正（1.4.16）：只有彩色扫描转正过（1.4.5）。分块时一行字、一道横线、一道竖线都按像素行、像素列量：
  // 1988 年 Form 4562 歪了 1.4°、Schedule C 歪了 1.75°，一道 400 pt 的横线左右两端差出 50 个像素，
  // 没有一行像素量得出整道横线，隔着横线的表单行（第 2–5 行、第 8–9 行）并成一块，译文压着横线；竖线也没有一列量得出四分之一页高，
  // 整页没认成表单，碰着框线的字母（"Amort"、"rcentage"）留在底图上（2026-12-07 会话 0fa90e58）。
  // 1040 表两页只歪 0.3–0.4°，原来的容差够用：不到半度的不转，与原来一样
  if (scanned && !colorScan && opts.scanBlocks && !model.spans.some((sp) => sp.text.trim())) {
    const g = scanned.gray, skew = skewOf(g);
    if (Math.abs(skew) >= MONO_DESKEW_MIN) {
      const turned = deskewPixels({ data: g.data, w: g.w, h: g.h, ch: 1 }, skew);
      // 黑白两值的扫描（1 位图）转正后仍是两值：插值出来的灰边按分块认墨迹的一半灰度归黑归白。留着灰边，底图与块图存成
      // PNG 压不小（Schedule C 一页 0.2 MB 变 1.3 MB），分块也只认得一半灰度以下的墨迹
      let grey = 0, seen = 0;
      for (let i = 0; i < g.data.length; i += 97) { seen++; if (g.data[i] !== 0 && g.data[i] !== 255) grey++; }
      if (grey <= 0.001 * seen) for (let i = 0; i < turned.data.length; i++) turned.data[i] = turned.data[i] < 128 ? 0 : 255;
      scanned = { ...scanned, gray: { data: turned.data, w: turned.w, h: turned.h } };
      model.deskewed = Math.round(skew * 100) / 100;
    }
  }
  if (scanned) {
    const split = splitScan(scanned.gray, scanned.box, model.spans.map((sp) => ({ x0: sp.x0, y0: sp.top, x1: sp.x1, y1: sp.bottom, text: sp.text, baseline: sp.baseline, size: sp.size })), { blocks: opts.scanBlocks, color: colorScan, faint: faintScan });
    if (split) {
      // 文字层两段数字之间、只在图里的小数点（"12 5" → "12.5"）：写回文字层（点已从格线图上抹掉）。同一段里的从后往前改
      for (const pt of [...(split.formPoints ?? [])].sort((a, b) => b.text - a.text || b.at - a.at)) {
        const sp = model.spans[pt.text];
        if (!sp) continue;
        sp.text = sp.text.slice(0, pt.at) + "." + sp.text.slice(pt.at + (pt.replace ? 1 : 0));
        if (!pt.replace) {
          if (sp.natural !== undefined) sp.natural += 0.278 * sp.size;
          if (pt.at >= sp.text.trimEnd().length - 1) sp.x1 = Math.max(sp.x1, pt.x1);
        }
        sp.wordW = measureWord(sp.text, sp.font, sp.bold, sp.italic, sp.size) ?? sp.wordW;
      }
      model.scan = { ...split, image: scanned.image };
    }
  }
  return model;
}

/**
 * 页面比纸大得多的整页照片缩到哪种纸上（1.4.19，见 extractPage）：页面的长边超过 22 英寸（Word 页面的上限）、整页图的分辨率
 * 不到每英寸 100 像素时，按宽高比取 A4（1:1.414）或 Letter（1:1.294）中相近的一种，返回整页等比缩到纸上的比例；横放的页取横放的纸
 */
function paperFit(width: number, height: number, image: ImageBox): { scale: number; paper: "A4" | "Letter" } | undefined {
  const long = Math.max(width, height), short = Math.min(width, height);
  if (long <= 22 * 72 || !image.pxW || !image.pxH) return undefined;
  const dpi = Math.max(image.pxW / ((image.x1 - image.x0) / 72), image.pxH / ((image.y1 - image.y0) / 72));
  if (dpi >= 100) return undefined;
  const papers = [{ paper: "A4" as const, short: 595.28, long: 841.89 }, { paper: "Letter" as const, short: 612, long: 792 }];
  const r = short / long;
  const p = papers.reduce((a, q) => (Math.abs(q.short / q.long - r) < Math.abs(a.short / a.long - r) ? q : a));
  return { scale: Math.min(p.short / short, p.long / long), paper: p.paper };
}

/**
 * 逐字母定位的加宽字距标题（"A R T I C L E  I N F O"）：PDF 把每个字母画成独立的文字项，
 * 字母之间的空隙就是字距。≥ 4 个同字体、同字号、同基线的单字符文字项、间隙规则 → 合成词，加宽由字符间距体现；
 * 间隙明显更大（> 1.7 倍字母间距）处是词间空格
 */
function mergeLetterSpaced(spans: Span[]): Span[] {
  const idx = spans.map((_, i) => i).filter((i) => spans[i].text.trim().length === 1 && !spans[i].img && !spans[i].math);
  idx.sort((a, b) => spans[a].baseline - spans[b].baseline || spans[a].x0 - spans[b].x0);
  const drop = new Set<number>(), add: Span[] = [];
  for (let a = 0; a < idx.length; ) {
    let b = a + 1;
    const f = spans[idx[a]];
    while (b < idx.length) {
      const p = spans[idx[b - 1]], q = spans[idx[b]];
      const gap = q.x0 - p.x1;
      if (Math.abs(q.baseline - f.baseline) > 0.3 || q.font !== f.font || q.size !== f.size || q.bold !== f.bold || q.italic !== f.italic || q.color !== f.color || gap < 0.08 * f.size || gap > 1.2 * f.size) break;
      // 两个字母之间夹着别的文字项（R₁¹, R₂¹ 的上下标、逗号）：是公式里各自独立的字母，不是加宽字距
      if (spans.some((o) => o !== p && o !== q && o.text.trim() && o.x0 >= p.x1 - 0.3 && o.x1 <= q.x0 + 0.3 && Math.abs(o.baseline - f.baseline) <= 0.8 * f.size)) break;
      b++;
    }
    const run = idx.slice(a, b);
    a = b > a + 1 ? b : a + 1;
    if (run.length < 4) continue;
    const gaps = run.slice(1).map((k, i) => spans[k].x0 - spans[run[i]].x1);
    const med = [...gaps].sort((x, y) => x - y)[Math.floor(gaps.length / 2)];
    // 字母间距必须规则：绝大多数间隙与中位数相差不大（排除"每个字母恰好分开"的偶然情形）
    if (gaps.filter((g) => g <= 1.7 * med + 0.3 && Math.abs(g - med) <= 0.35 * Math.max(med, 0.5)).length < 0.6 * gaps.length) continue;
    const words: number[][] = [[run[0]]];
    run.slice(1).forEach((k, i) => (gaps[i] > 1.7 * med + 0.3 ? words.push([k]) : words[words.length - 1].push(k)));
    for (const w of words) {
      const ss = w.map((k) => spans[k]);
      const first = ss[0], last = ss[ss.length - 1];
      const natural = ss.every((x) => x.natural) ? ss.reduce((n, x) => n + x.natural!, 0) : undefined;
      add.push({ ...first, text: ss.map((x) => x.text).join(""), x1: last.x1, natural, wordW: ss.every((x) => x.wordW) ? ss.reduce((n, x) => n + x.wordW!, 0) : undefined,
        tracking: ss.length > 1 && natural ? (last.x1 - first.x0 - natural) / ss.length : undefined, top: Math.min(...ss.map((x) => x.top)), bottom: Math.max(...ss.map((x) => x.bottom)),
        smallCaps: ss.every((x) => x.smallCaps) || undefined });
    }
    for (const k of run) drop.add(k);
  }
  return drop.size ? [...spans.filter((_, i) => !drop.has(i)), ...add] : spans;
}
