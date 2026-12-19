/**
 * PNG / JPEG 图片 → 一页 PDF，供 PDF → Word 引擎按扫描页处理（pdf2word 1.5.0 起接受图片输入）。
 *
 *   - JPEG 原样嵌入（DCTDecode，不重新压缩）；灰度、RGB、CMYK（Adobe 反相的 CMYK 带 Decode 数组）
 *   - PNG 解码后重新以 Flate 写入：没有透明度时保留原来的位深与颜色（黑白 1 位、调色板仍是 1 位、Indexed），
 *     有透明度（alpha 通道、tRNS）或 16 位时合成到白底、降为 8 位；支持隔行扫描（Adam7）
 *   - EXIF 方向（手机拍照常见）：按方向把图转正后放进页面，页面是转正后的方向
 *   - 页面大小：图片记录了分辨率（JFIF / pHYs）且按它算出的大小在 A6 到 A3 之间时用实际尺寸；
 *     否则（没有记录、72/96 dpi 的屏幕默认值导致过大等）等比缩放到 A4（横向图片用横向 A4）
 */

import zlib from "node:zlib";

export type ImageFormat = "png" | "jpeg";

export function sniffImage(buf: Buffer): ImageFormat | null {
  if (buf.length >= 8 && buf.readUInt32BE(0) === 0x89504e47 && buf.readUInt32BE(4) === 0x0d0a1a0a) return "png";
  if (buf.length >= 3 && buf[0] === 0xff && buf[1] === 0xd8 && buf[2] === 0xff) return "jpeg";
  return null;
}

export class ImageReadError extends Error {}

interface XObject {
  w: number;
  h: number;
  /** 图像字典里除 Type / Subtype / Width / Height / Length 以外的条目 */
  dict: string;
  data: Buffer;
  /** 每英寸像素数（没有记录时 undefined） */
  dpi?: [number, number];
  /** EXIF 方向 1–8 */
  orientation: number;
}

// ---------------------------------------------------------------------------
// EXIF 方向
// ---------------------------------------------------------------------------

/** TIFF 结构（EXIF 正文）里 IFD0 的 Orientation（0x0112）；没有或读不懂时 1 */
function exifOrientation(tiff: Buffer): number {
  try {
    if (tiff.length < 8) return 1;
    const le = tiff.toString("latin1", 0, 2) === "II";
    if (!le && tiff.toString("latin1", 0, 2) !== "MM") return 1;
    const u16 = (o: number) => (le ? tiff.readUInt16LE(o) : tiff.readUInt16BE(o));
    const u32 = (o: number) => (le ? tiff.readUInt32LE(o) : tiff.readUInt32BE(o));
    const ifd = u32(4);
    const n = u16(ifd);
    for (let i = 0; i < n; i++) {
      const e = ifd + 2 + i * 12;
      if (u16(e) === 0x0112) {
        const v = u16(e + 8);
        return v >= 1 && v <= 8 ? v : 1;
      }
    }
  } catch {
    /* 越界：当作没有 */
  }
  return 1;
}

// ---------------------------------------------------------------------------
// JPEG
// ---------------------------------------------------------------------------

function jpegXObject(buf: Buffer): XObject {
  let off = 2;
  let w = 0, h = 0, comps = 0, bits = 8;
  let adobe = false, orientation = 1;
  let dpi: [number, number] | undefined;
  while (off + 4 <= buf.length) {
    if (buf[off] !== 0xff) throw new ImageReadError("JPEG 文件结构损坏");
    const marker = buf[off + 1];
    if (marker === 0xff) { off++; continue; }
    if (marker === 0xd8 || (marker >= 0xd0 && marker <= 0xd7) || marker === 0x01) { off += 2; continue; }
    if (marker === 0xd9 || marker === 0xda) break;
    const len = buf.readUInt16BE(off + 2);
    const seg = buf.subarray(off + 4, off + 2 + len);
    if (marker === 0xe0 && seg.toString("latin1", 0, 5) === "JFIF\0" && seg.length >= 12) {
      const unit = seg[7], x = seg.readUInt16BE(8), y = seg.readUInt16BE(10);
      if (unit === 1 && x && y) dpi = [x, y];
      else if (unit === 2 && x && y) dpi = [x * 2.54, y * 2.54];
    } else if (marker === 0xe1 && seg.toString("latin1", 0, 6) === "Exif\0\0") {
      orientation = exifOrientation(seg.subarray(6));
    } else if (marker === 0xee && seg.toString("latin1", 0, 5) === "Adobe") {
      adobe = true;
    } else if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
      bits = seg[0];
      h = seg.readUInt16BE(1);
      w = seg.readUInt16BE(3);
      comps = seg[5];
    }
    off += 2 + len;
  }
  if (!w || !h || !comps) throw new ImageReadError("无法读取 JPEG 的尺寸，文件可能已损坏");
  const cs = comps === 1 ? "/DeviceGray" : comps === 3 ? "/DeviceRGB" : comps === 4 ? "/DeviceCMYK" : null;
  if (!cs) throw new ImageReadError(`不支持 ${comps} 个颜色分量的 JPEG`);
  // Photoshop 等写的 CMYK JPEG（带 Adobe APP14）各分量是反相存的
  const decode = comps === 4 && adobe ? " /Decode [1 0 1 0 1 0 1 0]" : "";
  return { w, h, dict: `/ColorSpace ${cs} /BitsPerComponent ${bits === 12 ? 8 : bits}${decode} /Filter /DCTDecode`, data: buf, dpi, orientation };
}

// ---------------------------------------------------------------------------
// PNG
// ---------------------------------------------------------------------------

const CHANNELS: Record<number, number> = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 };

function paeth(a: number, b: number, c: number) {
  const p = a + b - c, pa = Math.abs(p - a), pb = Math.abs(p - b), pc = Math.abs(p - c);
  return pa <= pb && pa <= pc ? a : pb <= pc ? b : c;
}

/** 去掉一幅（或隔行扫描的一遍）的行过滤，返回连续的扫描行 */
function unfilter(src: Buffer, at: number, w: number, h: number, bpp: number, rowBytes: number): { rows: Buffer; next: number } {
  const out = Buffer.alloc(rowBytes * h);
  for (let y = 0; y < h; y++) {
    if (at >= src.length) throw new ImageReadError("PNG 图像数据不完整");
    const ft = src[at++];
    const row = y * rowBytes, prev = row - rowBytes;
    for (let x = 0; x < rowBytes; x++) {
      const raw = src[at + x] ?? 0;
      const a = x >= bpp ? out[row + x - bpp] : 0;
      const b = y > 0 ? out[prev + x] : 0;
      const c = y > 0 && x >= bpp ? out[prev + x - bpp] : 0;
      let v: number;
      switch (ft) {
        case 0: v = raw; break;
        case 1: v = raw + a; break;
        case 2: v = raw + b; break;
        case 3: v = raw + ((a + b) >> 1); break;
        case 4: v = raw + paeth(a, b, c); break;
        default: throw new ImageReadError(`PNG 行过滤类型无法识别：${ft}`);
      }
      out[row + x] = v & 0xff;
    }
    at += rowBytes;
  }
  return { rows: out, next: at };
}

/** 一行里第 x 个样本的第 ch 个分量（按位深取出，16 位取高字节，统一成 0–255 以外的原始值） */
function sampleAt(rows: Buffer, rowStart: number, x: number, ch: number, channels: number, depth: number): number {
  if (depth === 8) return rows[rowStart + x * channels + ch];
  if (depth === 16) return rows.readUInt16BE(rowStart + (x * channels + ch) * 2);
  const bitPos = (x * channels + ch) * depth;
  return (rows[rowStart + (bitPos >> 3)] >> (8 - depth - (bitPos & 7))) & ((1 << depth) - 1);
}

function pngXObject(buf: Buffer): XObject {
  let off = 8;
  let w = 0, h = 0, depth = 0, color = -1, interlace = 0;
  let palette: Buffer | undefined, trns: Buffer | undefined;
  let dpi: [number, number] | undefined;
  let orientation = 1;
  const idat: Buffer[] = [];
  while (off + 8 <= buf.length) {
    const len = buf.readUInt32BE(off);
    const type = buf.toString("latin1", off + 4, off + 8);
    const data = buf.subarray(off + 8, off + 8 + len);
    if (type === "IHDR") {
      w = data.readUInt32BE(0); h = data.readUInt32BE(4);
      depth = data[8]; color = data[9]; interlace = data[12];
    } else if (type === "PLTE") palette = data;
    else if (type === "tRNS") trns = data;
    else if (type === "pHYs" && data.length >= 9 && data[8] === 1) {
      const x = data.readUInt32BE(0), y = data.readUInt32BE(4);
      // pHYs 记的是每米像素数（整数）：150 dpi 存成 5906，换回来是 150.012——贴近整数的取整
      const snap = (v: number) => (Math.abs(v - Math.round(v)) < 0.05 ? Math.round(v) : v);
      if (x && y) dpi = [snap(x * 0.0254), snap(y * 0.0254)];
    } else if (type === "eXIf") orientation = exifOrientation(data);
    else if (type === "IDAT") idat.push(data);
    else if (type === "IEND") break;
    off += 12 + len;
  }
  const channels = CHANNELS[color];
  if (!w || !h || !channels || ![1, 2, 4, 8, 16].includes(depth)) throw new ImageReadError("无法读取 PNG 的文件头，文件可能已损坏");
  if (color === 3 && !palette) throw new ImageReadError("调色板 PNG 缺少调色板");
  if (w * h > 400_000_000) throw new ImageReadError(`图片太大（${w}×${h} 像素）`);
  let raw: Buffer;
  try {
    raw = zlib.inflateSync(Buffer.concat(idat));
  } catch {
    throw new ImageReadError("PNG 图像数据无法解压，文件可能已损坏");
  }
  const bitsPerPixel = channels * depth;
  const bpp = Math.max(1, bitsPerPixel >> 3);

  // 去过滤：非隔行一次；Adam7 七遍拼回整幅
  const rowBytes = Math.ceil((w * bitsPerPixel) / 8);
  let rows: Buffer;
  if (!interlace) {
    rows = unfilter(raw, 0, w, h, bpp, rowBytes).rows;
  } else {
    rows = Buffer.alloc(rowBytes * h);
    const passes = [[0, 0, 8, 8], [4, 0, 8, 8], [0, 4, 4, 8], [2, 0, 4, 4], [0, 2, 2, 4], [1, 0, 2, 2], [0, 1, 1, 2]];
    let at = 0;
    for (const [x0, y0, dx, dy] of passes) {
      const pw = Math.ceil((w - x0) / dx), ph = Math.ceil((h - y0) / dy);
      if (pw <= 0 || ph <= 0) continue;
      const prb = Math.ceil((pw * bitsPerPixel) / 8);
      const pass = unfilter(raw, at, pw, ph, bpp, prb);
      at = pass.next;
      for (let py = 0; py < ph; py++) {
        for (let px = 0; px < pw; px++) {
          const X = x0 + px * dx, Y = y0 + py * dy;
          if (bitsPerPixel >= 8) {
            pass.rows.copy(rows, Y * rowBytes + X * bpp, py * prb + px * bpp, py * prb + px * bpp + bpp);
          } else {
            const v = sampleAt(pass.rows, py * prb, px, 0, 1, depth);
            const bitPos = X * depth;
            rows[Y * rowBytes + (bitPos >> 3)] |= v << (8 - depth - (bitPos & 7));
          }
        }
      }
    }
  }

  const transparent = color === 4 || color === 6 || !!trns;
  // 没有透明度、不是 16 位：去过滤后的扫描行原样写入，保留位深与颜色（黑白扫描图仍是 1 位）
  if (!transparent && depth <= 8) {
    let cs: string;
    if (color === 0) cs = "/DeviceGray";
    else if (color === 2) cs = "/DeviceRGB";
    else {
      const n = Math.floor(palette!.length / 3);
      cs = `[/Indexed /DeviceRGB ${n - 1} <${palette!.subarray(0, n * 3).toString("hex")}>]`;
    }
    return { w, h, dict: `/ColorSpace ${cs} /BitsPerComponent ${depth} /Filter /FlateDecode`, data: zlib.deflateSync(rows), dpi, orientation };
  }

  // 其余：合成到白底，8 位灰度或 RGB
  const gray = color === 0 || color === 4;
  const outCh = gray ? 1 : 3;
  const out = Buffer.alloc(w * h * outCh);
  const max = (1 << depth) - 1;
  const to8 = (v: number) => (depth === 16 ? v >> 8 : depth === 8 ? v : Math.round((v * 255) / max));
  const keyGray = color === 0 && trns && trns.length >= 2 ? trns.readUInt16BE(0) : -1;
  const keyRgb = color === 2 && trns && trns.length >= 6 ? [trns.readUInt16BE(0), trns.readUInt16BE(2), trns.readUInt16BE(4)] : null;
  for (let y = 0; y < h; y++) {
    const rs = y * rowBytes;
    for (let x = 0; x < w; x++) {
      let c: number[];
      let alpha = 255;
      if (color === 3) {
        const i = sampleAt(rows, rs, x, 0, 1, depth);
        c = [palette![i * 3] ?? 0, palette![i * 3 + 1] ?? 0, palette![i * 3 + 2] ?? 0];
        if (trns && i < trns.length) alpha = trns[i];
      } else {
        const s: number[] = [];
        for (let ch = 0; ch < channels; ch++) s.push(sampleAt(rows, rs, x, ch, channels, depth));
        if (color === 0) { c = [to8(s[0])]; if (s[0] === keyGray) alpha = 0; }
        else if (color === 2) { c = s.map(to8); if (keyRgb && s[0] === keyRgb[0] && s[1] === keyRgb[1] && s[2] === keyRgb[2]) alpha = 0; }
        else if (color === 4) { c = [to8(s[0])]; alpha = to8(s[1]); }
        else { c = s.slice(0, 3).map(to8); alpha = to8(s[3]); }
      }
      for (let k = 0; k < outCh; k++) {
        const v = c[gray ? 0 : k];
        out[(y * w + x) * outCh + k] = Math.round((v * alpha + 255 * (255 - alpha)) / 255);
      }
    }
  }
  return { w, h, dict: `/ColorSpace ${gray ? "/DeviceGray" : "/DeviceRGB"} /BitsPerComponent 8 /Filter /FlateDecode`, data: zlib.deflateSync(out), dpi, orientation };
}

// ---------------------------------------------------------------------------
// 一页 PDF
// ---------------------------------------------------------------------------

const A4: [number, number] = [595.28, 841.89];

/** 页面大小（pt）：dw、dh 是转正后的像素尺寸 */
function pageSize(dw: number, dh: number, dpi?: [number, number], swapped = false): { W: number; H: number; fitted: boolean } {
  if (dpi && dpi[0] >= 50 && dpi[1] >= 50) {
    const [dx, dy] = swapped ? [dpi[1], dpi[0]] : dpi;
    const W = (dw / dx) * 72, H = (dh / dy) * 72;
    const long = Math.max(W, H), short = Math.min(W, H);
    // A6（298×420）到 A3（842×1191）之间：按记录的分辨率
    if (short >= 290 && long <= 1200) return { W, H, fitted: false };
  }
  const [bw, bh] = dw > dh ? [A4[1], A4[0]] : A4;
  const s = Math.min(bw / dw, bh / dh);
  return { W: dw * s, H: dh * s, fitted: true };
}

const fmt = (n: number) => (Math.round(n * 1000) / 1000).toString();

export interface ImagePdf {
  pdf: Buffer;
  format: ImageFormat;
  width: number;
  height: number;
  orientation: number;
  /** 页面按 A4 等比缩放（图片没有可用的分辨率） */
  fitted: boolean;
}

export function imageToPdf(buf: Buffer): ImagePdf {
  const format = sniffImage(buf);
  if (!format) throw new ImageReadError("文件内容不是 PNG / JPEG");
  const im = format === "png" ? pngXObject(buf) : jpegXObject(buf);
  const swapped = im.orientation >= 5;
  const [dw, dh] = swapped ? [im.h, im.w] : [im.w, im.h];
  const { W, H, fitted } = pageSize(dw, dh, im.dpi, swapped);
  // 图片空间是单位正方形（u 向右、v 向上，图的第一行在 v=1）；按 EXIF 方向映射到转正后的页面
  const m: Record<number, number[]> = {
    1: [W, 0, 0, H, 0, 0],
    2: [-W, 0, 0, H, W, 0],
    3: [-W, 0, 0, -H, W, H],
    4: [W, 0, 0, -H, 0, H],
    5: [0, -H, -W, 0, W, H],
    6: [0, -H, W, 0, 0, H],
    7: [0, H, W, 0, 0, 0],
    8: [0, H, -W, 0, W, 0],
  };
  const content = Buffer.from(`q ${m[im.orientation].map(fmt).join(" ")} cm /Im0 Do Q\n`, "latin1");

  const parts: Buffer[] = [];
  const offsets: number[] = [];
  let size = 0;
  const push = (b: Buffer | string) => {
    const x = typeof b === "string" ? Buffer.from(b, "latin1") : b;
    parts.push(x);
    size += x.length;
  };
  const obj = (n: number, body: string, stream?: Buffer) => {
    offsets[n] = size;
    push(`${n} 0 obj\n${body}\n`);
    if (stream) {
      push("stream\n");
      push(stream);
      push("\nendstream\n");
    }
    push("endobj\n");
  };
  push("%PDF-1.4\n%\xe2\xe3\xcf\xd3\n");
  obj(1, "<< /Type /Catalog /Pages 2 0 R >>");
  obj(2, "<< /Type /Pages /Kids [3 0 R] /Count 1 >>");
  obj(3, `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${fmt(W)} ${fmt(H)}] /Resources << /XObject << /Im0 4 0 R >> >> /Contents 5 0 R >>`);
  obj(4, `<< /Type /XObject /Subtype /Image /Width ${im.w} /Height ${im.h} ${im.dict} /Length ${im.data.length} >>`, im.data);
  obj(5, `<< /Length ${content.length} >>`, content);
  const xref = size;
  push(`xref\n0 6\n0000000000 65535 f \n${offsets.slice(1).map((o) => `${String(o).padStart(10, "0")} 00000 n \n`).join("")}`);
  push(`trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
  return { pdf: Buffer.concat(parts), format, width: dw, height: dh, orientation: im.orientation, fitted };
}
