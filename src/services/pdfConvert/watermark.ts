/**
 * 水印（流式模式）：每页同一位置、同一形状的浅色大图形（"CONFIDENTIAL""DRAFT"等斜印的字，以轮廓路径画出）。
 *
 * 原来它们按普通矢量图形处理：压在正文上的页，图形算"零散的矢量图形"丢掉；文字少的末页，整组被认成"矢量图"，
 * 连同压在下面的文字（文件编号）一起渲染成一张图片插在正文里（2026-12-04 会话 c33c9324，SONGS 保密协议：
 * 前三页的 CONFIDENTIAL 消失，第 4 页的成了正文中的一张图，译文里独占一页）。
 *
 * 认出来以后，从各页去掉这组图形（不再参与矢量图、关系图的识别，也不计入"未能转换"），整组写进页眉，
 * 按页面绝对坐标衬在文字下方（Word 水印的做法）：每页都有，位置、颜色、透明度照原样，不随正文移动，翻译后照样在。
 *
 * 判据（都要满足）：
 * - 一条路径在 80% 以上的页上出现（位置、大小相差 0.5pt 以内、颜色和透明度相同）；只有一页的文件，要求这组图形压在
 *   至少 3 行正文上；
 * - 颜色浅：按透明度叠在白纸上的亮度 ≥ 0.6（深色的重复图形是页眉的徽标、横线，照原来处理）；
 * - 一页上这组路径合起来宽、高都超过页面的 25%，而且至少 3 条、过半是曲线或斜线（字的轮廓）；
 *   成片的浅色矩形（表格底纹、页眉色带）不算。
 */

import type { PageModel, VectorPath } from "./extract.js";

export interface WatermarkPlan {
  /** 按原绘制顺序的图形（页面坐标，pt） */
  shapes: VectorPath[];
  x0: number; y0: number; x1: number; y1: number;
  /** 出现水印的页（从 1 起） */
  pages: number[];
}

const key = (v: VectorPath) =>
  [v.x0, v.y0, v.x1, v.y1].map((n) => Math.round(n * 2)).join(",") + `|${v.fill ?? ""}|${v.stroke ?? ""}|${(v.fillAlpha ?? 1).toFixed(2)}|${(v.strokeAlpha ?? 1).toFixed(2)}|${v.d.length}`;

/** 叠在白纸上的亮度（0–1） */
function lightness(v: VectorPath): number {
  const c = v.fill ?? v.stroke;
  if (!c) return 1;
  const n = parseInt(c, 16);
  if (!Number.isFinite(n)) return 0;
  const a = v.fill ? v.fillAlpha ?? 1 : v.strokeAlpha ?? 1;
  const ch = [(n >> 16) & 255, (n >> 8) & 255, n & 255].map((x) => (x / 255) * a + (1 - a));
  return 0.2126 * ch[0] + 0.7152 * ch[1] + 0.0722 * ch[2];
}

const curvy = (v: VectorPath) => v.d.some((c) => c[0] === "C") || v.d.some((c, i) => {
  if (c[0] !== "L" || i === 0) return false;
  const p = v.d[i - 1];
  if (p[0] === "Z") return false;
  const px = p[p.length - 2] as number, py = p[p.length - 1] as number;
  const dx = Math.abs((c[1] as number) - px), dy = Math.abs((c[2] as number) - py);
  return Math.min(dx, dy) > 0.1 * Math.max(dx, dy) + 0.05;
});

/**
 * 找出水印，从各页去掉（返回新数组，不改动 pages 里原有的数组），返回水印；没有时返回 undefined。
 * pages 是 buildDocModel 里的副本
 */
export function takeWatermark(pages: PageModel[]): WatermarkPlan | undefined {
  const withVectors = pages.filter((pg) => pg.vectors?.length && !pg.scan);
  if (!withVectors.length) return undefined;
  // 每个签名出现在哪几页
  const seen = new Map<string, Set<number>>();
  for (const pg of withVectors) for (const v of pg.vectors!) {
    if (lightness(v) < 0.6) continue;
    const k = key(v);
    if (!seen.has(k)) seen.set(k, new Set());
    seen.get(k)!.add(pg.index);
  }
  const need = pages.length === 1 ? 1 : Math.max(2, Math.ceil(0.8 * pages.length));
  const marks = new Set([...seen.entries()].filter(([, s]) => s.size >= need).map(([k]) => k));
  if (!marks.size) return undefined;

  // 以出现水印的第一页为准，检查这组图形够大、像字
  const groups = new Map<PageModel, VectorPath[]>();
  for (const pg of withVectors) {
    const g = pg.vectors!.filter((v) => marks.has(key(v)));
    if (g.length) groups.set(pg, g);
  }
  const [firstPg, first] = [...groups.entries()][0];
  const box = {
    x0: Math.min(...first.map((v) => v.x0)), y0: Math.min(...first.map((v) => v.y0)),
    x1: Math.max(...first.map((v) => v.x1)), y1: Math.max(...first.map((v) => v.y1)),
  };
  if (first.length < 3 || first.filter(curvy).length * 2 <= first.length) return undefined;
  if (box.x1 - box.x0 < 0.25 * firstPg.width || box.y1 - box.y0 < 0.25 * firstPg.height) return undefined;
  if (pages.length === 1) {
    const under = new Set(firstPg.spans.filter((s) => s.text.trim() && (s.x0 + s.x1) / 2 >= box.x0 && (s.x0 + s.x1) / 2 <= box.x1 &&
      (s.top + s.bottom) / 2 >= box.y0 && (s.top + s.bottom) / 2 <= box.y1).map((s) => Math.round(s.baseline)));
    if (under.size < 3) return undefined;
  }

  // 从各页去掉：矢量图形、用于识别矢量图的路径（落在某条水印路径里、颜色相同），以及"零散的矢量图形"计数
  for (const [pg, g] of groups) {
    const gone = new Set(g);
    pg.vectors = pg.vectors!.filter((v) => !gone.has(v));
    const inMark = (p: { x0: number; y0: number; x1: number; y1: number; fillColor?: string; strokeColor?: string; filled: boolean }) =>
      g.some((v) => p.x0 >= v.x0 - 0.5 && p.x1 <= v.x1 + 0.5 && p.y0 >= v.y0 - 0.5 && p.y1 <= v.y1 + 0.5 &&
        (p.filled ? p.fillColor === v.fill : p.strokeColor === v.stroke));
    const lost = pg.paths.filter((p) => inMark(p));
    pg.paths = pg.paths.filter((p) => !inMark(p));
    const lostCurvy = lost.filter((p) => (p.curved || p.diagonal) && (p.x1 - p.x0) * (p.y1 - p.y0) > 4).length;
    // 横平竖直的笔画（不斜放的水印里 I、T、E 的竖横）记成了色块、线段：一并去掉
    const inShape = (b: { x0: number; y0: number; x1: number; y1: number }, color: string) =>
      g.some((v) => b.x0 >= v.x0 - 0.5 && b.x1 <= v.x1 + 0.5 && b.y0 >= v.y0 - 0.5 && b.y1 <= v.y1 + 0.5 && (color === v.fill || color === v.stroke));
    pg.fills = pg.fills.filter((f) => !inShape(f, f.color));
    pg.segs = pg.segs.filter((s) => !inShape(s, s.color));
    pg.vectorShapes = Math.max(0, pg.vectorShapes - lostCurvy);
  }
  return { shapes: first, ...box, pages: [...groups.keys()].map((pg) => pg.index + 1) };
}
