/**
 * 关系图 / 流程图页：按原页保留图形，只把文字放进原位文本框
 *
 * 律师做的股权关系图、人员关系图、地址对照图（PowerPoint 导出的横向页）：方框、底色、连线、箭头都是矢量路径，人名、公司名、
 * 职务、证据引用是可以提取的文字，散在方框里和连线旁。按正文流式重排时，方框、斜线、箭头丢掉，几十个标签被当成双栏正文和
 * 无框线表格，一页撑成两页，跨行的证据引用被拆开（2026-12-01 会话 65f79577：4 页关系图译成 8 页、连线全部丢失）。
 *
 * 做法：认出这种页之后不再流式重排——
 *   - 图形：每一次填充 / 描边（VectorPath）按原坐标写成一个 Word 图形（自定义几何），颜色、线宽、虚线、线端照原样；
 *   - 文字：先按位置分。落在方框里的字归这个方框，文本框就是方框的内框，按原样居中；方框外的（连线旁的职务、证据引用）
 *     按"接着说"连成段，每段一个文本框，从原位置向两侧空白处放宽（不越过别的方框、只占到与相邻标签之间空白的一半，居中的
 *     标签中线不远离原位置），对齐方式照原文（一行的标签看紧挨着的上下行和谁对齐），往下只长到下一个方框、标签为止。
 *     "接着说"：上下紧挨、折行处前后同色同字号同粗细，而且行尾 / 行首是句中标点（"现唯一股东、" + "法代、经理、董事"，
 *     "…第2941、2944" + "、2946、2949页"），或者上一行排满了（方框里排到内框宽的八成）；开头几个字相同的两行是并列的两条。
 *     其余各成一段：职务一段、证据引用一段；
 *   - 文字底色（紧贴一段字的填色矩形，PowerPoint 的突出显示）写成字符底纹，跟着字走，不当成方框；
 *   - 整页的图形和文本框是一个 Word 组合（pdf2word-diagram N），文本框叫 pdf2word-label N.K。组合里的文本框不随文字长高：
 *     译文放不下时由调用方缩小字号（AltaLex 的 docx_text_box_fonts 就是这么处理组合里的文本框的），不会压到旁边的连线和方框。
 *
 * 判据（都满足才算）：页上有矢量几何、几乎都记下来了（图案 / 渐变不多）；至少 3 个装着文字的方框；至少 3 条不在方框边上的
 * 连线，其中至少 2 条一端碰到方框；没有成段的正文（≥ 40 字、宽过半页的行不超过 2 行）；有框线的表格装不下多数文字。
 */

import type { ImageBox, PageModel, Span, VectorPath } from "./extract.js";
import type { Para, Run } from "./layout.js";

export interface Box { x0: number; y0: number; x1: number; y1: number }

/** 一个原位文本框（组合里的一员） */
export interface DiagramBox {
  x: number; y: number; w: number; h: number;
  paras: Para[];
  /** 竖直方向：方框里居中的文字随框居中；连线旁的标签从原位置往下排 */
  anchor: "t" | "ctr";
  /** pdf2word-label 页.号 */
  name: string;
  /** 给调用方的说明（JSON）：在方框里 / 连线旁、对齐方式、原行数 */
  descr: string;
}

export interface DiagramPlan {
  /** 页码（从 1 起） */
  page: number;
  width: number;
  height: number;
  /** 按绘制顺序的全部图形 */
  shapes: VectorPath[];
  boxes: DiagramBox[];
  /** 放进文本框的文字片段（其余的仍按正文处理：多页重复出现的页眉页脚） */
  used: Set<Span>;
  /** 页上的图片（徽标等）：按页面绝对坐标放在组合上面 */
  images: ImageBox[];
}

interface Line {
  spans: Span[];
  x0: number; x1: number; top: number; bottom: number; base: number;
  size: number;
  /** 主要样式（按字数）：颜色、字号、粗细 */
  style: string;
  node?: Node;
  chars: number;
}

interface Node extends Box { area: number; lines: Line[] }

const CJK = /[⺀-鿿豈-﫿＀-￯　-〿]/;
const ovX = (a: Box, b: Box) => Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0);
const ovY = (a: Box, b: Box) => Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0);
const chars = (s: string) => s.replace(/\s/g, "").length;

/** 路径各子路径（按端点和控制点连成的多边形）的面积之和：方框、圆接近外接框面积，细线、斜线很小 */
function pathArea(v: VectorPath): number {
  let total = 0, sub = 0, sx = 0, sy = 0, px = 0, py = 0, open = false;
  const close = () => { if (open) { sub += px * sy - sx * py; total += Math.abs(sub) / 2; } sub = 0; open = false; };
  for (const c of v.d) {
    if (c[0] === "M") { close(); sx = px = c[1]; sy = py = c[2]; open = true; }
    else if (c[0] === "L") { sub += px * c[2] - c[1] * py; px = c[1]; py = c[2]; }
    else if (c[0] === "C") {
      const pts: Array<[number, number]> = [[c[1], c[2]], [c[3], c[4]], [c[5], c[6]]];
      for (const [x, y] of pts) { sub += px * y - x * py; px = x; py = y; }
    } else if (c[0] === "Z") { sub += px * sy - sx * py; px = sx; py = sy; total += Math.abs(sub) / 2; sub = 0; open = false; }
  }
  close();
  return total;
}

/**
 * 文字底色：只填色、不描边的矩形紧贴着一段文字（左右各差不到 1.5 pt、不比字高出太多）——PowerPoint 的文字突出显示，
 * 一段字一块（"湖南省隆回县滩头镇付木村" "2" "组" "26" "号" 五块拼成一条灰底）。它是文字的属性：写成字符底纹，
 * 译文折行时底色跟着字走；不当成方框（当成方框会把一行地址拆成五个框）
 */
function highlightsOf(pg: PageModel, spans: Span[]): Map<VectorPath, Span[]> {
  const out = new Map<VectorPath, Span[]>();
  const cands = (pg.vectors ?? []).filter((v) => v.fill && !v.stroke && v.fillAlpha === undefined && v.x1 - v.x0 > 0.5
    && pathArea(v) >= 0.9 * (v.x1 - v.x0) * (v.y1 - v.y0));
  // 同色、上下边齐、左右相接的几块连成一条（一段字一块；pdf.js 可能把这几段字读成一个文字片段）
  const bands: VectorPath[][] = [];
  for (const v of [...cands].sort((a, b) => a.y0 - b.y0 || a.x0 - b.x0)) {
    const b = bands.find((g) => { const l = g[g.length - 1]; return l.fill === v.fill && Math.abs(l.y0 - v.y0) < 1 && Math.abs(l.y1 - v.y1) < 1 && Math.abs(v.x0 - l.x1) <= 1; });
    if (b) b.push(v); else bands.push([v]);
  }
  for (const band of bands) {
    const bx0 = band[0].x0, bx1 = band[band.length - 1].x1, by0 = Math.min(...band.map((v) => v.y0)), by1 = Math.max(...band.map((v) => v.y1));
    const inside = spans.filter((sp) => { const cx = (sp.x0 + sp.x1) / 2, cy = (sp.top + sp.bottom) / 2; return cx > bx0 && cx < bx1 && cy > by0 && cy < by1; });
    if (!inside.length) continue;
    const x0 = Math.min(...inside.map((sp) => sp.x0)), x1 = Math.max(...inside.map((sp) => sp.x1));
    const size = Math.max(...inside.map((sp) => sp.size));
    if (Math.abs(x0 - bx0) > 1.5 || Math.abs(x1 - bx1) > 1.5 || by1 - by0 > 1.7 * size) continue;
    for (const v of band) out.set(v, inside);
  }
  return out;
}

/** 方框：有面积的闭合图形（矩形、圆角矩形、圆），不是整页底色、不是文字底色 */
function nodesOf(pg: PageModel, skip: ReadonlySet<VectorPath>): Node[] {
  const pageArea = pg.width * pg.height;
  const out: Node[] = [];
  for (const v of pg.vectors ?? []) {
    if (skip.has(v)) continue;
    const w = v.x1 - v.x0, h = v.y1 - v.y0;
    if (w < 10 || h < 8 || w * h > 0.3 * pageArea) continue;
    if (pathArea(v) < 0.6 * w * h) continue;
    // 同一个方框先填色、再描边：记一次
    if (out.some((n) => Math.abs(n.x0 - v.x0) < 1.5 && Math.abs(n.x1 - v.x1) < 1.5 && Math.abs(n.y0 - v.y0) < 1.5 && Math.abs(n.y1 - v.y1) < 1.5)) continue;
    out.push({ x0: v.x0, y0: v.y0, x1: v.x1, y1: v.y1, area: w * h, lines: [] });
  }
  return out;
}

/** 连线：细长的路径（直线、斜线、折线，含画成细长多边形的斜线），不贴在方框的边上 */
function connectorsOf(pg: PageModel, nodes: Node[]): VectorPath[] {
  const pageArea = pg.width * pg.height;
  return (pg.vectors ?? []).filter((v) => {
    const w = v.x1 - v.x0, h = v.y1 - v.y0;
    if (Math.max(w, h) < 15 || w * h > 0.5 * pageArea) return false;
    const thin = Math.min(w, h) <= 4 || pathArea(v) < 0.35 * w * h;
    if (!thin) return false;
    // 方框的边框线（表格的格线）：横线贴着某个方框的上下边、竖线贴着左右边
    if (h <= 4) return !nodes.some((n) => (Math.abs(v.y0 - n.y0) < 2.5 || Math.abs(v.y1 - n.y1) < 2.5) && v.x0 >= n.x0 - 3 && v.x1 <= n.x1 + 3);
    if (w <= 4) return !nodes.some((n) => (Math.abs(v.x0 - n.x0) < 2.5 || Math.abs(v.x1 - n.x1) < 2.5) && v.y0 >= n.y0 - 3 && v.y1 <= n.y1 + 3);
    return true;
  });
}

/** 一条连线有没有一端碰到方框（斜线的两端是外接框的两个对角） */
function touchesNode(v: VectorPath, nodes: Node[]): boolean {
  const ends: Array<[number, number]> = [[v.x0, v.y0], [v.x1, v.y1], [v.x0, v.y1], [v.x1, v.y0]];
  return nodes.some((n) => ends.some(([x, y]) => x >= n.x0 - 6 && x <= n.x1 + 6 && y >= n.y0 - 6 && y <= n.y1 + 6));
}

/** 同一基线、彼此挨着的文字片段连成行；中间隔着方框边界的不连 */
function linesOf(spans: Span[], nodes: Node[]): Line[] {
  const nodeOf = (b: Box) => {
    const cx = (b.x0 + b.x1) / 2, cy = (b.y0 + b.y1) / 2;
    let best: Node | undefined;
    for (const n of nodes) {
      if (cx < n.x0 - 1 || cx > n.x1 + 1 || cy < n.y0 - 1 || cy > n.y1 + 1) continue;
      if (ovX(b, n) < 0.7 * (b.x1 - b.x0)) continue;
      if (!best || n.area < best.area) best = n;
    }
    return best;
  };
  const sorted = [...spans].sort((a, b) => a.baseline - b.baseline || a.x0 - b.x0);
  const out: Line[] = [];
  for (const sp of sorted) {
    const box = { x0: sp.x0, y0: sp.top, x1: sp.x1, y1: sp.bottom };
    const node = nodeOf(box);
    // 同一个方框里同一基线的字是一行（字距加宽的"酷    客"中间空着将近一个字）；方框外隔开一个字以上的是两个标签
    const l = out.find((o) => o.node === node && Math.abs(o.base - sp.baseline) <= 0.35 * Math.max(o.size, sp.size)
      && (node || sp.x0 - o.x1 <= 1.0 * Math.max(o.size, sp.size)) && sp.x0 >= o.x0 - 1);
    if (l) {
      l.spans.push(sp);
      l.x1 = Math.max(l.x1, sp.x1); l.top = Math.min(l.top, sp.top); l.bottom = Math.max(l.bottom, sp.bottom);
    } else out.push({ spans: [sp], x0: sp.x0, x1: sp.x1, top: sp.top, bottom: sp.bottom, base: sp.baseline, size: sp.size, style: "", node, chars: 0 });
  }
  for (const l of out) {
    const n = new Map<string, number>();
    let size = 0, sizeN = 0;
    for (const sp of l.spans) {
      const c = chars(sp.text);
      const k = `${sp.color}|${Math.round(sp.size * 2) / 2}|${sp.bold ? 1 : 0}`;
      n.set(k, (n.get(k) ?? 0) + c);
      if (c > sizeN) { sizeN = c; size = sp.size; }
    }
    l.style = [...n.entries()].sort((a, b) => b[1] - a[1])[0][0];
    l.size = size || l.spans[0].size;
    l.chars = l.spans.reduce((a, sp) => a + chars(sp.text), 0);
    l.node?.lines.push(l);
  }
  return out;
}

/** 一个文字片段的样式（颜色、字号、粗细）：判断折行处前后是不是同一句话 */
const spanStyle = (sp: Span) => `${sp.color}|${Math.round(sp.size * 2) / 2}|${sp.bold ? 1 : 0}`;
/** 行尾 / 行首是句中的标点（顿号、逗号、连接号、左括号…）：话没说完 */
const OPEN_END = /[、，,；;：:\-–—(（《“‘/]$/;
const OPEN_START = /^[、，,；;：:)）》”’.。\-–—/]/;
const lineText = (l: Line) => [...l.spans].sort((a, b) => a.x0 - b.x0).map((sp) => sp.text).join("").trim();
/** 两行上下紧挨（行距以内）、左右有重叠 */
const stacked = (p: Line, l: Line) => l.top - p.bottom <= 0.35 * Math.min(l.size, p.size) && l.top >= p.top + 0.5 * p.size
  && Math.min(l.x1, p.x1) - Math.max(l.x0, p.x0) > 0;

/**
 * 下一行接着上一行说（同一段）：上下紧挨，折行处前后样式相同（上一行最后一段与下一行第一段同色、同字号、同粗细），
 * 而且看得出话没说完——行尾、行首是句中标点，或上一行排满了（方框里：排到方框内框宽的八成以上；方框外：不比下一行短多少、
 * 至少六个字宽，且与下一行有一边对齐）而且两行主要样式相同。开头几个字相同的两行（"被告证据240…" "被告证据241…"）是并列的
 * 两条，不接
 */
function continues(p: Line, l: Line, inner?: number): boolean {
  if (!stacked(p, l)) return false;
  const tol = 0.5 * Math.min(p.size, l.size);
  // 方框外：折行的两行总有一边对齐（左端、中线或右端）；斜着错开的两行是两条连线旁各自的标签
  if (inner === undefined && Math.abs(p.x0 - l.x0) > tol && Math.abs(p.x1 - l.x1) > tol && Math.abs((p.x0 + p.x1) / 2 - (l.x0 + l.x1) / 2) > tol) return false;
  const last = [...p.spans].sort((a, b) => b.x1 - a.x1)[0], first = [...l.spans].sort((a, b) => a.x0 - b.x0)[0];
  if (spanStyle(last) !== spanStyle(first)) return false;
  const pt = lineText(p), lt = lineText(l);
  if (OPEN_END.test(pt) || OPEN_START.test(lt)) return true;
  if (p.style !== l.style) return false;
  const head = (t: string) => t.replace(/\s/g, "").slice(0, 3);
  if (head(pt).length === 3 && head(pt) === head(lt)) return false;
  const pw = p.x1 - p.x0;
  if (inner !== undefined) return pw >= 0.8 * inner;
  return pw >= 0.85 * Math.max(pw, l.x1 - l.x0) && pw >= 6 * p.size;
}

/**
 * 方框外的行按"接着说"连成段，每段一个文本框：职务、证据引用各占各的框，框的左右范围按各自原来的位置放宽，
 * 上下叠着的两个框互不挡（各自只往下面的空白长）
 */
function freeLabels(lines: Line[]): Line[][] {
  const chains: Line[][] = [];
  for (const l of [...lines].sort((a, b) => a.top - b.top || a.x0 - b.x0)) {
    const c = chains.find((ch) => continues(ch[ch.length - 1], l));
    if (c) c.push(l); else chains.push([l]);
  }
  return chains;
}

type Align = "left" | "center" | "right";

/** 几行的对齐方式：左端、中线、右端哪个最齐 */
function alignOf(ls: Line[]): Align | undefined {
  if (ls.length < 2) return undefined;
  const spread = (f: (l: Line) => number) => Math.max(...ls.map(f)) - Math.min(...ls.map(f));
  const tol = 0.5 * Math.min(...ls.map((l) => l.size));
  const left = spread((l) => l.x0), center = spread((l) => (l.x0 + l.x1) / 2), right = spread((l) => l.x1);
  const best = Math.min(left, center, right);
  if (best > Math.max(tol, 3)) return undefined;
  return best === left ? "left" : best === center ? "center" : "right";
}

/** 每一段（接着说的几行）写成一个段落；行间不加空格，除非两侧都是西文 */
function parasOf(chains: Line[][], align: Align, shade: ReadonlyMap<Span, string>): Para[] {
  const paras: Para[] = [];
  // 两段文字接在一起时要不要补空格：两侧都是西文（字母、数字、标点），且都没有自带空格
  const needSpace = (a: string, b: string) => !!a && !!b && !/\s$/.test(a) && !/^\s/.test(b) && !CJK.test(a.slice(-1)) && !CJK.test(b[0]);
  const add = (para: Para, sp: Span, text: string) => {
    const run: Run = { text, font: sp.font, size: sp.size, bold: sp.bold, italic: sp.italic, color: sp.color, tracking: 0,
      ...(sp.underline ? { underline: true } : {}), ...(sp.strike ? { strike: true } : {}), ...(shade.has(sp) || sp.bg ? { shade: shade.get(sp) ?? sp.bg } : {}) };
    const r = para.runs[para.runs.length - 1];
    // 中文字体里夹着的数字、标点（PowerPoint 把 "228" 单独设成西文字体）：与前一段同色、同字号时并进去，用前一段的字体。
    // 一段话少拆几个 run，回填译文时格式不乱
    const neutral = !/[\p{L}]/u.test(run.text);
    if (r && (r.font === run.font || neutral) && r.size === run.size && r.bold === run.bold && r.italic === run.italic && r.color === run.color
      && !!r.underline === !!run.underline && !!r.strike === !!run.strike && r.shade === run.shade) r.text += run.text;
    else para.runs.push(run);
  };
  for (const chain of chains) for (const [li, l] of chain.entries()) {
    let para = paras[paras.length - 1];
    if (li === 0 || !para) {
      para = { kind: "p", runs: [], align, indLeft: 0, indRight: 0, firstLine: 0, spaceBefore: 0, lineHeight: 1.2 * l.size, tabs: [], size: l.size, autoLine: true };
      paras.push(para);
    }
    const spans = [...l.spans].sort((a, b) => a.x0 - b.x0);
    spans.forEach((sp, i) => {
      let text = sp.text.replace(/\s+/g, " ");
      if (i === 0) text = text.trimStart();
      const sofar = para!.runs.map((r) => r.text).join("");
      // 同一行里隔开的两段（字距加宽的"慧  他"两侧都是中文，不加空格）；折行处同样只在两侧都是西文时补空格
      const gap = i === 0 || sp.x0 - spans[i - 1].x1 > 0.25 * sp.size;
      if (gap && needSpace(sofar, text)) text = " " + text;
      add(para!, sp, text);
    });
    para.size = Math.max(para.size, l.size);
  }
  for (const p of paras) {
    const r = p.runs[p.runs.length - 1];
    if (r) r.text = r.text.replace(/\s+$/, "");
  }
  return paras.filter((p) => p.runs.some((r) => r.text.trim()));
}

export interface DiagramOpts {
  /** 有框线的表格（layout 的 detectTables / detectRuledTables）：表格装得下多数文字的页不是关系图 */
  tables?: Box[];
  /** 多页重复出现的页眉页脚行（按 layout 的判断）：不放进文本框，照正文的页眉页脚处理 */
  furniture?: (s: Span) => boolean;
}

/** 认出关系图页并安排图形与原位文本框；不是这种页时返回 null */
export function planDiagram(pg: PageModel, opts: DiagramOpts = {}): DiagramPlan | null {
  const vectors = pg.vectors ?? [];
  if (pg.scan || vectors.length < 8 || (pg.masks?.length ?? 0) > 0) return null;
  if ((pg.vectorsLost ?? 0) > 0.1 * vectors.length) return null;
  const real = pg.spans.filter((s) => s.text.trim() && !s.img && !(opts.furniture?.(s)));
  if (real.length < 6) return null;

  const highlights = highlightsOf(pg, real);
  const shade = new Map<Span, string>();
  for (const [v, sps] of highlights) for (const sp of sps) shade.set(sp, v.fill!);
  const nodes = nodesOf(pg, new Set(highlights.keys()));
  const lines = linesOf(real, nodes);
  const textNodes = nodes.filter((n) => n.lines.length);
  if (textNodes.length < 3) return null;
  const connectors = connectorsOf(pg, nodes);
  if (connectors.length < 3 || connectors.filter((v) => touchesNode(v, nodes)).length < 2) return null;
  // 成段的正文：长行、宽过半页
  const total = lines.reduce((a, l) => a + l.chars, 0);
  const prose = lines.filter((l) => !l.node && l.chars >= 40 && l.x1 - l.x0 >= 0.5 * pg.width);
  if (prose.length > 2 || prose.reduce((a, l) => a + l.chars, 0) > 0.25 * total) return null;
  // 有框线的表格装着多数文字：是表格页
  const tables = opts.tables ?? [];
  const inTable = lines.filter((l) => tables.some((t) => (l.x0 + l.x1) / 2 >= t.x0 && (l.x0 + l.x1) / 2 <= t.x1 && (l.top + l.bottom) / 2 >= t.y0 && (l.top + l.bottom) / 2 <= t.y1));
  if (inTable.reduce((a, l) => a + l.chars, 0) > 0.4 * total) return null;

  // ---------- 文本框 ----------
  type Label = { ls: Line[]; chains: Line[][]; node?: Node; box: Box; align: Align; anchor: "t" | "ctr" };
  const labels: Label[] = [];
  for (const n of textNodes) {
    const ls = [...n.lines].sort((a, b) => a.top - b.top || a.x0 - b.x0);
    const tb = { x0: Math.min(...ls.map((l) => l.x0)), y0: Math.min(...ls.map((l) => l.top)), x1: Math.max(...ls.map((l) => l.x1)), y1: Math.max(...ls.map((l) => l.bottom)) };
    const nw = n.x1 - n.x0, nh = n.y1 - n.y0;
    const centered = Math.abs((tb.x0 + tb.x1) / 2 - (n.x0 + n.x1) / 2) <= Math.max(3, 0.12 * nw);
    const align: Align = centered ? "center" : alignOf(ls) ?? "left";
    const insX = Math.min(2.5, 0.1 * nw), insY = Math.min(1, 0.1 * nh);
    const inner = { x0: Math.min(n.x0 + insX, tb.x0), x1: Math.max(n.x1 - insX, tb.x1), y0: Math.min(n.y0 + insY, tb.y0), y1: Math.max(n.y1 - insY, tb.y1) };
    const midY = Math.abs((tb.y0 + tb.y1) / 2 - (n.y0 + n.y1) / 2) <= Math.max(2, 0.2 * nh);
    const box = midY ? inner : { ...inner, y0: tb.y0 - 0.5 };
    // 不居中的：从原文的左端 / 右端起排
    if (align === "left") box.x0 = Math.max(inner.x0, tb.x0 - 0.5);
    if (align === "right") box.x1 = Math.min(inner.x1, tb.x1 + 0.5);
    const chains: Line[][] = [];
    for (const l of ls) { const c = chains[chains.length - 1]; if (c && continues(c[c.length - 1], l, inner.x1 - inner.x0)) c.push(l); else chains.push([l]); }
    labels.push({ ls, chains, node: n, box, align, anchor: midY ? "ctr" : "t" });
  }
  const freeLines = lines.filter((l) => !l.node);
  const groups = freeLabels(freeLines);
  const own = groups.map((ls) => ({ x0: Math.min(...ls.map((l) => l.x0)), y0: Math.min(...ls.map((l) => l.top)), x1: Math.max(...ls.map((l) => l.x1)), y1: Math.max(...ls.map((l) => l.bottom)) }));
  const nodeObstacles = nodes.map((n) => ({ x0: n.x0 - 2, y0: n.y0 - 2, x1: n.x1 + 2, y1: n.y1 + 2 }));
  const EDGE = 4;
  groups.forEach((ls, gi) => {
    const b = own[gi];
    const size = Math.max(...ls.map((l) => l.size));
    const w = b.x1 - b.x0, cx = (b.x0 + b.x1) / 2;
    // 左右的空白：到方框为止；到相邻标签为止只占一半。挡在哪一侧按障碍物的中线在标签中线的哪一边算；
    // 已经挨着、叠着的（证据引用的末尾顶到方框边上）这一侧不再放宽
    let L = b.x0 - EDGE, R = pg.width - EDGE - b.x1;
    // 上下只是字框擦边（上一行的降部碰到下一行的升部）不算挡着
    const limit = (o: Box, half: boolean) => {
      if (ovY(o, b) <= 0.25 * Math.min(o.y1 - o.y0, b.y1 - b.y0)) return;
      if ((o.x0 + o.x1) / 2 >= cx) { const room = o.x0 - b.x1; R = Math.min(R, room > 0 ? (half ? room / 2 : room) : 0); }
      else { const room = b.x0 - o.x1; L = Math.min(L, room > 0 ? (half ? room / 2 : room) : 0); }
    };
    for (const o of nodeObstacles) limit(o, false);
    own.forEach((o, k) => { if (k !== gi) limit(o, true); });
    L = Math.max(0, L); R = Math.max(0, R);
    const cap = Math.max(w, 4 * size);
    let align: Align = alignOf(ls) ?? "center";
    if (ls.length < 2) {
      // 一行：先看紧挨在上下的别的标签（"年报邮箱均为" 下面一行是邮箱）和谁对齐；
      // 都没有时两侧都宽就居中，否则向宽的一侧排（靠着方框的标签贴着方框那一侧对齐）
      const l0 = ls[0];
      const near = freeLines.filter((o) => o !== l0 && Math.min(o.x1, l0.x1) - Math.max(o.x0, l0.x0) > 0
        && Math.max(o.top - l0.bottom, l0.top - o.bottom) <= 0.6 * Math.min(o.size, l0.size));
      const tol = Math.max(2, 0.4 * l0.size);
      const by = near.length ? alignOf([l0, ...near.slice(0, 1)]) : undefined;
      const lo = Math.min(L, cap), hi = Math.min(R, cap);
      align = by && (by !== "center" || Math.abs((near[0].x0 + near[0].x1) / 2 - cx) <= tol) ? by
        : Math.min(lo, hi) >= 0.5 * Math.max(lo, hi) ? "center" : hi > lo ? "left" : "right";
    }
    let l = align === "left" ? Math.min(L, 0.5) : Math.min(L, cap), r = align === "right" ? Math.min(R, 0.5) : Math.min(R, cap);
    // 居中的标签两侧放宽得差不多：一侧挨着方框时另一侧多放一点，但中线不远离原位置（不超过原宽的 1/8 加半个字）
    if (align === "center") {
      const skew = 0.25 * w + size;
      if (r > l + skew) r = l + skew;
      if (l > r + skew) l = r + skew;
    }
    const box: Box = { x0: b.x0 - l, x1: b.x1 + r, y0: b.y0 - 0.5, y1: b.y1 };
    // 下方的空白：给折行留一点地方（不越过下面的方框、标签）
    let below = Math.min(0.6 * (b.y1 - b.y0), 2 * size);
    for (const o of [...nodeObstacles, ...own.filter((_, k) => k !== gi)]) {
      // 下面的方框、标签（字框可能与本标签擦边：按中线算在不在下面）
      if (ovX(o, box) <= 0 || (o.y0 + o.y1) / 2 <= b.y1) continue;
      below = Math.min(below, Math.max(0, o.y0 - b.y1 - 1));
    }
    box.y1 = Math.min(pg.height - 1, b.y1 + below + 0.5);
    labels.push({ ls, chains: [ls], box, align, anchor: "t" });
  });

  // 阅读顺序：从上到下、从左到右
  labels.sort((a, b) => a.box.y0 - b.box.y0 || a.box.x0 - b.box.x0);
  const boxes: DiagramBox[] = [];
  const used = new Set<Span>();
  for (const lb of labels) {
    const paras = parasOf(lb.chains, lb.align, shade);
    if (!paras.length) continue;
    for (const l of lb.ls) for (const sp of l.spans) used.add(sp);
    const k = boxes.length + 1;
    const w0 = Math.max(...lb.ls.map((l) => l.x1 - l.x0));
    // Word 的字宽与 PDF 略有出入：框至少比原文最宽的一行宽一点，原文在 Word 里不会多折一行
    const minW = w0 + 0.6 * Math.max(...lb.ls.map((l) => l.size));
    let { x0, x1 } = lb.box;
    if (x1 - x0 < minW) {
      const extra = minW - (x1 - x0);
      if (lb.align === "left") x1 += extra; else if (lb.align === "right") x0 -= extra; else { x0 -= extra / 2; x1 += extra / 2; }
    }
    const descr = JSON.stringify({ diagram: true, in: lb.node ? "node" : "free", align: lb.align, lines: lb.ls.length });
    boxes.push({ x: x0, y: lb.box.y0, w: x1 - x0, h: Math.max(1, lb.box.y1 - lb.box.y0), paras, anchor: lb.anchor, name: `pdf2word-label ${pg.index + 1}.${k}`, descr });
  }
  if (boxes.length < 3) return null;
  // 文字底色写成了字符底纹（随字走），不再画成图形
  const shapes = vectors.filter((v) => !(highlights.has(v) && highlights.get(v)!.every((sp) => used.has(sp)))
    && v.x1 >= -1 && v.x0 <= pg.width + 1 && v.y1 >= -1 && v.y0 <= pg.height + 1);
  return { page: pg.index + 1, width: pg.width, height: pg.height, shapes, boxes, used, images: [...pg.images] };
}
