/**
 * 扫描页的位图层。
 *
 * 一类扫描件（WIPO 的 PCT 公布文本是典型）不是"扫描图 + 压在上面的识别文字"，而是把识别出来的字从图里抹掉、改用字体文字
 * 画在原处：整页位图里只剩没被识别成文字的东西——附图、条码、徽标、表格线、个别漏认的字——文字画在上面。
 * 两层互补，合起来才是完整的一页。把整页位图垫在文字下面只在逐页保留的版面里成立；可编辑排版下文字重排、
 * 翻译后长度变化，图里的东西就不在原来的字旁边了。
 *
 * 这里把位图层拆开：按连通块找出墨迹，细长的线和噪点不要，其余的按相邻关系聚成"块"，每块从位图上裁成一张图。
 * 排版时大的块（附图、条码）当作普通图片，落在文字行里的小块（漏认的字）作为行内图片插回那一行。
 *
 * 没有文字层的整页扫描图也在这里看一眼：墨迹成行（很多行、每行很多字）的是没做过文字识别的文字页，
 * 其余的是图。调用方据此区分"附图页可以按图片保留"和"这页的文字还没被读出来"。
 */
import { encodePng, encodePngBits } from "./extract.js";

export interface ScanPiece {
  x0: number; y0: number; x1: number; y1: number;
  /** graphic：含比一个字大的连通块（附图、条码、表格线框）；glyphs：只有字形大小的墨迹（没被识别成文字的字） */
  kind: "graphic" | "glyphs";
  /** 字形大小的连通块个数 */
  glyphs: number;
  /**
   * 落在一行文字里的漏认字（左右紧挨着同一行的文字）：那一行的基线与字号。这样的块按整行的高度裁（上到字顶、下到基线），
   * 作为行内图片插回去时字的高低位置不变（连字符仍在半高处，而不是落到基线上）
   */
  line?: { baseline: number; size: number };
  png: Buffer; pxW: number; pxH: number;
}

/**
 * 线框里的一条直线（页面坐标，pt）：横线从左端 (x0, y0) 到右端 (x1, y1)，竖线从上端 (x0, y0) 到下端 (x1, y1)。
 * 扫描略有倾斜时两端不在同一高度 / 同一横坐标，中间按直线取值（ruleYAt / ruleXAt）
 */
export interface FormRule { x0: number; y0: number; x1: number; y1: number }
/** 横线在 x 处的纵坐标 */
export const ruleYAt = (r: FormRule, x: number): number => (r.x1 === r.x0 ? r.y0 : r.y0 + ((r.y1 - r.y0) * (x - r.x0)) / (r.x1 - r.x0));
/** 竖线在 y 处的横坐标 */
export const ruleXAt = (r: FormRule, y: number): number => (r.y1 === r.y0 ? r.x0 : r.x0 + ((r.x1 - r.x0) * (y - r.y0)) / (r.y1 - r.y0));
/**
 * 文字层两段数字之间、只在扫描图里的小数点（"12" ▪ "5"）：放回文字层的哪一处。text 是传给 splitScan 的 texts 的下标，
 * at 是那段文字里的位置，replace：那里原有的空格换成 "."（文字层把点的位置当成了词间空格），否则在 at 处插入 "."；
 * x1：点的右端（点接在一段文字后面时，那段文字延长到这里）
 */
export interface ScanPoint { text: number; at: number; replace: boolean; x1: number }

export interface ScanSplit {
  pieces: ScanPiece[];
  /** 细长的线（表格线、分隔线）：不保留，只记位置 */
  rules: Array<{ x0: number; y0: number; x1: number; y1: number }>;
  /** 字框下有墨迹的文字片段所占比例：接近 0 是"字已从图里抹掉"，接近 1 是"图里还有字、文字是叠上去的一层" */
  inkUnderText: number;
  /** 成行的字形：长度 ≥ 150 pt、至少 12 个字形连通块的行数（横、竖都算）。文字页有十几行以上，图上的标注没有这么长的行 */
  textLines: number;
  /** 附图区域以外短一些的成行字形：至少 6 个字形、长 40 pt 以上的行数（签署页、附表里一行行的名称、“for and on behalf of”） */
  wordLines: number;
  /** 附图区域（含图形块、框里没有两行以上成行文字的区域：表格、文本框不算）的外接框合计占位图面积的比例 */
  figureArea: number;
  /** 墨迹占页面的比例 */
  ink: number;
  /** 字形大小的连通块数、比字大的连通块（线框、箭头、曲线）数，以及后者的外接框合计占位图面积的比例 */
  glyphCount: number;
  graphicCount: number;
  graphicArea: number;
  /**
   * 表单页（一个线框占了大半页、文字大半在框里：国际检索报告）才有。表单页的位图整页垫在文本框下面，格里没被识别成文字的词
   * （"カテゴリー*""パテントファミリー""データベー"）留在图里，既不是文字、也没人读它，翻译后仍是原文（WO2017038541A1 的
   * 检索报告，2026-11-27）。这里把它们从位图上取出来：pieces 是每个词裁成的小图（落在一行文字里的带上那一行的基线与字号），
   * background 是抹掉这些词之后的整页位图（PNG，与原图同样大小）。调用方把词作为行内小图片放回原位，由它识别成文字。
   */
  formWords?: { pieces: ScanPiece[]; background: Buffer };
  /**
   * 表单页线框里的竖线（页面坐标，pt）：格与格的分界。调用方按它把一行文字分到各个格里：同一格里拉得很开的词仍是一句话
   * （OCR 文字层把 "(Mitsubishi   Heavy   Industries" 排得很开），不同格的字各自成框（2026-11-29 WO2017038541A1 检索报告）
   */
  formRules?: FormRule[];
  /**
   * 表单页线框里的横线（页面坐标，pt）：格的上下分界。调用方找"成列"的证据（上下几行的空隙对齐）时只在同一格里找：跨过横线拿
   * 下一格的字作证据，日期 "27 September 2016" 被下一格 "Japan Patent Office" 的词距切成两个框（2026-11-29 WO2017038541A1）
   */
  formHRules?: FormRule[];
  /** 表单页留在格线图里的字形块（复选框、类别栏的 "A"、没能取出的符号）：文字框不能并过、伸过它们 */
  formMarks?: Array<{ x0: number; y0: number; x1: number; y1: number }>;
  /**
   * 表单页上文字层两段数字之间、只在图里的小数点（见 ScanPoint）：调用方把 "." 写回文字层，点已从 formWords 的 background
   * 上抹掉。原来小点只接到取出来的词上，两边都是文字层的字时它留在格线图里，文字换了位置后它留在原处，导出的数是 "12 5"
   * （2026-11-29 复核）
   */
  formPoints?: ScanPoint[];
  /**
   * 没有文字层、看得出是文字的页（splitScan 的 opts.blocks）：文字按栏、按段分成的块，每块从位图上裁成一张图，留给调用方识别；
   * background 是抹掉这些字之后的整页位图（PNG，与原图同样大小）：附图、条码、表格线和附图框里的标注留着。
   * 块放进原位置的文本框，识别、翻译后文字落回原来的地方，图留在底图上（US20040163766A1，2026-11-27）
   */
  textBlocks?: {
    blocks: ScanTextBlock[]; background: Buffer;
    /**
     * 1.4.16：附图的范围（页面坐标，pt）：框里的字是附图的标注，留在底图上；form：这页按表单分块。调用方只在附图范围里翻译底图上的字：
     * 附图以外留在底图上的字（白底黑框里的反白字、碰着框线没拆下来的字母、手写）不是标注，不能当图里的字重画
     */
    figures?: Box[]; form?: boolean;
  };
  /**
   * 页上有文字层，但它不是图里那些字的识别层：文字层的字下面没有墨迹（页码、页眉、批注是另外加的），图里却还有成行的字。
   * 这样的页按没有文字层的扫描页拆块（textBlocks），文字层的字另外照原样保留（研发测试包 10 号同类：只有页码可以选中、
   * 正文全在扫描图里的页，原先当成"文字画在扫描图上"，整页图被丢掉、正文裁成小图，没有一个字能翻译，2026-11-30）
   */
  separateText?: boolean;
}

/** 没有文字层的文字页上的一块文字（见 ScanSplit.textBlocks），页面坐标（pt，y 向下） */
export interface ScanTextBlock {
  x0: number; y0: number; x1: number; y1: number;
  /** 行数、行距（相邻两行中线的距离）与估计的字号（pt） */
  lines: number; pitch: number; size: number;
  /** 三行以上、除末行外各行右端都对齐：两端对齐；各行都居于版心（或本栏）正中、两边留白的：居中。表格的格里按格看 */
  align: "left" | "both" | "center";
  /**
   * 表格的格里的块（1.4.5）：放译文的框的左右边（pt），比块宽、不出格；没有时框就是块的范围。框里的原图仍在 x0–x1
   */
  frame?: { x0: number; x1: number };
  /** 笔画比本页正文粗出一截（竖笔的平均粗细，按字号折算后与按绝对粗细都粗出两成五以上）：粗体 */
  bold?: boolean;
  /**
   * 块里的下划线（在底图上已与字一起抹掉）："all" 各行都划了线；[from, to] 只有首行的一段划了线（条款开头的小标题），
   * 按首行行宽的比例给起止；"part" 别处零星的几段。调用方把译文相应的部分划上线
   */
  underline?: "all" | "part" | [number, number];
  /**
   * 版面位置，给调用方接续跨栏、跨页的段落用：col 是左栏、右栏或通栏（没有分栏的页、跨栏的块都是 X），band 是第几段版面
   * （横贯全页的大段空白、通栏的块把页面分成上下几段，从 0 起），furniture 是页眉页脚（页顶、页底只有单行块的那一段：
   * 公开号、日期、页码），不属于正文的段落流
   */
  col: "L" | "R" | "X";
  band: number;
  furniture?: boolean;
  /**
   * 表单页（1.4.13；1.4.14 起分两种）："label" 碰着手写、签名的印刷标签（标签的几个字母与压在上面的笔画连成一团，从底图上
   * 分不开），框只含标签印刷的行，块图是框里全部的墨迹：调用方把框里底图的墨迹去掉（线条留下），译文写在原处；"hand" 顺着
   * 行补全了的手写，块图是框里全部的墨迹（不带印刷块的字、标签框里的墨迹）：调用方保留块图，读得出的词另注
   */
  touched?: "label" | "hand";
  png: Buffer; pxW: number; pxH: number;
}

interface Gray { data: Uint8Array | Uint8ClampedArray; w: number; h: number }
interface Box { x0: number; y0: number; x1: number; y1: number }
interface TextBox extends Box { text: string; baseline: number; size: number }

/** 连通块上限：超过的是照片、灰度底纹这类不是黑白线条的图，不拆 */
const MAX_COMPONENTS = 6000;
/**
 * 没有文字层的页：字都在图里，一页双栏正文就有七八千个连通块（每个字一块）。墨迹不到三成、又有这么多块的仍是黑白文字，
 * 照片和底纹在墨迹那一关已经出局
 */
const MAX_BARE_COMPONENTS = 60000;
/** 块的上限：再多就不是"图里剩下的几样东西"了 */
const MAX_PIECES = 400;

/**
 * 拆开一张铺满页面的灰度位图。gray：每像素 1 字节（< 128 为墨迹），行从上到下；box：位图在页面上的位置（pt，y 向下）。
 * texts：页面上的文字片段。返回 null：不是黑白线条图，或文字与墨迹的关系说不清（一部分字下有墨迹、一部分没有）。
 */
export function splitScan(gray: Gray, box: Box, texts: TextBox[], opts: { blocks?: boolean; color?: { data: Uint8Array | Uint8ClampedArray; ch: 1 | 3 | 4 }; faint?: { otsu: number; cut: number } } = {}): ScanSplit | null {
  const { w, h, data } = gray;
  const bw = box.x1 - box.x0, bh = box.y1 - box.y0;
  if (w < 200 || h < 200 || bw <= 0 || bh <= 0) return null;
  // 没有文字层：图里的字就是全部的字
  const bare = !texts.some((t) => t.text.trim());
  // 文字层只有零星几个字（页码、页眉）：图里可能是一整页正文，连通块按没有文字层的页放宽
  const sparse = !bare && texts.reduce((n, t) => n + t.text.replace(/\s/g, "").length, 0) < 40;
  const maxComponents = bare || sparse ? MAX_BARE_COMPONENTS : MAX_COMPONENTS;
  // 网格：约每 pt 2 格（300 dpi 的图每格 2 × 2 像素）。格内有一个墨迹像素就算有墨迹
  const f = Math.max(1, Math.round(w / bw / 2));
  const gw = Math.ceil(w / f), gh = Math.ceil(h / f);
  const ux = bw / gw, uy = bh / gh;
  const grid = new Uint8Array(gw * gh);
  let dark = 0;
  for (let y = 0; y < h; y++) {
    const row = y * w, gr = Math.floor(y / f) * gw;
    for (let x = 0; x < w; x++) if (data[row + x] < 128 && !grid[gr + ((x / f) | 0)]) { grid[gr + ((x / f) | 0)] = 1; dark++; }
  }
  const ink = dark / (gw * gh);
  // 墨迹超过三成：反相的图、照片、底色，不是白底上的线条
  if (ink > 0.3) return null;

  // 连通块（8 邻接）
  interface Comp { c0: number; r0: number; c1: number; r1: number; n: number }
  const comps: Comp[] = [];
  const stack = new Int32Array(dark + 1);
  // 每格属于哪个连通块（编号从 1 起）：表单页要把格里的词从位图上抹掉时，按块抹，不碰挨着的格线
  const label = new Uint16Array(gw * gh);
  for (let start = 0; start < grid.length && comps.length <= maxComponents; start++) {
    if (grid[start] !== 1) continue;
    let top = 0;
    const id = comps.length + 1;
    stack[top++] = start;
    grid[start] = 2;
    label[start] = id;
    const cp: Comp = { c0: gw, r0: gh, c1: -1, r1: -1, n: 0 };
    while (top) {
      const at = stack[--top], r = (at / gw) | 0, c = at - r * gw;
      cp.n++;
      if (c < cp.c0) cp.c0 = c;
      if (c > cp.c1) cp.c1 = c;
      if (r < cp.r0) cp.r0 = r;
      if (r > cp.r1) cp.r1 = r;
      for (let dr = -1; dr <= 1; dr++) {
        const rr = r + dr;
        if (rr < 0 || rr >= gh) continue;
        for (let dc = -1; dc <= 1; dc++) {
          const cc = c + dc;
          if (cc < 0 || cc >= gw) continue;
          const k = rr * gw + cc;
          if (grid[k] === 1) { grid[k] = 2; label[k] = id; stack[top++] = k; }
        }
      }
    }
    comps.push(cp);
  }
  if (comps.length > maxComponents) return null;

  // 连通块 → 页面坐标，分类
  type Kind = "glyph" | "graphic";
  const items: Array<Box & { kind: Kind; n: number; id: number }> = [];
  const rules: Box[] = [];
  // 很小的点（句点、小数点、逗号的点）：本身不成块，表单页取词时接到紧挨着的词上（"2006.01" 的 "."）
  const specks: Array<Box & { id: number }> = [];
  for (let ci = 0; ci < comps.length; ci++) {
    const cp = comps[ci];
    const b = { x0: box.x0 + cp.c0 * ux, y0: box.y0 + cp.r0 * uy, x1: box.x0 + (cp.c1 + 1) * ux, y1: box.y0 + (cp.r1 + 1) * uy };
    const cw = b.x1 - b.x0, ch = b.y1 - b.y0;
    if (cw < 1.3 && ch < 1.3) { if (cp.n >= 2) specks.push({ ...b, id: ci + 1 }); continue; } // 噪点
    // 细长的线：粗细不到 2.5 pt，或不到长度的 1.2%（扫描略歪的长线会跨几行像素）
    const thin = Math.max(2.5, 0.012 * Math.max(cw, ch));
    if ((ch <= thin && cw >= 30) || (cw <= thin && ch >= 30)) { rules.push(b); continue; }
    items.push({ ...b, kind: cw > 30 || ch > 30 ? "graphic" : "glyph", n: cp.n, id: ci + 1 });
  }

  // 文字与墨迹的关系：字框下有墨迹的片段占多少
  const glyphs = items.filter((it) => it.kind === "glyph");
  const inText = (it: Box) => {
    const cx = (it.x0 + it.x1) / 2, cy = (it.y0 + it.y1) / 2;
    return texts.some((t) => cx >= t.x0 && cx <= t.x1 && cy >= t.y0 && cy <= t.y1);
  };
  const real = texts.filter((t) => t.text.trim());
  let withInk = 0;
  for (const t of real) if (glyphs.some((g) => { const cx = (g.x0 + g.x1) / 2, cy = (g.y0 + g.y1) / 2; return cx >= t.x0 && cx <= t.x1 && cy >= t.y0 && cy <= t.y1; })) withInk++;
  const inkUnderText = real.length ? withInk / real.length : 0;
  if (real.length >= 10 && inkUnderText > 0.2 && inkUnderText < 0.6) return null;
  // 图里还有字、文字是叠上去的一层：字框下的墨迹就是那些字，不重复保留
  const duplicated = inkUnderText >= 0.6;
  const kept = duplicated ? items.filter((it) => !(it.kind === "glyph" && inText(it))) : items;

  // 成行的字形：把横向（竖向）相邻的字形连成行，数足够长的行
  const textLines = countLines(kept.filter((it) => it.kind === "glyph"));
  const wordBoxes = lineBoxes(kept.filter((it) => it.kind === "glyph"), 6, 40);
  // 文字层与图里的字各是各的：文字层的字下面几乎没有墨迹，图里没被文字层盖住的字形还排成至少三行（见 ScanSplit.separateText）
  const separate = sparse && inkUnderText < 0.2 && countLines(kept.filter((it) => it.kind === "glyph" && !inText(it))) >= 3;

  // 聚成块：外接框相距不远的并在一起（一行字、相邻的几行、图和它旁边的标注）
  const parent = kept.map((_, i) => i);
  const find = (i: number): number => { while (parent[i] !== i) { parent[i] = parent[parent[i]]; i = parent[i]; } return i; };
  const GX = 4.5, GY = 2.6;
  const order = kept.map((_, i) => i).sort((a, b) => kept[a].x0 - kept[b].x0);
  for (let a = 0; a < order.length; a++) {
    const p = kept[order[a]];
    // 图形的外接框里可能包着别的块（线框里的字），不能按 x 提前截断；字形只和右边不远的比
    for (let b = a + 1; b < order.length; b++) {
      const q = kept[order[b]];
      if (p.kind === "glyph" && q.x0 - p.x1 > GX) break;
      const gx = Math.max(0, Math.max(p.x0, q.x0) - Math.min(p.x1, q.x1)), gy = Math.max(0, Math.max(p.y0, q.y0) - Math.min(p.y1, q.y1));
      if (gx <= GX && gy <= GY) { const ra = find(order[a]), rb = find(order[b]); if (ra !== rb) parent[ra] = rb; }
    }
  }
  const groups = new Map<number, number[]>();
  for (let i = 0; i < kept.length; i++) { const r = find(i); (groups.get(r) ?? groups.set(r, []).get(r)!).push(i); }
  // 外接框互相包含、交叠的块再并一次（图的外框把里面的标注块整个包住）
  let boxes = [...groups.values()].map((ids) => {
    const m = ids.map((i) => kept[i]);
    return {
      x0: Math.min(...m.map((o) => o.x0)), y0: Math.min(...m.map((o) => o.y0)), x1: Math.max(...m.map((o) => o.x1)), y1: Math.max(...m.map((o) => o.y1)),
      graphic: m.some((o) => o.kind === "graphic"), glyphs: m.filter((o) => o.kind === "glyph").length, n: m.reduce((s, o) => s + o.n, 0),
    };
  });
  for (let merged = true; merged;) {
    merged = false;
    outer: for (let i = 0; i < boxes.length; i++) {
      for (let j = 0; j < boxes.length; j++) {
        if (i === j) continue;
        const a = boxes[i], b = boxes[j];
        if (!a.graphic) continue;
        const ix = Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0), iy = Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0);
        if (ix <= 0 || iy <= 0) continue;
        // 只并"大半落在图的外接框里"的块：擦过一个角的不算
        if (ix * iy < 0.5 * (b.x1 - b.x0) * (b.y1 - b.y0)) continue;
        boxes[i] = { x0: Math.min(a.x0, b.x0), y0: Math.min(a.y0, b.y0), x1: Math.max(a.x1, b.x1), y1: Math.max(a.y1, b.y1), graphic: true, glyphs: a.glyphs + b.glyphs, n: a.n + b.n };
        boxes.splice(j, 1);
        merged = true;
        break outer;
      }
    }
  }
  // 只有两三格墨迹的碎屑不要
  boxes = boxes.filter((b) => b.n >= 6 || b.graphic);
  // 附图、条码、线框所在的区域（框里的标注随图留在底图上）
  const graphicBoxes: Box[] = boxes.filter((b) => b.graphic);
  // 没有文字层的页不拿块拼版面（整页图保留，或按 textBlocks 分块）：只裁图形块，块再多也照样分得出附图页和文字页
  if (bare || separate) boxes = graphicBoxes.length > MAX_PIECES ? [] : boxes.filter((b) => b.graphic);
  else if (boxes.length > MAX_PIECES) return null;

  /** 落在文字行里的漏认字：与它同一行、左右紧挨着的文字片段的基线与字号；压在文字上的（重影）返回 null */
  const lineOf = (b: Box): ScanPiece["line"] | null => {
    const cy = (b.y0 + b.y1) / 2, bw2 = b.x1 - b.x0, bh2 = b.y1 - b.y0;
    let line: ScanPiece["line"];
    let best = Infinity;
    for (const t of real) {
      const th = t.y1 - t.y0;
      if (cy < t.y0 - 0.15 * th || cy > t.y1 + 0.15 * th || bh2 > 1.8 * th || bw2 > 14 * t.size) continue;
      const gap = Math.max(t.x0 - b.x1, b.x0 - t.x1);
      // 压在文字上的（重影、同一个字画了两遍）不算漏认
      if (gap < 0 && Math.min(t.x1, b.x1) - Math.max(t.x0, b.x0) > 0.5 * Math.min(bw2, t.x1 - t.x0)) return null;
      if (gap <= 2.5 * t.size && gap < best) { best = gap; line = { baseline: t.baseline, size: t.size }; }
    }
    return line;
  };
  /** 空心、近似方形的连通块（复选框 "□"、只剩两条边的复选框）：外接框中间一半的范围里没有它的墨迹 */
  const hollowBox = (o: { x0: number; y0: number; x1: number; y1: number; id: number }): boolean => {
    const ww = o.x1 - o.x0, hh2 = o.y1 - o.y0;
    if (ww < 0.75 * hh2 || ww > 1.33 * hh2) return false;
    const c0 = Math.floor((o.x0 + 0.25 * ww - box.x0) / ux), c1 = Math.ceil((o.x1 - 0.25 * ww - box.x0) / ux);
    const r0 = Math.floor((o.y0 + 0.25 * hh2 - box.y0) / uy), r1 = Math.ceil((o.y1 - 0.25 * hh2 - box.y0) / uy);
    for (let r = Math.max(0, r0); r < Math.min(gh, r1); r++) for (let c = Math.max(0, c0); c < Math.min(gw, c1); c++) if (label[r * gw + c] === o.id) return false;
    return true;
  };
  /** 同一行里离这块最近的文字片段：那一行的基线、字号和相距多远；压在文字上的（重影）、同一行没有文字的返回 null */
  const nearText = (b: Box): { line: NonNullable<ScanPiece["line"]>; gap: number } | null => {
    const cy = (b.y0 + b.y1) / 2, bw2 = b.x1 - b.x0, bh2 = b.y1 - b.y0;
    let best: { line: NonNullable<ScanPiece["line"]>; gap: number } | null = null;
    for (const t of real) {
      const th = t.y1 - t.y0;
      if (cy < t.y0 - 0.15 * th || cy > t.y1 + 0.15 * th || bh2 > 1.8 * th || bw2 > 14 * t.size) continue;
      const gap = Math.max(t.x0 - b.x1, b.x0 - t.x1);
      if (gap < 0 && Math.min(t.x1, b.x1) - Math.max(t.x0, b.x0) > 0.5 * Math.min(bw2, t.x1 - t.x0)) return null;
      if (!best || gap < best.gap) best = { line: { baseline: t.baseline, size: t.size }, gap: Math.max(0, gap) };
    }
    return best;
  };
  /**
   * 文字层两段数字之间、落在基线上的小点（"12" ▪ "5"、"29" ▪ "09"）：识别漏掉的小数点、日期的点，放回文字层的哪一处（ScanPoint）；
   * 不是的返回 null。点在基线上（下沿在基线附近、上沿低于字高的三分之一），左右两边各是一个数字、与点相距不到半个字：
   *   - 两段文字之间：左边一段以数字结尾、右边一段以数字开头，在同一条基线上——接在左边一段的末尾；
   *   - 一段文字里（文字层把两边的数字合成了一项，点的位置成了词间空格 "12 5"，或者没有空格 "125"）：按字宽估出各字的位置，
   *     点落在"数字 空格 数字"的空格上或两个数字之间，而且附近（半个字以内）只有这一处——空格换成 "."，或者插入 "."。
   * 在半高的点（"・"）、两边不是数字的、位置说不准的（附近有两处都像）都不算，点照旧留在图里
   */
  const charEm = (ch: string) => (/[0-9]/.test(ch) ? 0.556 : /[\s.,:;'|!ijlI]/.test(ch) ? 0.278 : /[ftr()[\]-]/.test(ch) ? 0.333
    : /[mwMW]/.test(ch) ? 0.833 : /[A-Z]/.test(ch) ? 0.667 : /[\u3000-\u9fff\uff00-\uffef]/.test(ch) ? 1 : 0.556);
  const pointAt = (b: Box): ScanPoint | null => {
    const cx = (b.x0 + b.x1) / 2;
    for (const t of real) {
      const size = t.size, base = t.baseline;
      if (b.y1 < base - 0.2 * size || b.y1 > base + 0.15 * size || b.y0 < base - 0.35 * size) continue;
      const text = t.text.trimEnd();
      if (b.x0 >= t.x1 - 0.05 * size) {
        // 两段文字之间
        if (!/[0-9]$/.test(text) || b.x0 - t.x1 > 0.5 * size) continue;
        const right = real.some((u) => u !== t && /^[0-9]/.test(u.text.trimStart()) && Math.abs(u.baseline - base) <= 0.2 * size
          && u.x0 - b.x1 >= -0.05 * size && u.x0 - b.x1 <= 0.5 * size);
        if (right) return { text: texts.indexOf(t), at: text.length, replace: false, x1: b.x1 };
        continue;
      }
      if (cx <= t.x0 || cx >= t.x1) continue;
      // 一段文字里：按字宽比例估出每个字的起止
      const ems = [...t.text].map(charEm), total = ems.reduce((a, e) => a + e, 0);
      const scale = (t.x1 - t.x0) / total;
      const chars = [...t.text];
      const found: Array<{ at: number; replace: boolean; x: number }> = [];
      let pos = t.x0;
      for (let k = 0; k < chars.length - 1; k++) {
        const end = pos + ems[k] * scale;
        if (/[0-9]/.test(chars[k]) && chars[k + 1] === " " && /[0-9]/.test(chars[k + 2] ?? "")) found.push({ at: k + 1, replace: true, x: end + (ems[k + 1] * scale) / 2 });
        else if (/[0-9]/.test(chars[k]) && /[0-9]/.test(chars[k + 1])) found.push({ at: k + 1, replace: false, x: end });
        pos = end;
      }
      const near = found.filter((f) => Math.abs(f.x - cx) <= 0.5 * size);
      if (near.length !== 1) continue;
      return { text: texts.indexOf(t), at: near[0].at, replace: near[0].replace, x1: b.x1 };
    }
    return null;
  };
  /**
   * 紧跟在同一行一段文字右边、落在基线上的小字形（逗号、句点）：那一行的基线和字号；不是的返回 null。
   * 文字层漏掉的句中、句末标点（"Industries▣"、"29▣"）留在格线图里时，同一格的字合成一个框、词距收紧以后，它就离开了
   * 原来那个词，孤零零地留在格的右边；它又被当成留在图里的字形，前面的词在它那里被切成另一个框，日期 "2003. 08. 29" 断成
   * 两个框分别翻译（2026-11-29 WO2017038541A1 检索报告）。引号、星号在行的上半部，字中间的点不挨着词尾，都不算
   */
  const afterText = (b: Box): NonNullable<ScanPiece["line"]> | null => {
    const bh2 = b.y1 - b.y0, bw2 = b.x1 - b.x0;
    for (const t of real) {
      const size = t.size, base = t.baseline;
      if (bh2 < 0.12 * size || bh2 > 0.6 * size || bw2 > 0.6 * size) continue;
      if (b.y1 < base - 0.25 * size || b.y1 > base + 0.5 * size || b.y0 < base - 0.6 * size) continue;
      const gap = b.x0 - t.x1;
      if (gap < -0.1 * size || gap > 0.8 * size) continue;
      return { baseline: base, size };
    }
    return null;
  };
  /** 从位图上裁下一块：四周留 1 pt，不贴着笔画裁；行内的块按行高裁 */
  const cut = (b: Box, kind: ScanPiece["kind"], glyphs: number, line: ScanPiece["line"]): ScanPiece => {
    const x0 = Math.max(box.x0, b.x0 - (line ? 0.5 : 1)), x1 = Math.min(box.x1, b.x1 + (line ? 0.5 : 1));
    const y0 = Math.max(box.y0, line ? Math.min(b.y0, line.baseline - 0.8 * line.size) : b.y0 - 1), y1 = Math.min(box.y1, line ? Math.max(b.y1, line.baseline) : b.y1 + 1);
    const c0 = Math.max(0, Math.floor(((x0 - box.x0) / bw) * w)), c1 = Math.min(w, Math.ceil(((x1 - box.x0) / bw) * w));
    const r0 = Math.max(0, Math.floor(((y0 - box.y0) / bh) * h)), r1 = Math.min(h, Math.ceil(((y1 - box.y0) / bh) * h));
    const pw = Math.max(1, c1 - c0), ph = Math.max(1, r1 - r0), out = new Uint8Array(pw * ph);
    for (let y = 0; y < ph; y++) out.set(data.subarray((r0 + y) * w + c0, (r0 + y) * w + c0 + pw), y * pw);
    return { x0, y0, x1, y1, kind, glyphs, ...(line ? { line } : {}), png: encodePng(pw, ph, out, 1), pxW: pw, pxH: ph };
  };
  const pieces: ScanPiece[] = boxes.map((b) => cut(b, b.graphic ? "graphic" : "glyphs", b.glyphs, !b.graphic && !duplicated ? lineOf(b) ?? undefined : undefined));
  pieces.sort((a, b) => a.y0 - b.y0 || a.x0 - b.x0);
  const graphics = kept.filter((it) => it.kind === "graphic");
  const graphicArea = Math.min(1, graphics.reduce((a, g) => a + (g.x1 - g.x0) * (g.y1 - g.y0), 0) / (bw * bh));
  // 附图区域：图形块所在、框里没有两行以上成行文字（12 个字形以上、宽 80 pt 以上）的区域；有的是表格、文本框
  // （与 scanTextBlocks 认附图的办法相同）。附图以外的短行（6 个字形以上、40 pt 以上）数、附图区域占页面的比例
  const longRows = lineBoxes(kept.filter((it) => it.kind === "glyph"), 12, 80);
  const inBox = (l: Box, g: Box) => { const cx = (l.x0 + l.x1) / 2, cy = (l.y0 + l.y1) / 2; return cx >= g.x0 - 1 && cx <= g.x1 + 1 && cy >= g.y0 - 1 && cy <= g.y1 + 1; };
  const figureBoxes = graphicBoxes.filter((g) => longRows.filter((l) => inBox(l, g)).length < 2);
  const figureArea = Math.min(1, figureBoxes.reduce((a, g) => a + (g.x1 - g.x0) * (g.y1 - g.y0), 0) / (bw * bh));
  const wordLines = wordBoxes.filter((l) => !figureBoxes.some((g) => inBox(l, g))).length;
  const split: ScanSplit = { pieces, rules, inkUnderText, textLines, wordLines, figureArea, ink, glyphCount: kept.length - graphics.length, graphicCount: graphics.length, graphicArea };

  // 表单页（与 layout.ts 的判断相同：一个线框占了页面宽的六成、高的四成半以上，页上一半以上的字在框里）：
  // 格线连成一个大块，格里的漏认字在上面"并块"时都被并进了格线，只能另外按字聚成词
  const chars = (list: TextBox[]) => list.reduce((n, t) => n + t.text.replace(/\s/g, "").length, 0);
  const inside = (p: Box) => real.filter((t) => { const cx = (t.x0 + t.x1) / 2, cy = (t.y0 + t.y1) / 2; return cx >= p.x0 && cx <= p.x1 && cy >= p.y0 && cy <= p.y1; });
  const frames = duplicated || !real.length ? [] : pieces.filter((p) => p.kind === "graphic" && p.x1 - p.x0 >= 0.6 * bw && p.y1 - p.y0 >= 0.45 * bh && chars(inside(p)) >= 0.5 * chars(real));
  if (frames.length) {
    const gl = kept.filter((it) => it.kind === "glyph");
    const up = gl.map((_, i) => i);
    const root = (i: number): number => { while (up[i] !== i) { up[i] = up[up[i]]; i = up[i]; } return i; };
    const byX = gl.map((_, i) => i).sort((a, b) => gl[a].x0 - gl[b].x0);
    for (let a = 0; a < byX.length; a++) {
      const p = gl[byX[a]];
      for (let b = a + 1; b < byX.length; b++) {
        const q = gl[byX[b]];
        if (q.x0 - p.x1 > GX) break;
        const gx = Math.max(0, Math.max(p.x0, q.x0) - Math.min(p.x1, q.x1)), gy = Math.max(0, Math.max(p.y0, q.y0) - Math.min(p.y1, q.y1));
        if (gx <= GX && gy <= GY) { const ra = root(byX[a]), rb = root(byX[b]); if (ra !== rb) up[ra] = rb; }
      }
    }
    const words = new Map<number, number[]>();
    for (let i = 0; i < gl.length; i++) { const r = root(i); (words.get(r) ?? words.set(r, []).get(r)!).push(i); }
    const lifted = new Uint8Array(comps.length + 1);
    const out: ScanPiece[] = [];
    const take: Array<{ b: Box; m: typeof gl; line: ScanPiece["line"] }> = [];
    // 竖线：线框和页上其他的框（右上角的"国际申请号"小框）都算
    const graphics = pieces.filter((p) => p.kind === "graphic");
    split.formRules = traceRules(data, w, h, box, graphics, "v", 14);
    split.formHRules = traceRules(data, w, h, box, graphics, "h", 40);
    // 独占一格、同一行的文字在竖线另一边（检索报告 C 栏的类别 "A"：文字层没有它，同一行的文献名在右边一格）
    const acrossRule = (b: Box, t: { x0: number; x1: number }) => {
      const cy = (b.y0 + b.y1) / 2, gx0 = Math.min(b.x1, t.x1), gx1 = Math.max(b.x0, t.x0);
      return split.formRules!.some((r) => Math.min(r.y0, r.y1) <= cy && Math.max(r.y0, r.y1) >= cy && ruleXAt(r, cy) > gx0 && ruleXAt(r, cy) < gx1);
    };
    const lone: Array<{ b: Box; m: typeof gl; line: NonNullable<ScanPiece["line"]> }> = [];
    for (const ids of words.values()) {
      const m = ids.map((i) => gl[i]);
      const b = { x0: Math.min(...m.map((o) => o.x0)), y0: Math.min(...m.map((o) => o.y0)), x1: Math.max(...m.map((o) => o.x1)), y1: Math.max(...m.map((o) => o.y1)) };
      const hh = b.y1 - b.y0, cx = (b.x0 + b.x1) / 2, cy = (b.y0 + b.y1) / 2;
      // 格里的词：落在线框里（框外页顶、页底的公开号、页码是页面装饰，照旧留在图里）；词高像一行字（4–24 pt）
      if (!frames.some((p) => cx >= p.x0 && cx <= p.x1 && cy >= p.y0 && cy <= p.y1)) continue;
      if (hh > 24 || m.reduce((n, o) => n + o.n, 0) < 6) continue;
      if (hh < 4) {
        // 太小、不像一个字的：只有紧跟在一段文字后面、落在基线上的标点（逗号、句点）才取出来，见 afterText
        const after = m.length <= 2 ? afterText(b) : null;
        if (after) take.push({ b, m, line: after });
        continue;
      }
      const tall = m.filter((o) => o.y1 - o.y0 >= 0.45 * hh).length;
      if (m.length >= 2 && tall >= 2) {
        // 至少两个字形、其中至少两个有词高的一半上下（不是一串点、一条虚线）
        const line = lineOf(b);
        if (line === null) continue;
        take.push({ b, m, line });
        continue;
      }
      // 只有一个字高的字形（"2016" 的 "6"、"1-17" 的 "1-"）：文字层漏掉了它，左右紧挨着同一行的文字（不超过 1.2 个字号）
      // 才取出来。原来它留在格线图里：翻译后文字换了位置，它就成了压在译文上的 "6"，号码、日期也少了这个字
      // （2026-11-29 WO2017038541A1 检索报告："G06T5/50" 的 6、"04.10.2016" 的 1）。
      // 独占一格的单个字形（类别栏的 "A"、复选框）不挨着文字，照旧留在图里
      const near = nearText(b);
      if (!near || hh < 0.4 * near.line.size || hh > 1.4 * near.line.size) continue;
      // 空心的方框（复选框、复选框的一半）不是漏认的字：留在图里
      if (m.length === 1 && hollowBox(m[0])) continue;
      if (near.gap <= 1.2 * near.line.size) take.push({ b, m, line: near.line });
      else if (m.length === 1) {
        // 独占一格的单个字形：同一行的文字在竖线另一边、像一个字（宽不超过字高的一倍三），先记下，同一栏里有两个以上才取（见下）
        const ww = b.x1 - b.x0;
        if (ww >= 0.25 * hh && ww <= 1.3 * hh) {
          const t = real.find((u) => Math.abs(u.baseline - near.line.baseline) < 0.01 && Math.abs(u.size - near.line.size) < 0.01 && Math.max(u.x0 - b.x1, b.x0 - u.x1) === near.gap);
          if (t && acrossRule(b, t)) lone.push({ b, m, line: near.line });
        }
      }
    }
    // 一栏里上下对齐的独占一格的单个字形（中心横向相差不到半个字、字高相差不到两成五），两个以上：检索报告 C 栏、各篇文献的
    // 类别 "A""X""Y"。文字层漏了它们，原来照旧留在格线图里，译文那一栏看不到第 2、3 篇对比文献的类别标记，只在垫底的图上
    // （2026-12-10 会话 f0c400b3，WO2017038541A1 两页检索报告）。只有一个的（格里的勾、记号）照旧留在图里
    for (const it of lone) {
      const cxi = (it.b.x0 + it.b.x1) / 2, hi = it.b.y1 - it.b.y0;
      const column = lone.filter((o) => Math.abs((o.b.x0 + o.b.x1) / 2 - cxi) <= 0.5 * it.line.size && Math.abs(o.b.y1 - o.b.y0 - hi) <= 0.25 * hi);
      if (column.length >= 2) take.push(it);
    }
    // 挨着取出的词的字形（同一行、相隔不超过一个字号）也取出来，取出的词就此接成一个：数字间距大的号码，文字层只认出了前半段
    // （"電話番号 0 3—3 5 8" 之后的 "1—1" 与 "1 0 1"），"1—1" 挨着文字层取了出来，"1 0 1" 离文字层远，照旧留在格线图里，
    // 译文成了 "03-3581-1" 加上散落的 "101"（2026-12-10 会话 f0c400b3 检索报告第 2 页）
    const taken = new Set(take.flatMap(({ m }) => m.map((o) => o.id)));
    for (let grew = true; grew;) {
      grew = false;
      for (const ids of words.values()) {
        const m = ids.map((i) => gl[i]);
        if (m.some((o) => taken.has(o.id)) || m.reduce((n, o) => n + o.n, 0) < 6) continue;
        const b = { x0: Math.min(...m.map((o) => o.x0)), y0: Math.min(...m.map((o) => o.y0)), x1: Math.max(...m.map((o) => o.x1)), y1: Math.max(...m.map((o) => o.y1)) };
        const hh = b.y1 - b.y0, cy = (b.y0 + b.y1) / 2;
        if (m.length === 1 && hollowBox(m[0])) continue;
        const host = take.find(({ b: t, line }) => !!line && cy >= t.y0 && cy <= t.y1 && hh >= 0.4 * line.size && hh <= 1.4 * line.size &&
          Math.max(t.x0 - b.x1, b.x0 - t.x1) >= -0.1 * line.size && Math.max(t.x0 - b.x1, b.x0 - t.x1) <= 1.2 * line.size);
        if (!host) continue;
        // 词与文字层之间不能有文字（取出的词接到文字层那一侧以外）
        const x0 = Math.min(host.b.x0, b.x0), x1 = Math.max(host.b.x1, b.x1);
        if (real.some((t) => t.x0 < x1 && t.x1 > x0 && t.y0 < cy && t.y1 > cy)) continue;
        host.b = { x0, y0: Math.min(host.b.y0, b.y0), x1, y1: Math.max(host.b.y1, b.y1) };
        host.m = [...host.m, ...m];
        for (const o of m) taken.add(o.id);
        grew = true;
      }
    }
    // 句点、小数点：挨着取出的词（同一行、横向相距不超过 2 pt、在词的下半部）就跟它一起取出；两边都是文字层的数字的，
    // 作为 "." 写回文字层（见 pointAt）
    const points: ScanPoint[] = [];
    for (const sp of specks) {
      const cy = (sp.y0 + sp.y1) / 2;
      const host = take.find(({ b }) => cy >= b.y0 + 0.4 * (b.y1 - b.y0) && cy <= b.y1 + 1 && Math.max(b.x0 - sp.x1, sp.x0 - b.x1) <= 2);
      if (host) {
        host.b = { x0: Math.min(host.b.x0, sp.x0), y0: host.b.y0, x1: Math.max(host.b.x1, sp.x1), y1: Math.max(host.b.y1, sp.y1) };
        lifted[sp.id] = 1;
        continue;
      }
      const cx = (sp.x0 + sp.x1) / 2;
      if (!frames.some((p) => cx >= p.x0 && cx <= p.x1 && cy >= p.y0 && cy <= p.y1)) continue;
      const point = pointAt(sp);
      if (!point || point.text < 0 || points.some((p) => p.text === point.text && p.at === point.at)) continue;
      points.push(point);
      lifted[sp.id] = 1;
    }
    if (points.length) split.formPoints = points;
    for (const { b, m, line } of take) {
      out.push(cut(b, "glyphs", m.length, line));
      for (const o of m) lifted[o.id] = 1;
    }
    const marks: Box[] = [];
    for (const ids of words.values()) {
      const m = ids.map((i) => gl[i]);
      if (m.some((o) => lifted[o.id])) continue;
      const b = { x0: Math.min(...m.map((o) => o.x0)), y0: Math.min(...m.map((o) => o.y0)), x1: Math.max(...m.map((o) => o.x1)), y1: Math.max(...m.map((o) => o.y1)) };
      if (b.y1 - b.y0 < 2 || m.reduce((n, o) => n + o.n, 0) < 6) continue;
      marks.push(b);
    }
    split.formMarks = marks;
    if (out.length || points.length) {
      // 抹掉取出来的词（和写回文字层的小数点）：只抹这些连通块自己的像素
      const cleared = Uint8Array.from(data);
      for (let y = 0; y < h; y++) {
        const row = y * w, gr = Math.floor(y / f) * gw;
        for (let x = 0; x < w; x++) if (data[row + x] < 128 && lifted[label[gr + ((x / f) | 0)]]) cleared[row + x] = 255;
      }
      out.sort((a, b) => a.y0 - b.y0 || a.x0 - b.x0);
      split.formWords = { pieces: out, background: encodePng(w, h, cleared, 1) };
    }
  }
  if (opts.blocks && (bare || separate) && looksLikeText(split, true)) {
    const blocks = scanTextBlocks(gray, box, f, gw, label, comps, kept.filter((it) => !(it.kind === "glyph" && inText(it))), graphicBoxes, rules, opts.color, opts.faint);
    if (blocks) split.textBlocks = blocks;
  }
  if (separate) split.separateText = true;
  return split;
}

/**
 * 表单页线框里的直线：横线（dir "h"）、竖线（dir "v"），只看线框（frames）范围内，返回页面坐标：
 *   1. 沿线的方向逐行（竖线逐列）找墨迹段（灰度低于 192）：断开不超过 2 像素的接上，段的两端都是墨迹（接过的空白不算长度）；
 *   2. 不短于 6 pt 的段，与相邻一两行里首尾相接、重叠或相隔不超过 2 像素的段连成一片——扫描略斜时一条线逐行错开，每行一段；
 *   3. 一片里逐点量线宽（这一片在该处有几行墨迹），中位数超过 3 pt 的不是线（实心的块、徽标）；按片里每个墨迹像素用最小二乘
 *      拟合一条直线（各段一样长、上下叠着的粗水平线，斜率为 0）；
 *   4. 同一条直线上前后相隔不远的几片接成一条（比一个像素还细的线斜着扫描，跨行处有一小截颜色不够深）：后一片的起点落在前一片
 *      的延长线上（差不超过 1.5 像素），相隔不超过两片中较短者的一半；
 *   5. 两端之间不短于 minLenPt（横线 40 pt、竖线 14 pt），沿线至少四分之三有墨迹，其中最长的一片不短于 min(minLenPt, 20 pt)
 *      （字的笔画再怎么排成一行，每一笔也没有这么长）。
 * 原来逐行找整段、再把相邻行的段并在一起量总高：倾斜 0.5° 的线逐行错开，并起来"太粗"被丢掉，日期格的横线没了；收尾时把接过的
 * 两个白像素也算进长度，38 pt 的线当成了 40 pt（2026-11-29 审查意见）
 */
export function traceRules(data: ArrayLike<number>, w: number, h: number, box: Box, frames: Box[], dir: "h" | "v", minLenPt: number): FormRule[] {
  const bw = box.x1 - box.x0, bh = box.y1 - box.y0, H = dir === "h";
  // a：沿线方向的像素下标，c：垂直方向的像素下标
  const ppA = H ? w / bw : h / bh, ppC = H ? h / bh : w / bw;
  const nA = H ? w : h, nC = H ? h : w;
  // 比一个像素还细的线落在两行之间时，两行都只有一半深：灰度 192 以下就算线上的墨迹（白纸 > 220；字和底纹另有线宽一关）
  const ink = (a: number, c: number) => (H ? data[c * w + a] : data[a * w + c]) < 192;
  const minSeg = Math.max(4, Math.round(6 * ppA)), minLen = Math.max(8, Math.round(minLenPt * ppA));
  const longest = Math.max(4, Math.round(Math.min(minLenPt, 20) * ppA)), maxThick = Math.max(3, Math.round(3 * ppC)), bridge = 2;
  // 1. 墨迹段
  type Seg = { c: number; a0: number; a1: number; id: number };
  const segs: Seg[] = [], seen = new Set<string>();
  for (const f of frames) {
    const fa0 = H ? f.x0 : f.y0, fa1 = H ? f.x1 : f.y1, fc0 = H ? f.y0 : f.x0, fc1 = H ? f.y1 : f.x1;
    const toA = (v: number) => Math.round(((v - (H ? box.x0 : box.y0)) / (H ? bw : bh)) * nA), toC = (v: number) => Math.round(((v - (H ? box.y0 : box.x0)) / (H ? bh : bw)) * nC);
    const a0 = Math.max(0, toA(fa0) - 2), a1 = Math.min(nA - 1, toA(fa1) + 2), c0 = Math.max(0, toC(fc0) - 2), c1 = Math.min(nC - 1, toC(fc1) + 2);
    for (let c = c0; c <= c1; c++) {
      let start = -1, last = -1;
      const close = () => {
        if (start >= 0 && last - start + 1 >= minSeg) {
          const key = `${c}:${start}:${last}`;
          if (!seen.has(key)) { seen.add(key); segs.push({ c, a0: start, a1: last, id: segs.length }); }
        }
        start = -1;
      };
      for (let a = a0; a <= a1; a++) {
        if (ink(a, c)) { if (start < 0) start = a; last = a; }
        else if (start >= 0 && a - last > bridge) close();
      }
      close();
    }
  }
  // 2. 相邻一两行里相接的段连成片
  const parent = segs.map((s) => s.id);
  const find = (i: number): number => { while (parent[i] !== i) { parent[i] = parent[parent[i]]; i = parent[i]; } return i; };
  const byC = new Map<number, Seg[]>();
  for (const s of segs) { const l = byC.get(s.c); if (l) l.push(s); else byC.set(s.c, [s]); }
  for (const s of segs) {
    for (const dc of [1, 2]) {
      for (const t of byC.get(s.c - dc) ?? []) {
        if (t.a0 <= s.a1 + bridge + 1 && s.a0 <= t.a1 + bridge + 1) { const x = find(s.id), y = find(t.id); if (x !== y) parent[x] = y; }
      }
    }
  }
  const groups = new Map<number, Seg[]>();
  for (const s of segs) { const r = find(s.id); const l = groups.get(r); if (l) l.push(s); else groups.set(r, [s]); }
  // 3. 细的片，拟合直线 c = p + q·a（像素中心）
  type Piece = { segs: Seg[]; a0: number; a1: number; p: number; q: number; cover: number; longest: number };
  // 按段里每个像素（中心）求最小二乘，坐标先减去中点免得相消；整条线一样长的几段（粗线）斜率为 0
  const fit = (ss: Seg[]) => {
    let lo = Infinity, hi = -Infinity;
    for (const s of ss) { lo = Math.min(lo, s.a0); hi = Math.max(hi, s.a1); }
    const ref = (lo + hi + 1) / 2;
    let sw = 0, su = 0, sc = 0, suu = 0, suc = 0;
    for (const s of ss) {
      const n = s.a1 - s.a0 + 1, m0 = s.a0 + 0.5 - ref, cm = s.c + 0.5;
      const sumU = n * m0 + (n * (n - 1)) / 2, sumUU = n * m0 * m0 + m0 * n * (n - 1) + ((n - 1) * n * (2 * n - 1)) / 6;
      sw += n; su += sumU; sc += n * cm; suu += sumUU; suc += cm * sumU;
    }
    const d = sw * suu - su * su, q = d > 1e-9 * sw * sw ? (sw * suc - su * sc) / d : 0;
    return { p: (sc - q * su) / sw - q * ref, q };
  };
  const pieces: Piece[] = [];
  for (const ss of groups.values()) {
    const a0 = Math.min(...ss.map((s) => s.a0)), a1 = Math.max(...ss.map((s) => s.a1));
    const diff = new Int32Array(a1 - a0 + 2);
    for (const s of ss) { diff[s.a0 - a0]++; diff[s.a1 - a0 + 1]--; }
    const thick: number[] = [];
    for (let i = 0, run = 0; i <= a1 - a0; i++) { run += diff[i]; if (run > 0) thick.push(run); }
    thick.sort((x, y) => x - y);
    if (thick[Math.floor(thick.length / 2)] > maxThick) continue;
    pieces.push({ segs: ss, a0, a1, ...fit(ss), cover: thick.length, longest: a1 - a0 + 1 });
  }
  // 4. 同一条直线上的几片接起来
  pieces.sort((x, y) => x.a0 - y.a0);
  const lines: Piece[] = [];
  for (const pc of pieces) {
    const at = (l: Piece, a: number) => l.p + l.q * a;
    const prev = lines.find((l) => {
      const gap = pc.a0 - l.a1 - 1;
      if (gap < 0 || gap > Math.max(bridge, 0.5 * Math.min(l.a1 - l.a0 + 1, pc.a1 - pc.a0 + 1))) return false;
      return Math.abs(at(l, pc.a0 + 0.5) - at(pc, pc.a0 + 0.5)) <= 1.5 && Math.abs(at(l, l.a1 + 0.5) - at(pc, l.a1 + 0.5)) <= 1.5;
    });
    if (prev) {
      prev.segs = prev.segs.concat(pc.segs); prev.a1 = pc.a1; prev.cover += pc.cover; prev.longest = Math.max(prev.longest, pc.longest);
      Object.assign(prev, fit(prev.segs));
    } else lines.push({ ...pc });
  }
  // 5. 够长、够满
  const out: FormRule[] = [];
  for (const l of lines) {
    const len = l.a1 - l.a0 + 1;
    if (len < minLen || l.cover < 0.75 * len || l.longest < longest) continue;
    const ca = l.p + l.q * (l.a0 + 0.5), cb = l.p + l.q * (l.a1 + 0.5);
    if (H) out.push({ x0: box.x0 + (l.a0 / w) * bw, y0: box.y0 + (ca / h) * bh, x1: box.x0 + ((l.a1 + 1) / w) * bw, y1: box.y0 + (cb / h) * bh });
    else out.push({ x0: box.x0 + (ca / w) * bw, y0: box.y0 + (l.a0 / h) * bh, x1: box.x0 + (cb / w) * bw, y1: box.y0 + ((l.a1 + 1) / h) * bh });
  }
  return out;
}

/**
 * 没有文字层的文字页分块（ScanSplit.textBlocks）。附图、条码、线框区域里的字形（附图标注）留在图上；其余字形：
 *   1. 成行：横向相邻（间隔不超过约一个半字高）、纵向大半重合的连成行段；
 *   2. 分栏：本页中间一段没有行段横穿的空白是栏间距（页码、个别通栏的字可以压在上面）；同一行、同一栏里的行段并成一行
 *      （段落编号 [0011] 和后面的正文、两端对齐拉开的词距），中间隔着竖的表格线的不并（表格各格各是各的）；
 *   3. 成块：同一栏里上下相邻的行（行距不超过本页行距的 1.3 倍：段间距更大的另起一块）、左右大半重合、中间没有横的表格线的
 *      并成一块；通栏的行只和通栏的行并；
 *   4. 竖排的字（横向页面页边竖着的页眉：一行一个字形、块又细又高）不分块，留在图上，由图片翻译处理。
 * 每块的字号按行距推算（多行块：行距 ÷ 1.2；单行块：按字高与本页多行块的"字号 / 字高"之比）。
 * 底图只抹掉分了块的字形自己的像素（按连通块，挨着的线条、框线不动）。
 */
function scanTextBlocks(gray: Gray, box: Box, f: number, gw: number, label: Uint16Array,
  comps: Array<{ c0: number; r0: number; c1: number; r1: number; n: number }>,
  kept: Array<Box & { kind: "glyph" | "graphic"; n: number; id: number }>, graphicBoxes: Box[], rules: Box[],
  color?: { data: Uint8Array | Uint8ClampedArray; ch: 1 | 3 | 4 }, faint?: { otsu: number; cut: number }): ScanSplit["textBlocks"] {
  const { w, h, data } = gray;
  const bw = box.x1 - box.x0, bh = box.y1 - box.y0;
  // 表单页把碰着字的横线拆开时会添上连通块（见下），连通块的个数在那之后再定
  let components = comps.length;
  const gh = Math.ceil(h / f), ux = bw / gw, uy = bh / gh;
  const within = (it: Box, g: Box) => { const cx = (it.x0 + it.x1) / 2, cy = (it.y0 + it.y1) / 2; return cx >= g.x0 - 1 && cx <= g.x1 + 1 && cy >= g.y0 - 1 && cy <= g.y1 + 1; };
  const median = (v: number[]) => { const s = [...v].sort((a, b) => a - b); return s.length ? s[Math.floor(s.length / 2)] : 0; };
  // 字高：去掉点、逗号这类小墨迹后的中位数
  // 中位数只算一次：放在 filter 里每个元素都重排一遍，一页四五千个字形要三四秒（2026-11-27）
  const all = kept.filter((it) => it.kind === "glyph").map((g) => g.y1 - g.y0), mAll = median(all);
  const hMed = median(all.filter((v) => v >= 0.5 * mAll)) || mAll;
  // 认"连在一起的字"用的字高：目录页上成排的引导点（“SHARE CAPITAL ……… 4”）比字还多，字高的中位数落在点上（2.4 pt），
  // 粗体大写连在一起的“HARE”（8.6 pt）就不算字，整行目录被当成附图留在底图上（2026-11-30 股东协议目录第 2、3、5、12 条
  // 未译）。这里不算比最高的那些字形（95% 分位）的三分之一还矮的；分行、分块仍按 hMed
  const tall = [...all].sort((a, b) => a - b)[Math.floor(0.95 * (all.length - 1))] ?? 0;
  const hLetter = Math.max(hMed, median(all.filter((v) => v >= Math.max(0.5 * mAll, 0.35 * tall))) || 0);
  if (!hMed) return undefined;
  // 逐行填的表单（2026-12-04 会话 652d3ac2：1988 年美国个人所得税 1040 表第 2 页的黑白扫描图，没有文字层）。左边一栏是大号的
  // 分节标题（Tax Computation、Credits、Payments），接着是行号（32、33a、b、c），再是这一行的说明，说明后面一串引导点通到右边
  // 画了格的金额栏，格里手写金额。按正文分块时：分节标题、行号、说明、格旁的格号（33a、54）同一行就并成一行，上下几行说明又并成
  // 一段，一块 9–16 行；引导点也在块里，换成译文时一起抹掉。译文按段落排进块里，与右边的金额格对不上行，分节标题、行号夹在
  // 译文中间，引导点没了。
  // 认表单：一串一串的引导点（五个点以上的六处以上）加上贯穿页面四分之一以上高度的竖线（两道以上，金额栏、格的边）。目录页也有
  // 引导点，却没有这样的竖线，照旧按正文处理（引导点仍在块里，Alta Lex 按目录行写回）。表单页：
  //   - 分节标题一栏与右边各行之间有一道上下贯通的空白（左边三成页宽以内），同一行隔着它的行段不并；分节标题一栏里上下紧挨着的
  //     行并成一块；
  //   - 引导点不进块、留在底图上，行在引导点处断开；引导点后面的行段（"▶ 33a"、格号、"Yes ☐ No ☐"）各是一项；
  //   - 行首成列对齐的行号（三个字形以内）自成一项（Alta Lex 把只有编号的块照原样留图，不翻译）；
  //   - 一行说明后面接着引导点（通到金额格），或下一行有自己的行号，下一行就另起一块：每一行各是一块，与右边的格对齐；
  //   - 碰着字的横线拆成线和字，线留在底图上；行下的虚线、细线碎段不算这一行的字；
  //   - 手写的大字与印刷的小字不并成一行、一块。
  const leaderRuns: Array<Box & { ids: number[] }> = [];
  {
    const dots: Array<Box & { id: number }> = [];
    for (let i = 0; i < comps.length; i++) {
      const cp = comps[i];
      const x0 = box.x0 + cp.c0 * ux, y0 = box.y0 + cp.r0 * uy, x1 = box.x0 + (cp.c1 + 1) * ux, y1 = box.y0 + (cp.r1 + 1) * uy;
      if (cp.n >= 2 && x1 - x0 <= 0.6 * hMed && y1 - y0 <= 0.6 * hMed) dots.push({ x0, y0, x1, y1, id: i + 1 });
    }
    // i、j 上的点不算：正下方紧挨着细细的一竖
    const stems = kept.filter((g) => g.kind === "glyph" && g.y1 - g.y0 > 0.6 * hMed && g.x1 - g.x0 <= 0.35 * hMed);
    for (let i = dots.length - 1; i >= 0; i--) {
      const d = dots[i], cx = (d.x0 + d.x1) / 2;
      if (stems.some((g) => cx >= g.x0 - 0.2 * hMed && cx <= g.x1 + 0.2 * hMed && g.y0 >= d.y1 - 0.15 * hMed && g.y0 - d.y1 <= 0.35 * hMed)) dots.splice(i, 1);
    }
    const rowsOfDots: Array<typeof dots> = [];
    // 按点的中线分行，差两成字高以内：引导点下面紧贴着一道虚线时，虚线的碎段不混进来把一串点切断
    for (const d of [...dots].sort((a, b) => a.y0 + a.y1 - b.y0 - b.y1)) {
      const r = rowsOfDots.find((q) => Math.abs(q[q.length - 1].y0 + q[q.length - 1].y1 - d.y0 - d.y1) / 2 <= 0.2 * hMed);
      if (r) r.push(d); else rowsOfDots.push([d]);
    }
    for (const r of rowsOfDots) {
      r.sort((a, b) => a.x0 - b.x0);
      let run: typeof dots = [];
      const flush = () => {
        if (run.length >= 2) {
          const gaps = run.slice(1).map((d, k) => d.x0 - run[k].x0), m = median(gaps);
          const span = { x0: run[0].x0, y0: Math.min(...run.map((d) => d.y0)), x1: run[run.length - 1].x1, y1: Math.max(...run.map((d) => d.y1)) };
          // 点与点之间不夹着字：一串句点、小数点不是引导点
          // （同一行的字：碰着点的上下范围、下沿不低过点的下沿多少；下一行的字不算）
          const between = kept.some((g) => g.kind === "glyph" && g.x0 > span.x0 && g.x1 < span.x1 && g.y1 - g.y0 > 0.6 * hMed &&
            g.y0 < span.y1 && g.y1 > span.y0 && g.y1 <= span.y1 + 0.4 * hMed);
          if (m >= 0.5 * hMed && gaps.every((g) => g <= 2.2 * m) && !between) leaderRuns.push({ ...span, ids: run.map((d) => d.id) });
        }
        run = [];
      };
      for (const d of r) {
        const last = run[run.length - 1];
        if (last && (d.x0 - last.x0 > 3 * hMed || d.x0 - last.x0 < 0.4 * hMed)) flush();
        run.push(d);
      }
      flush();
    }
  }
  // 贯穿页面四分之一以上高度的竖线：逐列找最长的墨迹段（断开不超过两个像素的接上），相邻的列算一道。
  // 也数百分之十五以上高度的：1040 表第 1 页的竖线被各栏的分隔切成一段段，四分之一以上的只有一道，整页没当成表单，
  // 第 8a 至 21a 行连同左栏的说明并成一大块，译文挤成一团（2026-12-06，会话 1fd6a0a8）
  const [longVerticals, midVerticals] = (() => {
    if (leaderRuns.filter((r) => r.ids.length >= 5).length < 6) return [0, 0];
    const need = Math.round(0.25 * h), mid = Math.round(0.15 * h);
    let count = 0, prev = -2, countMid = 0, prevMid = -2;
    for (let c = 0; c < w; c++) {
      let best = 0, run = 0, gap = 0;
      for (let r = 0; r < h; r++) {
        if (data[r * w + c] < 128) { run += gap + 1; gap = 0; if (run > best) best = run; }
        else if (run > 0 && ++gap > 2) { run = 0; gap = 0; }
      }
      if (best >= need) { if (c !== prev + 1) count++; prev = c; }
      if (best >= mid) { if (c !== prevMid + 1) countMid++; prevMid = c; }
    }
    return [count, countMid];
  })();
  // 认表单只数五个点以上的引导点；表单页上"here . . ▶"这样两三个点的也是引导点，只要点距与本页长串引导点的点距相同（相差三成以内）
  // 竖线：两道四分之一页高以上的，或三道百分之十五页高以上的（目录页有引导点而没有竖线）
  const formPage = leaderRuns.filter((r) => r.ids.length >= 5).length >= 6 && (longVerticals >= 2 || midVerticals >= 3);
  if (formPage) {
    // 短的一串还要：每个点的大小与长串里的点相仿（宽、高各在中位数的六成到一倍六之间）；两头、中间都没有别的小墨迹挨着
    // （行下虚线的碎段两两之间也有这样的距离，第 61 行"payments"被它从中间切开）
    const pitchOf = (r: (typeof leaderRuns)[number]) => (r.x1 - r.x0) / Math.max(1, r.ids.length - 1);
    const long = leaderRuns.filter((r) => r.ids.length >= 5);
    const usual = median(long.map(pitchOf));
    const dim = (id: number) => { const cp = comps[id - 1]; return { w: (cp.c1 - cp.c0 + 1) * ux, h: (cp.r1 - cp.r0 + 1) * uy }; };
    const longIds = long.flatMap((r) => r.ids), mw = median(longIds.map((id) => dim(id).w)), mh = median(longIds.map((id) => dim(id).h));
    const smalls = comps.map((cp, i) => ({ id: i + 1, x0: box.x0 + cp.c0 * ux, y0: box.y0 + cp.r0 * uy, x1: box.x0 + (cp.c1 + 1) * ux, y1: box.y0 + (cp.r1 + 1) * uy }))
      .filter((b) => b.x1 - b.x0 <= 0.6 * hMed && b.y1 - b.y0 <= 0.6 * hMed);
    for (let i = leaderRuns.length - 1; i >= 0; i--) {
      const r = leaderRuns[i];
      if (r.ids.length >= 5) continue;
      const alike = r.ids.every((id) => { const d = dim(id); return d.w >= 0.6 * mw && d.w <= 1.6 * mw && d.h >= 0.6 * mh && d.h <= 1.6 * mh; });
      const own = new Set(r.ids);
      const crowded = smalls.some((b) => !own.has(b.id) && Math.min(b.y1, r.y1 + 0.2 * hMed) - Math.max(b.y0, r.y0 - 0.2 * hMed) > 0 &&
        b.x1 > r.x0 - 0.6 * usual && b.x0 < r.x1 + 0.6 * usual);
      if (Math.abs(pitchOf(r) - usual) > 0.3 * usual || !alike || crowded) leaderRuns.splice(i, 1);
    }
  } else for (let i = leaderRuns.length - 1; i >= 0; i--) if (leaderRuns[i].ids.length < 3) leaderRuns.splice(i, 1);
  const leaderId = new Set(formPage ? leaderRuns.flatMap((r) => r.ids) : []);
  // 碰着字的横线（表单的分隔线，下一行字的升部、上一行字的降部顶着它）：线和这几个字是一个连通块，按"下划线"跟着字归块，换成
  // 译文时线也抹掉了；当成线留在底图上，这几个字又没译（第 47、54、61 行的说明顶着上面的粗线，2026-12-04 会话 652d3ac2）。
  // 表单页上把这样的连通块拆开：块里落在长横段（两个字高以上）上的格子是线，其余的格子按连通重新编号，各自是字
  // 碰着表格框线的字（1.4.15，表单页）：表格的横线连着竖线，整个框是一个大连通块（1988 年 1040 表第 1 页，48–576 × 384–756 pt），
  // 上面那条只拆三个字高以内的连通块，这里的字（第 23 行"far right column"的"ght"、"through"的"gh"，第 5 行"widow(er)"的
  // "ow("、"). (See page"）跟着框留在底图上，一行字从这几处断成几块分开翻译，英文碎片夹在译文里（2026-12-06 会话 1fd6a0a8）。
  // 框也拆：长横段、长竖段（两个字高以上）上的格子是线，其余的格子按连通重新编号，只取像印刷字母的一块——半个字高以上、
  // 一个字高的一成八以内高、五个字高以内宽（粗体字母连成一片的"page"），左右一个字高以内挨着同一行的印刷字（下沿齐的三个
  // 以上字形连成的一行，上下重合四成以上），不伸出这一行的上下沿，中间不隔着竖线，自己也不碰着竖线（框的圆角、格子里的
  // 行号），也不是立在横线上的细竖条（填写栏两头的短竖线）。认出来的一块又可以接着认它旁边的。别的（框里的斜线阴影、碰着框的
  // 手写、勾选框）仍是框
  // 从框上拆下来的字母：带着横线里那一截降部、升部，比字高出一截，分行、分块时不算它的字高（见下 stacked）
  const onFrame = new Set<number>();
  // 连在表格框上、没认成字母的一笔笔（1.4.16）：手写（填在格里、压在格线上的"breeDing sheeP""169"）借格线连成框的一部分，
  // 留在底图上；记下它们的范围，旁边断开的手写字母（见下 frameHand）也按手写留在底图上
  const frameHand: Box[] = [];
  if (formPage) {
    const minRun = Math.max(8, Math.round((2 * hMed) / ux)), minRunV = Math.max(8, Math.round((2 * hMed) / uy));
    const extra: typeof kept = [];
    // 印刷的一行字：字高 0.5 个字高到一个字高的一成三、下沿齐（相差一成五字高以内；带降部的见下）、相邻间隔不过一个半字高的字形，三个以上。
    // 记下每个字形所在这一行的上下沿
    const bandOf = new Map<Box, [number, number]>();
    {
      const small = kept.filter((g) => g.kind === "glyph" && g.y1 - g.y0 >= 0.5 * hMed && g.y1 - g.y0 <= 1.3 * hLetter).sort((a, b) => a.y1 - b.y1);
      const rows: Array<typeof small> = [];
      for (const g of small) {
        const r = rows.find((q) => Math.abs(q[0].y1 - g.y1) <= 0.15 * hLetter);
        if (r) r.push(g); else rows.push([g]);
      }
      // 带降部的字（"your"的 y）下沿低一些：上沿与这一行相近（半个字高以内）、下沿低出七成字高以内的也算这一行的
      for (const r of rows) {
        const base = median(r.map((g) => g.y1)), top = median(r.map((g) => g.y0));
        for (const g of small) if (!r.includes(g) && g.y1 > base + 0.15 * hLetter && g.y1 <= base + 0.7 * hLetter && Math.abs(g.y0 - top) <= 0.5 * hLetter) r.push(g);
      }
      for (const r of rows) {
        r.sort((a, b) => a.x0 - b.x0);
        let chain: typeof small = [], right = -Infinity;
        const close = () => {
          if (chain.length >= 3) { const band: [number, number] = [Math.min(...chain.map((g) => g.y0)), Math.max(...chain.map((g) => g.y1))]; for (const g of chain) bandOf.set(g, band); }
          chain = []; right = -Infinity;
        };
        for (const g of r) { if (chain.length && g.x0 - right > 1.5 * hLetter) close(); chain.push(g); right = Math.max(right, g.x1); }
        close();
      }
    }
    const printedGlyphs: Box[] = [...bandOf.keys()];
    for (const it of kept) {
      if (it.kind !== "graphic" || it.x1 - it.x0 < 10 * hLetter) continue;
      const frame = it.y1 - it.y0 > 3 * hLetter;
      const cp = comps[it.id - 1];
      if (!cp) continue;
      const cw = cp.c1 - cp.c0 + 1, ch = cp.r1 - cp.r0 + 1;
      const ruled = new Uint8Array(cw * ch), vruled = new Uint8Array(frame ? cw * ch : 0);
      let ruleCells = 0, all = 0;
      // 框：先认竖线，横段在竖线处断开量（粗体的字贴着竖线，一行像素从竖线连到词尾也有两个字高，表头"lived"被当成横线）
      if (frame) for (let c = cp.c0; c <= cp.c1; c++) {
        for (let r = cp.r0; r <= cp.r1;) {
          if (label[r * gw + c] !== it.id) { r++; continue; }
          let e = r;
          while (e <= cp.r1 && label[e * gw + c] === it.id) e++;
          if (e - r >= minRunV) for (let k = r; k < e; k++) {
            const q = (k - cp.r0) * cw + (c - cp.c0);
            vruled[q] = 1; ruled[q] = 1; ruleCells++;
          }
          r = e;
        }
      }
      const inH = (r: number, c: number) => label[r * gw + c] === it.id && !(frame && vruled[(r - cp.r0) * cw + (c - cp.c0)]);
      const onV = (r: number, c: number) => frame && label[r * gw + c] === it.id && vruled[(r - cp.r0) * cw + (c - cp.c0)] === 1;
      const vWide = Math.max(3, Math.round((0.5 * hMed) / ux));
      for (let r = cp.r0; r <= cp.r1; r++) {
        for (let c = cp.c0; c <= cp.c1;) {
          if (label[r * gw + c] === it.id) all++;
          if (!inH(r, c)) { c++; continue; }
          // 横段穿过竖线接着往前量（竖线本身的格子不算长度）：横线在和竖线相交处断开，断出的一小截比一条线的最短长度还短，
          // 留在框上拆下来的那块里，粘着降部顶到这条横线上的字一起被当成框角扔掉（第 23 行"your"的"y"落在"24"格子右边线和横线的交点旁）。
          // 粗体的字贴着竖线的那一行（表头"lived"）竖线另一边没有接着的横段，量出来的仍只是字本身的宽度
          const segs: Array<[number, number]> = [];
          let e = c, len = 0;
          for (;;) {
            const s0 = e;
            while (e <= cp.c1 && inH(r, e)) e++;
            segs.push([s0, e]); len += e - s0;
            let v = e;
            while (v <= cp.c1 && onV(r, v)) v++;
            if (v === e || v - e > vWide || v > cp.c1 || !inH(r, v)) break;
            e = v;
          }
          if (len >= minRun) { for (const [a, b] of segs) for (let k = a; k < b; k++) ruled[(r - cp.r0) * cw + (k - cp.c0)] = 1; ruleCells += len; }
          all += e - c - 1;
          c = e;
        }
      }
      const rest = all - ruleCells;
      if (frame ? rest < 8 : ruleCells < 0.3 * all || rest < 8) continue;
      // 框上拆下来的一块像不像印刷的字母（见上）
      const letterOnFrame = (b: Box, neighbours: Box[]) => {
        const ht = b.y1 - b.y0;
        if (ht < 0.5 * hMed || ht > 1.8 * hLetter || b.x1 - b.x0 > 5 * hLetter) return false;
        // 立在横线上的细竖条（填写栏两头的短竖线，"line 8a"后面那一道）不是字母
        if (b.x1 - b.x0 < 0.4 * hLetter && ht > 1.2 * hLetter) return false;
        return neighbours.find((g) => {
          if (g === b || Math.min(g.y1, b.y1) - Math.max(g.y0, b.y0) < 0.4 * Math.min(ht, g.y1 - g.y0)) return false;
          // 不伸出这一行的上下沿（升部、括号高出半个字高以内，降部低出七成字高以内）：碰着横线的手写比印刷字高、上下参差
          const band = bandOf.get(g);
          if (!band || b.y0 < band[0] - 0.5 * hLetter || b.y1 > band[1] + 0.7 * hLetter) return false;
          const gap = Math.max(g.x0 - b.x1, b.x0 - g.x1);
          if (gap > hLetter || g.y1 - g.y0 > 1.8 * hLetter) return false;
          // 中间不隔着竖线：两者之间的空当里，没有一列在两者上下重合的那几行里八成以上有墨迹（格子里的行号"8b"左边是格子的
          // 竖边，只有一个字高多，不算长竖段）
          const [l, r] = g.x1 <= b.x0 ? [g, b] : [b, g];
          const c0 = Math.ceil((l.x1 - box.x0) / ux), c1 = Math.floor((r.x0 - box.x0) / ux) - 1;
          const r0 = Math.floor((Math.max(g.y0, b.y0) - box.y0) / uy), r1 = Math.ceil((Math.min(g.y1, b.y1) - box.y0) / uy) - 1;
          for (let c = Math.max(0, c0); c <= Math.min(gw - 1, c1); c++) {
            let n = 0;
            for (let rr = Math.max(0, r0); rr <= Math.min(gh - 1, r1); rr++) if (label[rr * gw + c]) n++;
            if (r1 >= r0 && n >= 0.8 * (r1 - r0 + 1)) return false;
          }
          return true;
        });
      };
      // 其余的格子按 8 邻接连通，各成一个连通块
      const seen = new Uint8Array(cw * ch), stack: number[] = [];
      const take = (cells: number[]) => {
        const nc = { c0: gw, r0: gh, c1: -1, r1: -1, n: 0 }, id = comps.length + 1;
        if (id > 65535) return;
        for (const k of cells) {
          const rr = (k / cw) | 0, cc = k - rr * cw, R = rr + cp.r0, C = cc + cp.c0;
          label[R * gw + C] = id;
          nc.n++; nc.c0 = Math.min(nc.c0, C); nc.c1 = Math.max(nc.c1, C); nc.r0 = Math.min(nc.r0, R); nc.r1 = Math.max(nc.r1, R);
        }
        comps.push(nc);
        if (frame) { cp.n -= nc.n; it.n -= nc.n; onFrame.add(id); }
        const b = { x0: box.x0 + nc.c0 * ux, y0: box.y0 + nc.r0 * uy, x1: box.x0 + (nc.c1 + 1) * ux, y1: box.y0 + (nc.r1 + 1) * uy };
        if (b.x1 - b.x0 < 1.3 && b.y1 - b.y0 < 1.3) return;
        extra.push({ ...b, kind: b.x1 - b.x0 > 30 || b.y1 - b.y0 > 30 ? "graphic" : "glyph", n: nc.n, id });
      };
      const held: Array<{ cells: number[]; piece: Box }> = [];
      for (let r = 0; r < ch; r++) for (let c = 0; c < cw; c++) {
        const k0 = r * cw + c;
        if (seen[k0] || ruled[k0] || label[(r + cp.r0) * gw + c + cp.c0] !== it.id) continue;
        const cells: number[] = [];
        seen[k0] = 1; stack.push(k0);
        while (stack.length) {
          const k = stack.pop()!, rr = (k / cw) | 0, cc = k - rr * cw;
          cells.push(k);
          for (let dr = -1; dr <= 1; dr++) for (let dc = -1; dc <= 1; dc++) {
            const r2 = rr + dr, c2 = cc + dc;
            if (r2 < 0 || r2 >= ch || c2 < 0 || c2 >= cw) continue;
            const k2 = r2 * cw + c2;
            if (seen[k2] || ruled[k2] || label[(r2 + cp.r0) * gw + c2 + cp.c0] !== it.id) continue;
            seen[k2] = 1; stack.push(k2);
          }
        }
        // 线的两头、台阶处没够长的一小截（不到半个字高）还是线
        const rs = cells.map((k) => (k / cw) | 0);
        if ((Math.max(...rs) - Math.min(...rs) + 1) * uy <= 0.45 * hMed) {
          for (const k of cells) ruled[k] = 1;
          ruleCells += cells.length;
          continue;
        }
        if (!frame) { take(cells); continue; }
        // 碰着竖线的（框的圆角、格子里的行号、"HERE"一列竖排的字母）不是：字只是降部、升部顶着横线。
        // 只碰着竖线、不碰横线的，是贴着栏边起头的一个词（表头"lived in your home"的"lived"）：它另一边紧挨着（四成字高以内）
        // 下沿相齐的印刷字，就是这一行的字
        let touchV = false, touchH = false;
        for (const k of cells) {
          const rr = (k / cw) | 0, cc = k - rr * cw;
          for (let dr = -1; dr <= 1; dr++) for (let dc = -1; dc <= 1; dc++) {
            const r2 = rr + dr, c2 = cc + dc;
            if (r2 < 0 || r2 >= ch || c2 < 0 || c2 >= cw) continue;
            const q = r2 * cw + c2;
            if (vruled[q]) touchV = true; else if (ruled[q]) touchH = true;
          }
          if (touchV && touchH) break;
        }
        const cs = cells.map((k) => k % cw);
        const piece = { x0: box.x0 + (Math.min(...cs) + cp.c0) * ux, y0: box.y0 + (Math.min(...rs) + cp.r0) * uy,
          x1: box.x0 + (Math.max(...cs) + cp.c0 + 1) * ux, y1: box.y0 + (Math.max(...rs) + cp.r0 + 1) * uy };
        if (touchV) {
          const ht = piece.y1 - piece.y0;
          if (touchH || ht < 0.5 * hMed || ht > 1.3 * hLetter || piece.x1 - piece.x0 < hLetter) continue;
          const word = kept.some((g) => g.kind === "glyph" && g.y1 - g.y0 >= 0.5 * hMed && g.y1 - g.y0 <= 1.3 * hLetter &&
            g.x0 >= piece.x1 - 0.5 && g.x0 - piece.x1 <= 0.4 * hLetter && Math.abs(g.y1 - piece.y1) <= 0.25 * hLetter);
          if (word) take(cells);
          continue;
        }
        held.push({ cells, piece });
      }
      // 框上拆下来的字一个挨一个（"). (See page"）：挨着已认作字母的一块的也是
      if (frame) {
        // 一行里没连成三个的字形（左右的字母都粘在框上："Qualifying widow(er)"只剩"w"）挨着认出来的字，也归这一行，再往下找
        const m = hLetter;
        const loose: Box[] = kept.filter((g) => g.kind === "glyph" && !bandOf.has(g) && g.y1 - g.y0 >= 0.5 * hMed && g.y1 - g.y0 <= 1.4 * hLetter &&
          g.x1 >= it.x0 - m && g.x0 <= it.x1 + m && g.y1 >= it.y0 - m && g.y0 <= it.y1 + m);
        // 挨着连在同一个框上的手写（比一个字高的一成八还高的一块）的不拆：手写借横线连着标签（1040 表第 2 页"salesman"连着
        // 下面的"Preparer's social security no."），按碰着手写的标签处理（1.4.13），拆下来一半字头留在底图上
        const allHeld = [...held];
        const inked = held.filter((hd) => hd.piece.y1 - hd.piece.y0 > 1.8 * hLetter);
        const byHand = (b: Box) => inked.some((hd) => hd.piece.x0 <= b.x1 + hLetter && hd.piece.x1 >= b.x0 - hLetter &&
          hd.piece.y0 <= b.y1 + 1.5 * hLetter && hd.piece.y1 >= b.y0 - 1.5 * hLetter);
        for (let i = held.length - 1; i >= 0; i--) if (byHand(held[i].piece)) held.splice(i, 1);
        const near: Box[] = [...printedGlyphs], taken = new Set<(typeof held)[number]>(), banded = new Set<Box>();
        for (let grew = true; grew;) {
          grew = false;
          for (const hd of held) {
            if (taken.has(hd)) continue;
            const by = letterOnFrame(hd.piece, near);
            if (!by) continue;
            taken.add(hd); near.push(hd.piece); bandOf.set(hd.piece, bandOf.get(by)!); grew = true;
          }
          for (const g of loose) {
            if (banded.has(g)) continue;
            const by = letterOnFrame(g, near);
            if (!by) continue;
            banded.add(g); near.push(g); bandOf.set(g, bandOf.get(by)!); grew = true;
          }
        }
        for (const g of banded) bandOf.delete(g);
        for (const hd of held) if (taken.has(hd)) take(hd.cells);
        // 没认成字母、比印刷字高（一个字高的一成二以上）、又不是细细一道竖线头的一笔，是框上的手写（印刷字大小的一块是没认出来的
        // 字母，Schedule C 格顶上碰着横线的标签"Name"）
        for (const hd of allHeld) {
          if (taken.has(hd)) continue;
          const pc = hd.piece;
          if (pc.y1 - pc.y0 >= 1.2 * hLetter && pc.x1 - pc.x0 >= 0.3 * hLetter) frameHand.push(pc);
        }
      }
      // 剩下的是线：外接框缩到线的格子（框留着没拆下来的阴影、手写，外接框不动）
      if (frame) continue;
      let c0 = gw, c1 = -1, r0 = gh, r1 = -1;
      for (let r = 0; r < ch; r++) for (let c = 0; c < cw; c++) if (ruled[r * cw + c]) { c0 = Math.min(c0, c + cp.c0); c1 = Math.max(c1, c + cp.c0); r0 = Math.min(r0, r + cp.r0); r1 = Math.max(r1, r + cp.r0); }
      cp.c0 = c0; cp.c1 = c1; cp.r0 = r0; cp.r1 = r1; cp.n = ruleCells;
      it.x0 = box.x0 + c0 * ux; it.x1 = box.x0 + (c1 + 1) * ux; it.y0 = box.y0 + r0 * uy; it.y1 = box.y0 + (r1 + 1) * uy; it.n = ruleCells;
    }
    kept.push(...extra);
    components = comps.length;
  }
  // 碰着字的方框（勾选框）：上一行的字母、括号伸下来碰着框角（第 34 行"line 26)."的")"顶着下一行"check here ▶ ☐"的框，
  // 2026-12-04 会话 b5230d7c），"6)"和框是一个连通块，比字高出一截，按"手写的大字"自成一块："line 2"留在说明里，"6)."与框
  // 另成一块，译文拆成"见附表A第2"和"6行）"两处，后一处竖着堆在格里。表单页上把这样的连通块拆开：块里找出一个方框，框里的
  // 格子仍是框，框外的格子按连通重新编号，各自是字。方框：上下两道一样宽的横边、左右两道竖边、四个角是直角、框里空着（可以有
  // 打的勾），大小与本页单独的勾选框相同（三个以上，宽高各在中位数的八成到一倍二五之间）：手写的 0、8 的圈，粗体方正的 o
  // 都不是
  if (formPage) {
    const extra: typeof kept = [];
    const minLen = Math.max(3, Math.ceil((0.7 * hLetter) / ux)), maxLen = Math.floor((2.5 * hLetter) / ux);
    const tol = Math.max(2, Math.round((0.25 * hLetter) / ux)), side = Math.max(1, Math.round((0.3 * hLetter) / ux));
    type Rect = { r0: number; r1: number; c0: number; c1: number; ink: number };
    // 方框：上下两道一样宽的横边、左右两道竖边，四个角是直角；框里（去掉四边的粗细）占框的一半以上，ink 是框里墨迹的占比
    const rectIn = (it: { id: number }, cp: { c0: number; r0: number; c1: number; r1: number }): Rect | undefined => {
      const cw = cp.c1 - cp.c0 + 1, ch = cp.r1 - cp.r0 + 1;
      const on = (r: number, c: number) => r >= 0 && r < ch && c >= 0 && c < cw && label[(r + cp.r0) * gw + c + cp.c0] === it.id;
      const runs: Array<{ r: number; a: number; b: number }> = [];
      for (let r = 0; r < ch; r++) {
        for (let c = 0; c < cw;) {
          if (!on(r, c)) { c++; continue; }
          let e = c;
          while (e < cw && on(r, e)) e++;
          if (e - c >= minLen && e - c <= maxLen) runs.push({ r, a: c, b: e - 1 });
          c = e;
        }
      }
      const corner = (r: number, c: number) => {
        for (let dr = -1; dr <= 1; dr++) for (let dc = -1; dc <= 1; dc++) if (on(r + dr, c + dc)) return true;
        return false;
      };
      let rect: Rect | undefined;
      for (const top of runs) {
        for (const bot of runs) {
          const tall = (bot.r - top.r) * uy;
          if (bot.r <= top.r || tall < 0.9 * hLetter || tall > 2.2 * hLetter) continue;
          if (Math.abs(top.a - bot.a) > tol || Math.abs(top.b - bot.b) > tol) continue;
          const c0 = Math.min(top.a, bot.a), c1 = Math.max(top.b, bot.b), wide = (c1 - c0 + 1) * ux;
          if (tall < 0.6 * wide || tall > 1.6 * wide) continue;
          if (rect && (c1 - c0) * (bot.r - top.r) <= (rect.c1 - rect.c0) * (rect.r1 - rect.r0)) continue;
          if (!(corner(top.r, c0) && corner(top.r, c1) && corner(bot.r, c0) && corner(bot.r, c1))) continue;
          const rows = bot.r - top.r + 1, cols = c1 - c0 + 1;
          const rowFull = (r: number) => { let n = 0; for (let c = c0; c <= c1; c++) if (on(r, c)) n++; return n >= 0.8 * cols; };
          const colFull = (c: number) => { let n = 0; for (let r = top.r; r <= bot.r; r++) if (on(r, c)) n++; return n >= 0.8 * rows; };
          let t0 = 0, t1 = 0, l0 = 0, l1 = 0;
          while (t0 < rows && rowFull(top.r + t0)) t0++;
          while (t1 < rows && rowFull(bot.r - t1)) t1++;
          while (l0 < cols && colFull(c0 + l0)) l0++;
          while (l1 < cols && colFull(c1 - l1)) l1++;
          if (!t0 || !t1 || !l0 || !l1) continue;
          const ir = rows - t0 - t1, ic = cols - l0 - l1;
          if (ir <= 0 || ic <= 0 || ir * ic < 0.45 * rows * cols) continue;
          let inner = 0;
          for (let r = top.r + t0; r <= bot.r - t1; r++) for (let c = c0 + l0; c <= c1 - l1; c++) if (on(r, c)) inner++;
          rect = { r0: top.r, r1: bot.r, c0, c1, ink: inner / (ir * ic) };
        }
      }
      if (!rect) return undefined;
      // 框边的外沿：横段没量到的边（框角圆了一点、边粗了一两格）也是框，外接到半数以上的行、列都有墨迹为止
      const R = rect;
      const colShare = (c: number) => { let n = 0; for (let r = R.r0; r <= R.r1; r++) if (on(r, c)) n++; return n / (R.r1 - R.r0 + 1); };
      const rowShare = (r: number) => { let n = 0; for (let c = R.c0; c <= R.c1; c++) if (on(r, c)) n++; return n / (R.c1 - R.c0 + 1); };
      while (R.c0 > 0 && colShare(R.c0 - 1) >= 0.5) R.c0--;
      while (R.c1 < cw - 1 && colShare(R.c1 + 1) >= 0.5) R.c1++;
      while (R.r0 > 0 && rowShare(R.r0 - 1) >= 0.5) R.r0--;
      while (R.r1 < ch - 1 && rowShare(R.r1 + 1) >= 0.5) R.r1++;
      return R;
    };
    // 本页单独的空勾选框：整个连通块就是一个方框，框里空着
    const sizes: Array<{ w: number; h: number }> = [];
    for (const it of kept) {
      const ht = it.y1 - it.y0, wd = it.x1 - it.x0;
      if (ht < 0.9 * hLetter || ht > 2.4 * hLetter || wd < 0.6 * hLetter || wd > 2.6 * hLetter) continue;
      const cp = comps[it.id - 1];
      const R = cp && rectIn(it, cp);
      if (!R || R.ink > 0.1 || R.r0 > 1 || R.c0 > 1 || R.r1 < cp.r1 - cp.r0 - 1 || R.c1 < cp.c1 - cp.c0 - 1) continue;
      sizes.push({ w: (R.c1 - R.c0 + 1) * ux, h: (R.r1 - R.r0 + 1) * uy });
    }
    const boxW = median(sizes.map((v) => v.w)), boxH = median(sizes.map((v) => v.h));
    for (const it of sizes.length >= 3 ? kept : []) {
      const ht = it.y1 - it.y0, wd = it.x1 - it.x0;
      // 连着字的框比框高出一截（框加上碰着它的一个字，不过两个半框高、四个框宽）
      if ((ht < 1.15 * boxH && wd < 1.3 * boxW) || ht > 2.5 * boxH || wd < 0.8 * boxW || wd > 4 * boxW) continue;
      const cp = comps[it.id - 1];
      if (!cp) continue;
      const rect = rectIn(it, cp);
      if (!rect || rect.ink > 0.5) continue;
      const rw = (rect.c1 - rect.c0 + 1) * ux, rh = (rect.r1 - rect.r0 + 1) * uy;
      if (rw < 0.8 * boxW || rw > 1.25 * boxW || rh < 0.8 * boxH || rh > 1.25 * boxH) continue;
      const cw = cp.c1 - cp.c0 + 1, ch = cp.r1 - cp.r0 + 1;
      const on = (r: number, c: number) => label[(r + cp.r0) * gw + c + cp.c0] === it.id;
      const inBox = (r: number, c: number) => r >= rect.r0 - 1 && r <= rect.r1 + 1 && c >= rect.c0 - 1 && c <= rect.c1 + 1;
      // 框外要有像样的一笔（半个字高以上），又不比框高（印刷的括号、字母比勾选框矮；手写的大字连着的方正一笔不拆）
      let o0 = ch, o1 = -1, q0 = cw, q1 = -1;
      for (let r = 0; r < ch; r++) for (let c = 0; c < cw; c++) if (on(r, c) && !inBox(r, c)) { o0 = Math.min(o0, r); o1 = Math.max(o1, r); q0 = Math.min(q0, c); q1 = Math.max(q1, c); }
      if (o1 < 0 || ((o1 - o0 + 1) * uy < 0.5 * hMed && (q1 - q0 + 1) * ux < 0.5 * hMed) || (o1 - o0 + 1) * uy > 1.1 * rh) continue;
      const seen = new Uint8Array(cw * ch), stack: number[] = [];
      let boxCells = 0;
      for (let r = 0; r < ch; r++) for (let c = 0; c < cw; c++) if (on(r, c) && inBox(r, c)) boxCells++;
      for (let r = 0; r < ch; r++) for (let c = 0; c < cw; c++) {
        const k0 = r * cw + c;
        if (seen[k0] || !on(r, c) || inBox(r, c)) continue;
        const id = comps.length + 1, cells: number[] = [];
        if (id > 65535) break;
        seen[k0] = 1; stack.push(k0);
        while (stack.length) {
          const k = stack.pop()!, rr = (k / cw) | 0, cc = k - rr * cw;
          cells.push(k);
          for (let dr = -1; dr <= 1; dr++) for (let dc = -1; dc <= 1; dc++) {
            const r2 = rr + dr, c2 = cc + dc;
            if (r2 < 0 || r2 >= ch || c2 < 0 || c2 >= cw) continue;
            const k2 = r2 * cw + c2;
            if (seen[k2] || !on(r2, c2) || inBox(r2, c2)) continue;
            seen[k2] = 1; stack.push(k2);
          }
        }
        // 框边外挂着的一两格（扫描的毛刺）仍归框
        if (cells.length < 3) { boxCells += cells.length; continue; }
        const nc = { c0: gw, r0: gh, c1: -1, r1: -1, n: 0 };
        for (const k of cells) {
          const rr = (k / cw) | 0, cc = k - rr * cw, R = rr + cp.r0, C = cc + cp.c0;
          label[R * gw + C] = id;
          nc.n++; nc.c0 = Math.min(nc.c0, C); nc.c1 = Math.max(nc.c1, C); nc.r0 = Math.min(nc.r0, R); nc.r1 = Math.max(nc.r1, R);
        }
        comps.push(nc);
        const b = { x0: box.x0 + nc.c0 * ux, y0: box.y0 + nc.r0 * uy, x1: box.x0 + (nc.c1 + 1) * ux, y1: box.y0 + (nc.r1 + 1) * uy };
        extra.push({ ...b, kind: b.x1 - b.x0 > 30 || b.y1 - b.y0 > 30 ? "graphic" : "glyph", n: nc.n, id });
      }
      // 剩下的是框：外接框缩到框的格子
      let c0 = gw, c1 = -1, r0 = gh, r1 = -1;
      for (let r = 0; r < ch; r++) for (let c = 0; c < cw; c++) if (on(r, c)) { c0 = Math.min(c0, c + cp.c0); c1 = Math.max(c1, c + cp.c0); r0 = Math.min(r0, r + cp.r0); r1 = Math.max(r1, r + cp.r0); }
      if (c1 < 0) continue;
      cp.c0 = c0; cp.c1 = c1; cp.r0 = r0; cp.r1 = r1; cp.n = boxCells;
      it.x0 = box.x0 + c0 * ux; it.x1 = box.x0 + (c1 + 1) * ux; it.y0 = box.y0 + r0 * uy; it.y1 = box.y0 + (r1 + 1) * uy; it.n = boxCells;
      it.kind = it.x1 - it.x0 > 30 || it.y1 - it.y0 > 30 ? "graphic" : "glyph";
    }
    kept.push(...extra);
    components = comps.length;
  }
  // 粘连成一片的一行字（全大写的小标题 SUMMARY OF THE INVENTION 字母挨着，连成一个 135 pt 宽的连通块）也是字：
  // 矮（不到 1.8 个字高）、扁（宽是高的两倍以上）、墨迹稀（实心的横条不算）。附图里的扁零件（极板、栅网）在附图的范围里，不受影响
  const cell = (it: Box) => Math.max(1, ((it.x1 - it.x0) * (it.y1 - it.y0)) / (bw / (w / f)) / (bh / (h / f)));
  // 扫描略歪的粗横线（表格的分隔线，1–3 pt 粗、几百 pt 长）：外接框被倾斜撑高到字高上下，墨迹又稀，按上面的条件算成了"粘连的字"，
  // 自成一块，换成译文时连线带框一起抹掉（2026-12-04 会话 652d3ac2，1988 年 1040 表第 2 页：第 40 行下、"Check ▶"上的两道粗线
  // 没了，"Check"一行的块被这道线撑到 16 pt）。认法：比十个字高还长，几乎每一列都有墨迹，每列的墨迹却只占外接框高度的一小段
  // （字的竖笔从上到下占满字高）
  const ruleLike = (it: Box & { id: number }) => {
    if (it.x1 - it.x0 < 10 * hLetter) return false;
    if (it.y1 - it.y0 <= 0.45 * hMed) return true;
    const cp = comps[it.id - 1];
    if (!cp) return false;
    const rows = cp.r1 - cp.r0 + 1, counts: number[] = [];
    for (let c = cp.c0; c <= cp.c1; c++) {
      let n = 0;
      for (let r = cp.r0; r <= cp.r1; r++) if (label[r * gw + c] === it.id) n++;
      counts.push(n);
    }
    const inked = counts.filter((n) => n > 0).sort((a, b) => a - b);
    if (inked.length < 0.9 * counts.length) return false;
    return inked[Math.floor(0.9 * (inked.length - 1))] <= 0.7 * rows;
  };
  // 表单页上粗体、字挨字粘成一片的词（第 64 行的"stimated"，墨迹占外接框六成多）：不比一般的字高、扁的，也是字
  const textLike = (it: Box & { kind: string; n: number; id?: number }) => it.kind === "graphic" && it.y1 - it.y0 <= 1.8 * hLetter && it.x1 - it.x0 >= 2 * (it.y1 - it.y0) &&
    (it.n / cell(it) <= 0.6 || (formPage && it.y1 - it.y0 <= 1.3 * hLetter && it.n / cell(it) <= 0.8)) &&
    !(formPage && it.id !== undefined && ruleLike(it as Box & { id: number }));
  // 条码的竖条、竖线的碎段：又高又细，不是字（留在底图上）
  const bar = (it: Box) => it.y1 - it.y0 >= 2.5 * hMed && it.y1 - it.y0 >= 4 * (it.x1 - it.x0);
  const px = (x: number) => Math.round(((x - box.x0) / bw) * w), py = (y: number) => Math.round(((y - box.y0) / bh) * h);
  const dark = (c: number, r: number) => c >= 0 && c < w && r >= 0 && r < h && data[r * w + c] < 128;
  // 带下划线的字：下划线把碰到它的下伸字母、括号连成一个扁长的连通块（图 8 表里的"13.8" plasma … (Prior Art)"，括号从升部
  // 伸到下划线，块高是字高的两倍多）。按 textLike 的 1.8 倍字高算不是字，留在底图上：块图里少了 p 和括号，块图白底又把底图上的
  // 这几个字盖住，换成译文后它们和下划线一起露出来（2026-11-27）。认法：不到 3 个字高、宽是高的 4 倍以上、墨迹稀，
  // 底部三分之一里几乎每一列都有墨迹（下划线；扫描略歪，一条 330 pt 长的线跨好几行像素，不按某一行横贯来认）。
  // 表格线带着碰到它的字母也是这个样子，挂到行上时再看宽度合不合（见下）
  const underlined = (it: Box & { kind: string; n: number }) => {
    const ht = it.y1 - it.y0;
    if (it.kind !== "graphic" || ht > 3 * hMed || it.x1 - it.x0 < 4 * ht || it.n / cell(it) > 0.35) return false;
    const c0 = px(it.x0), c1 = px(it.x1) - 1, r0 = py(it.y1 - ht / 3), r1 = py(it.y1) - 1;
    let n = 0;
    for (let c = c0; c <= c1; c++) for (let r = r0; r <= r1; r++) if (dark(c, r)) { n++; break; }
    return n >= 0.85 * (c1 - c0 + 1);
  };
  const lined = new Set(kept.filter((it) => underlined(it) && !(formPage && ruleLike(it))));
  // 粘连成一片、上有升部下有降部的一个词（“undertakings”里的“ertaking”：k 的升部到 g 的降部 11.5 pt，比 1.8 个字高
  // 高一点）：按 textLike 算不是字，留在底图上，块图里缺了这个词，块图的白底又把底图上的它盖住（2026-11-30 股东协议
  // 第 21 页 12.3 但书：成品里“und        s”，这一块没被译出来）。左右都有同一行的字、不到 2.6 个字高、
  // 宽是高的 1.5 倍以上、墨迹稀的，也是字
  const near = Math.max(4, Math.min(14, 1.6 * hMed));
  const glyphList = kept.filter((g) => g.kind === "glyph");
  const sameLine = (g: Box, it: Box) => Math.min(g.y1, it.y1) - Math.max(g.y0, it.y0) >= 0.5 * (g.y1 - g.y0) && g.y1 - g.y0 >= 0.3 * hMed;
  // 左右各有一个同一行的字，这个词夹在同一行的字高之间：上沿不高过这一行最高的字（升部、大写）三分之一个字高，下沿不低过
  // 这一行的基线（各字下沿的中位数）0.6 个字高（降部）。手写的签名（“in the presence of: Huang Xiaojing”）比旁边的字高得多，
  // 照旧留在底图上
  const flanked = (it: Box & { kind: string; n: number }) => {
    if (it.kind !== "graphic" || textLike(it) || lined.has(it as any) || it.y1 - it.y0 > 2.6 * hLetter || it.x1 - it.x0 < 1.5 * (it.y1 - it.y0) || it.n / cell(it) > 0.6) return false;
    const mates = glyphList.filter((g) => sameLine(g, it) && g.x1 > it.x0 - 6 * hLetter && g.x0 < it.x1 + 6 * hLetter);
    // 两端对齐的行词距拉得大：左右的字在两个半字高以内
    const reach = Math.max(near, 2.5 * hLetter);
    const left = mates.some((g) => g.x1 <= it.x0 + 1 && it.x0 - g.x1 <= reach), right = mates.some((g) => g.x0 >= it.x1 - 1 && g.x0 - it.x1 <= reach);
    if (!left || !right) return false;
    const bottoms = mates.map((g) => g.y1).sort((a, b) => a - b), baseline = bottoms[Math.floor(bottoms.length / 2)];
    return it.y0 >= Math.min(...mates.map((g) => g.y0)) - 0.35 * hLetter && it.y1 <= baseline + 0.6 * hLetter;
  };
  const words = new Set(kept.filter((it) => flanked(it)));
  // 手写的签名、批注：连笔的大笔画是图形块，断开的小笔画（i 上的点、单独的一个字母）大小像字形，会排进旁边那行印刷字的块里，
  // 块换成译文时连同底图上的这几笔一起抹掉，签名缺了一块（2026-11-30 股东协议签署页“in the presence of: Huang Xiaojing”）。
  // 笔画：比字高、墨迹稀、框里没几个字形的图形块；落在它的外接框里（左右、上下宽出半个字高）的字形算它的一部分，留在底图上
  const strokes = kept.filter((it) => it.kind === "graphic" && !textLike(it) && !lined.has(it as any) && !words.has(it as any) && !bar(it) &&
    it.y1 - it.y0 >= 1.4 * hLetter && it.x1 - it.x0 >= 3 * hLetter && it.n / cell(it) <= 0.35);
  const glyphsIn = (s: Box, m: number) => glyphList.filter((g) => (g.x0 + g.x1) / 2 >= s.x0 - m && (g.x0 + g.x1) / 2 <= s.x1 + m && (g.y0 + g.y1) / 2 >= s.y0 - m && (g.y0 + g.y1) / 2 <= s.y1 + m);
  // 没有连笔大笔画的签名（2026-12-01 复测，股东协议第 24 页第 4 位见证人“Huang Xiaojing”）：签名断成六七个字形大小的
  // 连通块，每块 1.6–3.4 个字高，没有一块够得上上面的“笔画”，整个签名进了“in the presence of:”那一块和一个 36.5 pt 的
  // 单行块，换成译文时底图上的笔画全被抹掉（该区黑像素 24,998 → 0），译文里只剩“〔签名：无法辨认〕”。
  // 认法：高于 1.6 个字高的字形，左右相距不超过两个字高（连笔签名里字母组之间常空出将近两个字高）、上下重合三成以上（同一行；
  // 上下两行的字下沿自然不齐，不能连成一簇：股东协议第 18、22 页、专利第 16、19、21 页的正文行）的连成一簇；簇里至少 3 个，或 2 个且簇高 2.5 个字高以上；簇里这些字形的
  // 下沿参差（最高、最低的下沿相差这些字形中位高度的一半以上）。大号的印刷字（标题、封面）下沿在一条线上，只有降部字母
  // 低出字号的四分之一左右，不算。这样的簇按笔画处理，下面的印刷行保护、挨着的小笔画照旧适用
  // 两块之间隔着签名里的小笔画（“ua”）时，只要小笔画一个挨一个（相距不超过 0.6 个字高）接得上，隔开四个字高以内也连成一簇
  const bridged = (a: Box, b: Box) => {
    const [l, r] = a.x1 <= b.x0 ? [a, b] : [b, a];
    if (r.x0 - l.x1 > 4 * hLetter) return false;
    const y0 = Math.max(l.y0, r.y0) - 0.5 * hLetter, y1 = Math.min(l.y1, r.y1) + 0.5 * hLetter;
    let cursor = l.x1;
    for (const m of glyphList.filter((m) => m.x1 > l.x1 && m.x0 < r.x0 && Math.min(m.y1, y1) - Math.max(m.y0, y0) >= 0.3 * (m.y1 - m.y0)).sort((x, y) => x.x0 - y.x0)) {
      if (m.x0 - cursor > 0.6 * hLetter) break;
      cursor = Math.max(cursor, m.x1);
    }
    return r.x0 - cursor <= 0.6 * hLetter;
  };
  // 表单页上下两行的印刷字母粘成的一个字形（"If you / a W-2"的"yo"连着"W"，"page / Instructions"的"pa"连着"I"，大号标题里
  // "Adjustments / to Income"的"j"连着"I"）：左右半个字高以内，上沿对着一个字形的上沿、下沿对着另一个字形的下沿，两个字形
  // 一上一下（都是印刷字的大小）。比字高出一倍，又与上下两行的字下沿各差一行，会被当成手写：不进手写的簇，印刷行照样连得上
  const stackMemo = new Map<Box, boolean>();
  const stackGlyph = (it: Box & { kind: string }) => {
    if (!formPage || it.kind !== "glyph" || it.y1 - it.y0 < 1.4 * hLetter || it.y1 - it.y0 > 4 * hLetter) return false;
    const known = stackMemo.get(it);
    if (known !== undefined) return known;
    // 上下两个字形都是一行印刷字里的（字高一个半字高以内，左右一个半字高以内另有一个下沿齐的同样大小的字形）：手写的名字
    // 碰巧与上面印刷标签的字上沿对齐的（1040 表第 1 页的"Hiram"），下面没有这样一行，不算
    const printedSize = (g: Box) => !bar(g) && g.y1 - g.y0 >= 0.5 * hMed && g.y1 - g.y0 <= 1.6 * hLetter;
    const inRun = (g: Box) => glyphList.some((q) => q !== g && q !== it && printedSize(q) && Math.abs(q.y1 - g.y1) <= 0.25 * hLetter &&
      Math.max(q.x0 - g.x1, g.x0 - q.x1) <= 1.5 * hLetter);
    const side = glyphList.filter((g) => g !== it && printedSize(g) && Math.max(g.x0 - it.x1, it.x0 - g.x1) <= 0.5 * hLetter);
    const tol = 0.4 * hLetter;
    const up = side.find((g) => Math.abs(g.y0 - it.y0) <= tol && g.y1 <= it.y0 + 0.6 * (it.y1 - it.y0) && inRun(g));
    const res = !!up && side.some((g) => Math.abs(g.y1 - it.y1) <= tol && g.y0 >= up.y1 - tol && inRun(g));
    stackMemo.set(it, res);
    return res;
  };
  const embedded = (g: Box) => glyphList.some((p) => p !== g && !bar(p) && p.y1 - p.y0 >= 0.5 * hMed && p.y1 - p.y0 <= 1.3 * hLetter &&
    Math.max(p.x0 - g.x1, g.x0 - p.x1) <= 0.5 * hLetter && Math.min(p.y1, g.y1) > Math.max(p.y0, g.y0) &&
    (Math.abs(p.y1 - g.y1) <= 0.4 * hLetter || Math.abs(p.y0 - g.y0) <= 0.4 * hLetter));
  const handClusters: Array<typeof glyphList> = [];
  for (const g of glyphList.filter((g) => g.y1 - g.y0 >= 1.6 * hLetter && g.y1 - g.y0 <= 6 * hLetter && !stackGlyph(g))) {
    const hit = handClusters.filter((c) => c.some((o) => Math.min(g.y1, o.y1) - Math.max(g.y0, o.y0) >= 0.3 * Math.min(g.y1 - g.y0, o.y1 - o.y0) &&
      ((g.x0 <= o.x1 + 2 * hLetter && g.x1 >= o.x0 - 2 * hLetter) || bridged(g, o))));
    for (const c of hit) handClusters.splice(handClusters.indexOf(c), 1);
    handClusters.push([...hit.flat(), g]);
  }
  const handwriting: Box[] = handClusters.flatMap((c) => {
    const b = { x0: Math.min(...c.map((g) => g.x0)), y0: Math.min(...c.map((g) => g.y0)), x1: Math.max(...c.map((g) => g.x1)), y1: Math.max(...c.map((g) => g.y1)) };
    if (c.length < 2 || (c.length < 3 && b.y1 - b.y0 < 2.5 * hLetter)) return [];
    // 表单页：下沿参差只看不是细长竖条的字形。大号粗体的分节标题上下两行粘着一笔（"Adjustments / to Income"的"j"连着下一行
    // 的"I"，21 pt 高的一条），与"Ad"两个字形下沿差一行，整个标题被当成手写，留在底图上没译（2026-12-06 会话 1fd6a0a8）
    const cc = formPage ? c.filter((g) => !bar(g)) : c;
    if (cc.length < 2) return [];
    // 表单页：簇里每个字形都嵌在印刷行里（左右半个字高以内挨着一个印刷字大小的字形，上沿或下沿与它对齐）的不是手写：
    // 小号粗体的几行字上下粘连（"a W-2, see / page 6 of / Instructions."），粘成的几个字形各高出一倍、下沿参差
    if (formPage && c.every((g) => embedded(g))) return [];
    const hs = cc.map((g) => g.y1 - g.y0).sort((x, y) => x - y), bottoms = cc.map((g) => g.y1);
    return Math.max(...bottoms) - Math.min(...bottoms) >= 0.5 * hs[Math.floor(hs.length / 2)] ? [b] : [];
  });
  // 表单页上的手写（1.4.16）。1988 年 Form 4562（2026-12-07 会话 0fa90e58）：
  // - 填在标签下面的手写碰着标签的字（"Name(s) as shown on return"下面的"Odessa D. and Piedmont H."，"Business or activity"
  //   下面的"Helicopter"），标签的几个字母与手写的字连成一个字形：上沿与标签一行印刷字的上沿齐，下沿伸到标签下面一个字高
  //   以下（fused）。字形下沿参差不够，没算手写，这几个字形连同标签成了一块，译文盖掉了手写的姓名。按手写（签名）处理：
  //   留在底图上，标签剩下的字照碰着手写的标签补全（rescued、touched "label"），底图上只去掉标签那一行；
  // - 格里手写的字有的借格线连在表格框上（留在底图上，见 frameHand），断开的几个字母（"breeDing"的一个 e，"5415.18"的 5，
  //   "169"的 16）大小像印刷字，进了旁边的印刷行或自成一块，换成译文。同一行上左右相隔两个半字高以内的框上手写连成一片，
  //   片里、片旁（六成字高以内、上下重合一半以上）不在印刷行里的字形也是手写
  // 印刷字大小、与左右一个半字高以内另一个印刷字大小的字形上沿（或下沿）齐的字形：一行印刷字里的字
  const printSized = (p: Box) => !bar(p) && p.y1 - p.y0 >= 0.5 * hMed && p.y1 - p.y0 <= 1.3 * hLetter;
  // 左右三个字高以内与它下沿齐（四分之一个字高以内）的印刷字大小的字形有几个
  const printMates = (p: Box) => glyphList.filter((q) => q !== p && printSized(q) && Math.abs(q.y1 - p.y1) <= 0.25 * hLetter &&
    Math.max(q.x0 - p.x1, p.x0 - q.x1) <= 3 * hLetter).length;
  const inPrintRow = (p: Box, edge: "y0" | "y1") => glyphList.some((q) => q !== p && printSized(q) && Math.abs(q[edge] - p[edge]) <= 0.25 * hLetter &&
    Math.max(q.x0 - p.x1, p.x0 - q.x1) <= 1.5 * hLetter);
  const partners = new Map<Box, Box[]>();
  const wordBlobs = formPage ? kept.filter((it) => it.kind === "graphic" && (textLike(it) || words.has(it as any))) : [];
  // 连成一团的不一定是字形：标签"Business"与手写的"Helicopter"连成 57 pt 宽的一团，算图形块。线条、整张表的框不算
  const fusedPool = formPage ? [...glyphList, ...kept.filter((it) => it.kind === "graphic" && !lined.has(it as any) && it.x1 - it.x0 <= 30 * hLetter)] : [];
  const fused = formPage ? fusedPool.filter((g) => {
    const hg = g.y1 - g.y0;
    if (hg < 1.6 * hLetter || hg > 6 * hLetter || bar(g) || stackGlyph(g)) return false;
    const near = (p: Box) => p !== g && printSized(p) && Math.max(p.x0 - g.x1, g.x0 - p.x1) <= hLetter;
    // 上沿齐着旁边一行印刷字，下沿伸到那一行下面一个字高以下
    const ps = glyphList.filter((p) => near(p) && Math.abs(p.y0 - g.y0) <= 0.4 * hLetter && g.y1 >= p.y1 + 0.8 * hLetter && inPrintRow(p, "y0"));
    if (!ps.length) return false;
    // 标签在格的顶上：上面一个字高以内有一道横过它的线（"Name(s) as shown on return"、"Business or activity …"各在一格的
    // 顶端）。一段字中间的一行（"Otherwise, / please print or / type."三行粗体字上下粘连）上面没有线，不是标签
    const top = Math.min(...ps.map((p) => p.y0));
    // （一行像素在它左右范围里黑过九成，又是细细一道：上下隔四分之一个字高就不黑了）
    const lineAbove = (() => {
      const c0 = Math.max(0, px(g.x0)), c1 = Math.min(w - 1, px(g.x1)), gap = Math.max(3, Math.round(0.25 * ((hLetter / bh) * h)));
      const across = (r: number) => {
        if (r < 1 || r + 1 >= h) return false;
        let n = 0;
        for (let c = c0; c <= c1; c++) if (data[r * w + c] < 128 || data[(r - 1) * w + c] < 128 || data[(r + 1) * w + c] < 128) n++;
        return n >= 0.9 * (c1 - c0 + 1);
      };
      for (let r = Math.max(1, py(top - 1.2 * hLetter)); r <= py(top - 0.05 * hLetter); r++) if (across(r) && !across(r - gap) && !across(r + gap)) return true;
      return false;
    })();
    if (!lineAbove) return false;
    // 下半截挨着另一行印刷字的，是上下两行印刷字粘在一起（表头"(c) Basis for depreciation / (Business use only"，"Otherwise, /
    // please"的"O"连着"p"的降部，斜体的"Note: Checking ... / not change your tax or"），不是手写：旁边有一个印刷字大小、
    // 落在它下半截里的字形，左右三个字高以内另有一个与它下沿齐的（手写"Helicopter"末尾印刷字大小的"r"孤零零一个，不算）
    if (glyphList.some((p) => near(p) && p.y0 >= g.y0 + 0.6 * hLetter && p.y1 <= g.y1 + 0.3 * hLetter && printMates(p) >= 1)) return false;
    // 下面那一行粘成一个像字的图形块（粗体的"ease print or"）也是
    if (wordBlobs.some((p) => p !== g && Math.max(p.x0 - g.x1, g.x0 - p.x1) <= hLetter && p.y0 >= g.y0 + 0.6 * hLetter && p.y1 <= g.y1 + 0.3 * hLetter && p.y1 - p.y0 <= 1.3 * hLetter)) return false;
    partners.set(g, ps);
    return true;
  }) : [];
  // 碰着手写的标签一行（fusedRows）：那一行印刷字（上沿与 fused 旁的印刷字齐、不低出那一行）与 fused 字形，左右相隔不过
  // 一个半字高的连成一串；串里有两个以上印刷字的，是一行标签。标签单独成一块照常翻译；fused 字形里落在这一行上、竖着不伸出
  // 这一行的墨迹（标签的字母）归这一块、从底图上去掉，伸出去的（手写的笔画）留在底图上（见下 fusedLabels）
  const fusedRows: Array<{ x0: number; y0: number; x1: number; y1: number; prints: Box[]; fused: Box[] }> = [];
  for (const g of fused) {
    const ps = partners.get(g)!;
    const top = median(ps.map((p) => p.y0)), foot = median(ps.map((p) => p.y1));
    if (fusedRows.some((r) => r.fused.includes(g))) continue;
    const onBand = (p: Box) => Math.abs(p.y0 - top) <= 0.4 * hLetter && p.y1 <= foot + 0.4 * hLetter;
    const elems: Array<{ b: Box; f: boolean }> = [
      ...glyphList.filter((p) => printSized(p) && onBand(p)).map((b) => ({ b, f: false })),
      ...fused.filter((f) => Math.abs(f.y0 - top) <= 0.4 * hLetter).map((b) => ({ b, f: true }))].sort((a, c) => a.b.x0 - c.b.x0);
    // 从 g 起向两边，相隔不过一个半字高的接上
    let i0 = elems.findIndex((e) => e.b === g), i1 = i0, lo = g.x0, hi = g.x1;
    while (i0 > 0 && lo - elems[i0 - 1].b.x1 <= 1.5 * hLetter) { i0--; lo = Math.min(lo, elems[i0].b.x0); }
    while (i1 < elems.length - 1 && elems[i1 + 1].b.x0 - hi <= 1.5 * hLetter) { i1++; hi = Math.max(hi, elems[i1].b.x1); }
    const run = elems.slice(i0, i1 + 1), prints = run.filter((e) => !e.f).map((e) => e.b);
    if (prints.length < 2) continue;
    fusedRows.push({ x0: lo, x1: hi, y0: Math.min(...prints.map((p) => p.y0)), y1: Math.max(...prints.map((p) => p.y1)), prints, fused: run.filter((e) => e.f).map((e) => e.b) });
  }
  const handRows: Box[] = [];
  const handCount = new Map<Box, number>();
  for (const pc of [...frameHand].sort((a, b) => a.x0 - b.x0)) {
    const row = handRows.find((r) => pc.x0 - r.x1 <= 2.5 * hLetter && r.x0 - pc.x1 <= 2.5 * hLetter &&
      Math.min(r.y1, pc.y1) - Math.max(r.y0, pc.y0) >= 0.3 * Math.min(r.y1 - r.y0, pc.y1 - pc.y0));
    if (row) { row.x0 = Math.min(row.x0, pc.x0); row.y0 = Math.min(row.y0, pc.y0); row.x1 = Math.max(row.x1, pc.x1); row.y1 = Math.max(row.y1, pc.y1); handCount.set(row, handCount.get(row)! + 1); }
    else { const r = { ...pc }; handRows.push(r); handCount.set(r, 1); }
  }
  // 孤零零一个、大小像印刷字的（不到 1.4 个字高、1.5 个字高宽）不算：坐在行线上的格号"49"的"9"连着线（连上线的粗细才 1.3
  // 个字高），算成手写就从它接到"4"，格号整个留在底图上不译（scan-line-form-3）。这样的字照旧按压在线上的字母补进旁边的块
  for (let i = handRows.length - 1; i >= 0; i--) {
    const r = handRows[i];
    if (handCount.get(r) === 1 && r.y1 - r.y0 < 1.4 * hLetter && r.x1 - r.x0 < 1.5 * hLetter) handRows.splice(i, 1);
  }
  const scribbles: Box[] = [...strokes.filter((s) => glyphsIn(s, 0).length <= 6), ...handwriting, ...fused, ...handRows];
  // 框上的手写只收落在它里面的字形（不放宽半个字高：格里手写的页码"21"上面紧挨着印刷的"Page"）；fused 是字形本身
  const inScribble = new Set([...strokes.filter((s) => glyphsIn(s, 0).length <= 6), ...handwriting].flatMap((s) => glyphsIn(s, 0.5 * hLetter)));
  for (const r of handRows) for (const g of glyphsIn(r, 0)) inScribble.add(g);
  for (const g of fused) if ((g as any).kind === "glyph") inScribble.add(g as any);
  // 认附图（框里成行的字够不够）仍按下面补认签名笔画之前的字形算：签名旁的“INVESTMENTS I, L.P.”、
  // “in the presence of:”两行连同签名在一个图形框里，签名的 H、X 不再算字以后这一框只剩一行够长的字，整框被当成附图，
  // 两行印刷字也留在了底图上
  const inScribbleBefore = new Set(inScribble);
  // 签名压着的标签里漏出来的印刷字形（见下）：不进分行、分块（进了会把同一行远处的标签连成一行，并进上面的段落），碰着手写的
  // 标签那里单独成块
  const rescued: typeof glyphList = [...new Set(fusedRows.flatMap((r) => r.prints))] as typeof glyphList;
  // 签名旁的三种情形（2026-12-01 复核案例 10 成品，第 24 页）：
  // - 手写的大写字母、断开的一笔（“Huang Xiaojing”的 H、X、i）不在笔画的外接框里，大小又像字形，排进了左边
  //   “in the presence of:”那一块：块换成译文时连同这几笔一起抹掉，成品里签名缺了 H 和 Xi。比字高得多（1.6 个字高以上）、
  //   不在印刷行里、挨着笔画的字形算签名的一部分，挨着它们的小笔画也算；
  // - 印刷行里落进签名外接框的字（签名压着的当事人名称）不算签名：分块只抹掉字形自己的像素，笔画留在底图上；
  // - 签名下面印的姓名（“HUANG XIAOJING”）被签名的降部碰到：“JING”连进了笔画，“HUANG XIAO”另成一块，一个人名一半进了译文、
  //   一半留着原文。外接框碰到这一行、这一行在签名的中线以下的短行（不超过 30 个字形：姓名、职务）整行留在底图上，
  //   与另一处整行压在签名框里的同一个姓名一样保留原文。
  // 印刷行：不高于 1.3 个字高、下沿在同一条线上（相差 0.15 个字高以内）、相邻间隔不超过 1.5 个字高的字形，至少 4 个；
  // 下沿较低的降部字母（p、g）左右紧挨着印刷行里的字时也算
  if (scribbles.length) {
    const near = (a: Box, b: Box, m: number) => a.x0 <= b.x1 + m && a.x1 >= b.x0 - m && a.y0 <= b.y1 + m && a.y1 >= b.y0 - m;
    // 上下两行印刷字粘成的字形（stackGlyph）算印刷行里的，挨着标签与手写连成的字形（fused）的除外：手写的"Piedmon"上沿
    // 碰巧齐着标签"return"、下沿齐着手写的"T""H"，被当成两行印刷字粘在一起
    const byFused = (g: Box) => fused.some((f) => near(g, f, 1.5 * hLetter) && Math.min(g.y1, f.y1) - Math.max(g.y0, f.y0) >= 0.3 * (g.y1 - g.y0));
    const lows = glyphList.filter((g) => (g.y1 - g.y0 <= 1.3 * hLetter || (stackGlyph(g) && !byFused(g))) && scribbles.some((sc) => near(g, sc, 40 * hLetter))).sort((a, b) => a.y1 - b.y1);
    const rows: Array<typeof glyphList> = [];
    for (const g of lows) {
      const r = rows.find((q) => Math.abs(q[0].y1 - g.y1) <= 0.15 * hLetter);
      if (r) r.push(g); else rows.push([g]);
    }
    const printedRows: Array<typeof glyphList> = [];
    for (const r of rows) {
      r.sort((a, b) => a.x0 - b.x0);
      let chain: typeof glyphList = [], right = -Infinity;
      for (const g of r) {
        if (chain.length && g.x0 - right > 1.5 * hLetter) { if (chain.length >= 4) printedRows.push(chain); chain = []; right = -Infinity; }
        chain.push(g);
        right = Math.max(right, g.x1);
      }
      if (chain.length >= 4) printedRows.push(chain);
    }
    const printed = new Set(printedRows.flat());
    for (const g of glyphList) {
      if (printed.has(g) || g.y1 - g.y0 > 1.3 * hLetter) continue;
      const row = printedRows.find((pr) => pr.some((p) => (Math.abs(p.x1 - g.x0) <= 0.6 * hLetter || Math.abs(g.x1 - p.x0) <= 0.6 * hLetter) &&
        Math.min(p.y1, g.y1) - Math.max(p.y0, g.y0) >= 0.5 * Math.min(p.y1 - p.y0, g.y1 - g.y0)));
      if (row) { row.push(g); printed.add(g); }
    }
    for (const g of printed) inScribble.delete(g);
    // 1.4.16：当字用的图形块（textLike、夹在字中间的词 words：手写连笔的"Piedmon"，48 pt 宽）也算，否则它照样进行、成块
    const wordLike = formPage ? kept.filter((it) => it.kind === "graphic" && (textLike(it) || words.has(it as any))) : [];
    const tall = [...glyphList, ...wordLike].filter((g) => !printed.has(g as any) && g.y1 - g.y0 >= 1.6 * hLetter &&
      scribbles.some((sc) => near(g, sc, 1.5 * hLetter) && Math.min(g.y1, sc.y1) - Math.max(g.y0, sc.y0) >= 0.3 * (g.y1 - g.y0)));
    for (const g of tall) inScribble.add(g as any);
    const byTall: Box[] = [];
    for (const g of [...glyphList, ...wordLike]) if (!printed.has(g as any) && tall.some((t) => near(g, t, 0.5 * hLetter))) { inScribble.add(g as any); byTall.push(g); }
    // 1.4.16 表单页：顺着一行手写接下去——与标签连成一团的手写（fused）、框上的手写（handRows）旁边，八成字高以内、上下重合
    // 一半以上、不在印刷行里的字形一个接一个都是手写（1040 表第 1 页"Chafsey E. Rogers"：与标签连着的只有"Chafse"，
    // "y E. Rogers"大小像印刷字，与右边的"Last name"并成一块，换成译文）
    if (formPage && (fused.length || handRows.length)) {
      const reach = 0.8 * hLetter;
      // 同一行：一个的中线落在另一个的上下范围里，下沿也相近（半个字高以内）或大小相当（矮的不到高的六成算不上）。手写的大写字母
      // 顶到上面一行的标签"Name of proprietor"，标签的字不接（挨着手写大字的"Name"已经算进去了，也不从它接下去）
      const sameRow = (a: Box, b: Box) => {
        const ca = (a.y0 + a.y1) / 2, cb = (b.y0 + b.y1) / 2, ha = a.y1 - a.y0, hb = b.y1 - b.y0;
        return ((ca >= b.y0 && ca <= b.y1) || (cb >= a.y0 && cb <= a.y1)) && (Math.abs(a.y1 - b.y1) <= 0.5 * hLetter || Math.min(ha, hb) >= 0.6 * Math.max(ha, hb));
      };
      // 两个都是手写大小的字（一个半字高以上）之间，词与词的空也接过去：按矮的一个字高的一倍半算（"Odessa D. Klinkman"
      // 的字比印刷字高一倍，词间的空有两个印刷字高）；有一个是印刷大小的，仍只接八成字高以内的
      const big = 1.5 * hLetter;
      const gapOk = (t: Box, g: Box) => {
        const gap = Math.max(t.x0 - g.x1, g.x0 - t.x1), lo = Math.min(t.y1 - t.y0, g.y1 - g.y0);
        return gap <= (lo >= big ? 1.5 * lo : reach);
      };
      // 手写字旁边的点（i 上的点、句点）：太小，不进 pool，单独留下来会自成一块；紧挨着一个已接的手写大字（半个字高以内，
      // 落在它的上下范围里，上面多留三成字高给 i 的点）的也接
      const dots = [...glyphList].filter((g) => !printed.has(g as any) && !inScribble.has(g as any) && g.y1 - g.y0 < 0.5 * hMed);
      let front: Box[] = [...fused, ...handRows, ...tall, ...byTall.filter((g) => tall.some((t) => near(g, t, 0.5 * hLetter) && sameRow(t, g)))];
      const pool = [...glyphList, ...wordLike].filter((g) => !printed.has(g as any) && !inScribble.has(g as any) && g.y1 - g.y0 >= 0.5 * hMed);
      // 不跨过竖线：中间（或已接的字靠这边的一半里）有一道竖直的墨迹，长过两个半字高、也长过要接的字两倍半的，是格线，
      // 那边是另一格（1040 表第 2 页手写的"LEON, NC"的 C 连着格线，格线那边紧挨着印刷的"ZIP code"，粗体字粘成两团，
      // 不够四个字形算不上印刷行，接过去就整行留在底图上不译）
      const ruleBetween = (t: Box, g: Box) => {
        const toRight = (g.x0 + g.x1) / 2 >= (t.x0 + t.x1) / 2, mid = (t.x0 + t.x1) / 2;
        const xa = px(toRight ? Math.max(mid, g.x0 - 1.5 * hLetter) : g.x1), xb = px(toRight ? g.x0 : Math.min(mid, g.x1 + 1.5 * hLetter));
        const ya = Math.max(0, py(Math.min(t.y0, g.y0) - hLetter)), yb = Math.min(h - 1, py(Math.max(t.y1, g.y1) + 0.5 * hLetter));
        const need = (Math.max(2.5 * hLetter, 2.5 * (g.y1 - g.y0)) / bh) * h;
        for (let x = Math.max(0, xa); x <= Math.min(w - 1, xb); x++) {
          let run = 0, gap = 0;
          for (let y = ya; y <= yb; y++) {
            if (data[y * w + x] < 128) { run += 1 + gap; gap = 0; if (run >= need) return true; }
            else if (run && gap < 1) gap++;
            else { run = 0; gap = 0; }
          }
        }
        return false;
      };
      const walked: Box[] = [...front];
      for (let round = 0; front.length && round < 60; round++) {
        const next: Box[] = [];
        for (const g of pool) {
          if (inScribble.has(g as any)) continue;
          if (front.some((t) => t !== g && gapOk(t, g) && sameRow(t, g) && !ruleBetween(t, g))) {
            inScribble.add(g as any); next.push(g);
          }
        }
        walked.push(...next);
        front = next;
      }
      for (const d of dots) {
        const cy = (d.y0 + d.y1) / 2;
        if (walked.some((t) => t.y1 - t.y0 >= big && Math.max(t.x0 - d.x1, d.x0 - t.x1) <= 0.5 * hLetter && cy >= t.y0 - 0.3 * hLetter && cy <= t.y1)) inScribble.add(d as any);
      }
    }
    for (const row of printedRows) {
      if (row.length > 30) continue;
      const box = { x0: Math.min(...row.map((g) => g.x0)), y0: Math.min(...row.map((g) => g.y0)), x1: Math.max(...row.map((g) => g.x1)), y1: Math.max(...row.map((g) => g.y1)) };
      if (scribbles.some((sc) => near(box, sc, 0.5 * hLetter) && box.y0 >= (sc.y0 + sc.y1) / 2 &&
        Math.min(box.y1, sc.y1) - Math.max(box.y0, sc.y0) >= 0.5 * (box.y1 - box.y0))) for (const g of row) inScribble.add(g);
    }
    // 签名压着的一行印刷标签里漏出来的一个字形（1.4.14，表单页）：1988 年 1040 表第 2 页签名栏的"Your signature"只有一个
    // 字母没与签名连成一团，又挨着签名的大字算进了签名，整行标签没有一块，译文里原样是英文（2026-12-06 会话 f78a422c）。
    // 字高像印刷字（0.6–1.15 个字高，宽不过一个半字高）、所在一行左右连着三个字高以上像字母的墨迹（与行相交的竖向墨迹段伸出
    // 行外的不过行内的 0.35；压过去的签名笔画窄，跳过半个字高以内的）、字母间留着空（平均每一个半字高至少一处：连笔的手写
    // 少有空）的，记下来，后面单独成一块，按碰着手写的标签补全整行
    if (formPage) {
      const longRun = Math.max(6, Math.round((1.5 * hMed / bw) * w)), hPx = Math.max(1, Math.round((hLetter / bw) * w));
      const ink = (x: number, y: number) => x >= 0 && x < w && y >= 0 && y < h && data[y * w + x] < 128;
      const col = (x: number, t: number, bt: number): [number, number] => {
        let a = 0, o = 0;
        for (let y = t; y <= bt; y++) {
          if (!ink(x, y) || (y > t && ink(x, y - 1))) continue;
          let y0 = y, y1 = y;
          while (ink(x, y0 - 1)) y0--;
          while (ink(x, y1 + 1)) y1++;
          if (y1 - y0 + 1 < longRun) { a += Math.min(y1, bt) - Math.max(y0, t) + 1; o += Math.max(0, t - y0) + Math.max(0, y1 - bt); }
          y = y1;
        }
        return [a, o];
      };
      for (const g of glyphList) {
        if (!inScribble.has(g) || printed.has(g)) continue;
        const hg = g.y1 - g.y0;
        if (hg < 0.6 * hLetter || hg > 1.15 * hLetter || g.x1 - g.x0 > 1.5 * hLetter) continue;
        const t = py(g.y0), bt = py(g.y1);
        let from = px(g.x0), to = px(g.x1), gaps = 0;
        for (const side of [-1, 1]) {
          let x = side > 0 ? px(g.x1) : px(g.x0), blank = 0, tall = 0;
          for (let n = 1; n <= 40 * hPx; n++) {
            x += side;
            if (x < 0 || x >= w) break;
            const [a, o] = col(x, t, bt);
            if (!a) { if (++blank >= 0.6 * hPx) break; continue; }
            if (o > 0.35 * a) { if (++tall >= 0.5 * hPx) break; continue; }
            if (blank > 0) gaps++;
            blank = 0; tall = 0;
            if (side > 0) to = x; else from = x;
          }
        }
        const extent = ((to - from + 1) / w) * bw;
        if (extent >= 3 * hLetter && gaps >= extent / (1.5 * hLetter)) rescued.push(g);
      }
    }
  }
  // 表单页上填写栏的短横线（不到半个字高粗、两个半字高以上长的一笔，"● lived with you ____"）不是字：进了行，后面压在线上
  // 手写的数字跟着并进这一行，手写的"2"连同印刷的说明一起换成译文（1040 表第 1 页右栏，2026-12-06 会话 1fd6a0a8）。
  // 留在底图上，同引导点
  const fieldLine = (it: Box & { kind: string }) => formPage && it.kind === "glyph" && it.y1 - it.y0 <= 0.45 * hMed && it.x1 - it.x0 >= 2.5 * hLetter;
  // 表单页上像竖条、其实是上下两行的字母粘在一起的一笔（大号粗体标题"Adjustments / to Income"的"j"连着"I"，见 stackGlyph）：
  // 照样是字，分行时归回所在的行（见 stacked）
  const stackBar = stackGlyph;
  const isCandidate = (it: (typeof kept)[number], swallowed: Set<unknown>) =>
    (it.kind === "glyph" || textLike(it) || lined.has(it as any) || words.has(it as any)) && (!bar(it) || stackBar(it)) && !fieldLine(it) && !swallowed.has(it);
  const candidates = kept.filter((it) => isCandidate(it, inScribble));
  const rowCandidates = inScribbleBefore.size === inScribble.size ? candidates : kept.filter((it) => isCandidate(it, inScribbleBefore));
  // 附图的范围：含有不像字的图形连通块（高的、实心的）的图形块；只由粘连的字组成的"图形块"不算。
  // 框里有成行文字的（表格、文本框：两行以上、每行 12 个字形以上、宽 80 pt 以上）也不算附图，字照样分块，框线留在底图上
  // （US20040163766A1 的图 8、图 9 两张表，2026-11-27）；附图里散落的标注连不成这样的行。
  // 行只算顺着行读的字（readsAlong，与 splitScan 认附图区域相同）：虚线框的边、并排的一串转了向的标注不算
  const rowsIn = (g: Box) => {
    const inside = rowCandidates.filter((it) => within(it, g)).sort((a, b) => a.x0 - b.x0);
    const rows: Array<Box & { n: number; m: number[] }> = [];
    inside.forEach((it, k) => {
      const r = rows.find((q) => it.x0 - q.x1 <= Math.max(4, 1.6 * hMed) && Math.min(q.y1, it.y1) - Math.max(q.y0, it.y0) >= 0.4 * Math.min(q.y1 - q.y0, it.y1 - it.y0));
      if (r) { r.x1 = Math.max(r.x1, it.x1); r.y0 = Math.min(r.y0, it.y0); r.y1 = Math.max(r.y1, it.y1); r.n++; r.m.push(k); } else rows.push({ x0: it.x0, y0: it.y0, x1: it.x1, y1: it.y1, n: 1, m: [k] });
    });
    const long = rows.filter((r) => r.n >= 12 && r.x1 - r.x0 >= 80);
    if (!long.length) return 0;
    const across = acrossGap(inside);
    return long.filter((r) => readsAlong(inside, r.m, across)).length;
  };
  // 表单页上的横线（拆出字以后的粗线）不算附图：它所在的图形范围里的字照样分块（第 15 行顶着粗线的说明整行留在了底图上）
  const figures = graphicBoxes.filter((g) => kept.some((it) => it.kind === "graphic" && !textLike(it) && !lined.has(it as any) && !words.has(it as any) &&
    !(formPage && ruleLike(it)) && within(it, g)) && rowsIn(g) < 2);
  const glyphs = candidates.filter((it) => !figures.some((g) => within(it, g)));
  const textIds = new Set(formPage ? glyphs.map((g) => g.id) : []);
  if (glyphs.length < 2) return undefined;
  const gapX = Math.max(4, Math.min(14, 1.6 * hMed));
  // 表格线、框线：在位图上看两段文字之间有没有一道贯穿的墨迹（竖线贯穿行高的八成、横线贯穿重叠宽度的八成）。
  // 粗的表格线是图形连通块，细的是 rules，短的竖线碎段被当成字形——一律按墨迹看（US20040163766A1 图 9 的粗表格线，2026-11-27）
  // 一道"墙"、一道"地板"至少有一个字高（宽）：两段都只是引导点（Int. Cl.⁷ …… C23F 1/00）时，重叠的那几行像素只有点那么高，
  // 夹在中间的一个点（比 1.3 pt 小，不算字形）就占满了，引导点被当成隔着表格线、拆成九块（2026-11-27）
  const hPx = Math.max(3, py(box.y0 + hMed) - py(box.y0)), wPx = Math.max(3, px(box.x0 + hMed) - px(box.x0));
  const wallBetween = (a: Box, b: Box) => {
    const [l, r] = a.x1 <= b.x0 ? [a, b] : [b, a];
    const c0 = px(l.x1) + 1, c1 = px(r.x0) - 1;
    if (c1 < c0) return false;
    const r0 = py(Math.max(a.y0, b.y0)), r1 = py(Math.min(a.y1, b.y1));
    let [top, bottom] = r1 - r0 >= 3 ? [r0, r1] : [py(Math.min(a.y0, b.y0)), py(Math.max(a.y1, b.y1))];
    if (bottom - top + 1 < hPx) { top = Math.round((top + bottom - hPx) / 2); bottom = top + hPx - 1; }
    for (let c = c0; c <= c1; c++) {
      let n = 0;
      for (let rr = top; rr <= bottom; rr++) if (dark(c, rr)) n++;
      if (n >= 0.8 * (bottom - top + 1)) return true;
    }
    return false;
  };
  // 左右两段之间隔着一道竖线，竖线可以略斜（1.4.19）：拍照的页面不平，表格的竖线在两行高的范围里斜出三四个像素，没有一列
  // 像素八成是墨迹，wallBetween 量不出（ABB 登记摘录）。上下范围分成四截，每截里都有一列（连同左右各一列）八成以上是墨迹，
  // 相邻两截找到的列相差不过三个像素。只看两段之间的空隙：两段左右有重叠的不算
  const ruledApart = (a: Box, b: Box) => {
    const [l, r] = a.x1 <= b.x0 ? [a, b] : [b, a];
    const c0 = px(l.x1) + 1, c1 = px(r.x0) - 1;
    if (c1 < c0) return false;
    const top = py(Math.min(a.y0, b.y0)), bottom = py(Math.max(a.y1, b.y1));
    if (bottom - top + 1 < 8) return false;
    const step = (bottom - top + 1) / 4;
    let prev: number[] | undefined;
    for (let k = 0; k < 4; k++) {
      const r0 = Math.round(top + k * step), r1 = Math.round(top + (k + 1) * step) - 1, cols: number[] = [];
      for (let c = c0; c <= c1; c++) {
        let n = 0;
        for (let rr = r0; rr <= r1; rr++) if (dark(c - 1, rr) || dark(c, rr) || dark(c + 1, rr)) n++;
        if (n >= 0.8 * (r1 - r0 + 1)) cols.push(c);
      }
      if (!cols.length || (prev && !cols.some((c) => prev!.some((q) => Math.abs(c - q) <= 3)))) return false;
      prev = cols;
    }
    return true;
  };
  // 1.4.16：横线正贴着上一行的下沿、或碰着下一行的字时，行框里靠边的几行像素也看（上一行下沿往上、下一行上沿往下三成字高）：
  // 那一行像素是一道干净的横线（见 wide）、又是细细一道（上下隔着四分之一个字高就不黑了），是横线。1988 年 Form 4562：
  // "Section B.—Depreciation"的下沿就压在表格的上边线上，标题与下面(c)栏的表头并成一块，译文压着线。
  // 只看两行之间的空白看不到这道线。转正后的扫描图上细线落在两行像素之间，每行只黑一半，又略有起伏：相邻三行像素有一行黑就算
  // （2026-12-07 会话 0fa90e58）。实心的字块（scan-letter 用深色短块当字）整行都黑，不是细细一道，也隔着字距断开，不算
  const floorBetween = (a: Box, b: Box) => {
    const [u, d] = a.y1 <= b.y0 ? [a, b] : [b, a];
    const r0 = py(u.y1) + 1, r1 = py(d.y0) - 1;
    let c0 = px(Math.max(a.x0, b.x0)), c1 = px(Math.min(a.x1, b.x1));
    if (c1 - c0 < 3) return false;
    if (c1 - c0 + 1 < wPx) { c0 = Math.round((c0 + c1 - wPx) / 2); c1 = c0 + wPx - 1; }
    for (let rr = r0; rr <= r1; rr++) {
      let n = 0;
      for (let c = c0; c <= c1; c++) if (dark(c, rr)) n++;
      if (n >= 0.8 * (c1 - c0 + 1)) return true;
    }
    const lo = px(Math.min(a.x0, b.x0)), hi = px(Math.max(a.x1, b.x1));
    // 一道干净的横线：上下相邻三行像素里有一行黑就算这一列黑，黑过两行合起来的宽度的九成五，中间断开的地方不过 0.15 个字高。
    // 字的底边不够：粗体小字"checked on 6a"（1040 表第 1 页右栏）的底边三行里黑到八成四，隔着词距断开 0.4 个字高；断断续续、
    // 有缺口的横线也不算（Part II 第 1 行下面那道线黑九成、缺口半个字高，与 1.4.15 一样不在这里拦）
    const gapMax = Math.max(2, Math.round(0.15 * hPx));
    const wide = (rr: number) => {
      let n = 0, cur = 0, started = false;
      for (let c = lo; c <= hi; c++) {
        if (dark(c, rr - 1) || dark(c, rr) || dark(c, rr + 1)) {
          if (started && cur > gapMax) return false;
          n++; cur = 0; started = true;
        } else cur++;
      }
      return n >= 0.95 * (hi - lo + 1);
    };
    const depth = Math.max(2, Math.round(0.3 * hPx)), thin = Math.max(3, Math.round(0.25 * hPx));
    for (let rr = Math.min(r0, py(u.y1)) - depth; rr <= Math.max(r1, py(d.y0)) + depth; rr++) {
      if (rr >= r0 && rr <= r1) continue;
      if (wide(rr) && !wide(rr - thin - 1) && !wide(rr + thin + 1)) return true;
    }
    return false;
  };

  // leader：行尾接着一串引导点（表单页，见下）；labelled：行首的行号（"32""33a""b"）已拿出去，自成一个行段
  // rowLabel：行首的行号自成的行段；afterLeader：紧跟在引导点后面的行段（"▶ 33a"）
  interface Ln { x0: number; y0: number; x1: number; y1: number; items: typeof glyphs; side?: "L" | "R" | "X"; leader?: boolean; labelled?: boolean; rowLabel?: boolean; afterLeader?: boolean }
  const vOverlap = (a: Box, b: Box) => Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0);
  let lines: Ln[] = [];
  // 表单页上手写的字（填的日期、职业、事务所名称，字高是印刷字的两倍上下）不与挨着的印刷小字（"Date""Your occupation"）
  // 并成一行、一块：并在一起时整块按印刷字翻译，块里的手写连同块图一起换成译文（2026-12-04 会话 652d3ac2：手写的"Jan. 1,"
  // 与"Date"一块，译成"〔手写日期：1月1日，〕日期"盖在签名栏上）。按行里字形高度的中位数分大小，相差 1.7 倍以上的不并。
  // 中位数不算碎点（不到半个字高：句点、逗号、扫描斑点）：手写的"Jan. 1,"连同笔画断开的碎点十一个字形，七个是 1–1.4 pt 的
  // 碎点，中位数 1.4 pt，比"Date"（5.8 pt）还矮，又与"Date"并成了一块（2026-12-05 会话 ca0c2a1f）
  const realHeight = (hs: number[]) => { const real = hs.filter((v) => v >= 0.5 * hMed); return median(real.length ? real : hs); };
  // 上下两行的字母粘成一个连通块的印刷字（表单页，见"同一行、同一栏的行段并成一行"前）、从框上拆下来的字母：不算它的字高，
  // 也不因为比这一行的字高就另起一行
  const stacked = new Set<number>(onFrame);
  // 其中真正上下两行粘连的（不含框上拆下来的字母）
  const twoRow = new Set<number>();
  // 粘连字形归了上一行，下一行的左端仍伸到它的左端：按下一行各字形记下（表单页的行段在引导点、行号处还要重新拆，见 make）
  const reach = new Map<number, number>();
  const typical = (l: Ln) => realHeight(l.items.filter((it) => !stacked.has(it.id)).map((it) => it.y1 - it.y0));
  const unlike = (a: number, b: number) => formPage && Math.max(a, b) > 1.7 * hLetter && Math.max(a, b) > 1.7 * Math.min(a, b);
  // 手写行里的小字形（逗号、句点、笔画断开的一截）比手写的字矮得多，也是这一行的：大半（四成以上）落在这一行的字身里（字形
  // 上沿、下沿的中位数之间）就并进来。"Jan. 1,"的逗号（7.7 pt）、"."（4.8 pt）原来不算手写的一行，与下面的"Date"并成一块，
  // 块的框伸到手写日期的右端，"日期"盖在手写的日期上（2026-12-05 会话 ca0c2a1f）。印刷的"Date"在手写一行的字身以下，不并。
  // 只认已有两个字以上的一行：打了叉的勾选框（11.5 pt）独自一行时，后面印刷的"Form 3800 or"也落在它的字身里，不是它的
  const inCore = (g: Box, l: Ln) => {
    const real = l.items.filter((it) => it.y1 - it.y0 >= 0.5 * hMed);
    if (real.length < 2) return false;
    const top = median(real.map((it) => it.y0)), bottom = median(real.map((it) => it.y1));
    return Math.min(g.y1, bottom) - Math.max(g.y0, top) >= 0.4 * (g.y1 - g.y0);
  };
  // 一半以上落在这一行印刷字的字身里（各字形上沿、下沿的中位数之间；这一行要有两个以上像样的字形）
  const coreHalf = (g: Box, l: Ln) => {
    const real = l.items.filter((it) => it.y1 - it.y0 >= 0.5 * hMed);
    if (real.length < 2) return true;
    const top = median(real.map((it) => it.y0)), bottom = median(real.map((it) => it.y1));
    return Math.min(g.y1, bottom) - Math.max(g.y0, top) >= 0.5 * (g.y1 - g.y0);
  };
  for (const g of [...glyphs].sort((a, b) => a.x0 - b.x0)) {
    let best: Ln | undefined, bestOv = 0;
    for (const l of lines) {
      if (g.x0 - l.x1 > gapX || g.x1 < l.x0 - gapX) continue;
      if (formPage && g.y1 - g.y0 > 0.5 * hMed && !onFrame.has(g.id) && unlike(g.y1 - g.y0, typical(l)) && !(g.y1 - g.y0 < typical(l) && inCore(g, l))) continue;
      // 比印刷字高一截（一个字高的一成三五以上）、大半伸出这一行印刷字字身的字形（压在填写线上手写的"2"，9.6 pt，比字高的
      // 1.7 倍矮，上面那条认不出）不并进这一行；印刷的括号、大写字母、"$"高不到这么多
      if (formPage && g.y1 - g.y0 >= 1.35 * hLetter && !onFrame.has(g.id) && typical(l) <= 1.2 * hLetter && !coreHalf(g, l)) continue;
      const ov = vOverlap(l, g);
      if (ov >= 0.4 * Math.min(l.y1 - l.y0, g.y1 - g.y0) && ov > bestOv && !(g.x0 - l.x1 > 1.5 && wallBetween(l, g))) { best = l; bestOv = ov; }
    }
    if (!best) { lines.push({ x0: g.x0, y0: g.y0, x1: g.x1, y1: g.y1, items: [g] }); continue; }
    best.items.push(g);
    best.x0 = Math.min(best.x0, g.x0);
    best.x1 = Math.max(best.x1, g.x1);
    // 行高不随标点、括号、上下标无限长高（否则一行会吞掉上下两行）
    if (best.y1 - best.y0 < 1.6 * hMed) { best.y0 = Math.min(best.y0, g.y0); best.y1 = Math.max(best.y1, g.y1); }
  }

  // 表单页：几个特大的字（表头的"1040"）和旁边两行小字（"Department of the Treasury—Internal Revenue Service"、
  // "U.S. Individual Income Tax Return"）落在大字的字身里，按"字身里的小字形是这一行的"并成了一行：整块按大字的字号排，
  // 译文挤成一团盖住"Label"一栏（2026-12-06，会话 1fd6a0a8）。小字有四个以上、都在大字左右而不夹在大字中间的，与大字分开，
  // 按上下各自成行（手写日期里的逗号、句点夹在手写的字中间，不受影响）
  if (formPage) {
    const regrouped: Ln[] = [];
    for (const l of lines) {
      const heights = l.items.map((it) => it.y1 - it.y0), tallest = Math.max(...heights);
      const big = l.items.filter((it) => it.y1 - it.y0 >= 0.75 * tallest);
      const small = l.items.filter((it) => !big.includes(it));
      const real = small.filter((it) => it.y1 - it.y0 >= 0.5 * hMed);
      if (big.length < 2 || real.length < 4 || !unlike(tallest, median(real.map((it) => it.y1 - it.y0)))) { regrouped.push(l); continue; }
      const bx0 = Math.min(...big.map((it) => it.x0)), bx1 = Math.max(...big.map((it) => it.x1));
      if (small.some((it) => it.x1 > bx0 + 0.5 * hMed && it.x0 < bx1 - 0.5 * hMed)) { regrouped.push(l); continue; }
      const box = (items: Ln["items"]): Ln => ({ x0: Math.min(...items.map((it) => it.x0)), y0: Math.min(...items.map((it) => it.y0)),
        x1: Math.max(...items.map((it) => it.x1)), y1: Math.max(...items.map((it) => it.y1)), items });
      regrouped.push(box(big));
      const rows: Ln[] = [];
      for (const it of [...small].sort((a, b) => a.x0 - b.x0)) {
        const row = rows.find((r) => vOverlap(r, it) >= 0.4 * Math.min(r.y1 - r.y0, it.y1 - it.y0) &&
          (it.x0 >= bx1 - 0.5 * hMed) === (r.x0 >= bx1 - 0.5 * hMed));
        if (!row) { rows.push(box([it])); continue; }
        row.items.push(it);
        Object.assign(row, box(row.items));
      }
      regrouped.push(...rows);
    }
    lines = regrouped;
  }
  // 竖排的字（横向页面页边转了 90° 的页眉 "Patent Application Publication … Sheet 9 of 14"）：一行只有一两个字形的行
  // 上下排成一长条。整条不分块，留在图上交给图片翻译；拆成零碎的小块，识别出来也是横着的碎字
  // 竖排的字一个挨一个（字距、词距都不到 1.5 个字高）；一列项目符号、表格里一列一位数的行，上下隔着一两行，不是竖排的字
  // （图 8 表里左边一列 8 个"•"被当成竖排的字整列去掉，项目符号留在底图上，被下一块的块图盖住，2026-11-27）
  // 只去掉竖排的一条里挨着别的成员的行（1.4.22）：一条的范围按整组的上下两端取，同一竖列里远远隔开的一个短行也落在范围里。
  // ABB 登记摘录（2026-12-11 会话 6efe8934）：右栏"Ref"一列的编号排成一长条，页眉转移栏里的"to:"正好在这一列的上方、隔着
  // 八个字高，整组的间距按中位数算仍够近，"to:"跟着编号一起当成竖排的字去掉，留在底图上没有译。竖排的字一个挨一个，每个成员
  // 上下都有近邻；两个字形的一行、离它最近的成员也在四个字高（又不到整组间距中位数的三倍）以外的，不是这一条里的字，照常成行。
  // 只有一个字形的照旧去掉：单独的编号、线头这类，成行后各成一块，多出无用的识别（ABB 上"Ref"一栏隔得远的两个"1"）
  {
    const singles = lines.filter((l) => l.items.length <= 2).sort((a, b) => a.x0 + a.x1 - b.x0 - b.x1);
    const bands: Array<Box & { members: Ln[]; lone: Ln[]; reach: number }> = [];
    for (let i = 0; i < singles.length;) {
      const cx = (singles[i].x0 + singles[i].x1) / 2;
      let j = i;
      while (j < singles.length && (singles[j].x0 + singles[j].x1) / 2 - cx <= 1.5 * hMed) j++;
      const group = singles.slice(i, j).sort((a, b) => a.y0 - b.y0);
      const y0 = Math.min(...group.map((l) => l.y0)), y1 = Math.max(...group.map((l) => l.y1));
      const gaps = group.slice(1).map((l, k) => l.y0 - group[k].y1);
      if (group.length >= 6 && y1 - y0 >= 60 && median(gaps) <= 1.5 * hMed) {
        const reach = Math.max(4 * hMed, 3 * median(gaps));
        const near = (k: number) => (k > 0 && gaps[k - 1] <= reach) || (k < group.length - 1 && gaps[k] <= reach);
        bands.push({ x0: Math.min(...group.map((l) => l.x0)) - 1, y0: y0 - 1, x1: Math.max(...group.map((l) => l.x1)) + 1, y1: y1 + 1,
          members: group.filter((l, k) => near(k) || l.items.length < 2), lone: group.filter((l, k) => !near(k) && l.items.length >= 2), reach });
      }
      i = j;
    }
    // 落在一条范围里的别的行（竖排的字里横着并排三个以上字形的一行）仍随这一条去掉，只要上下有成员挨着
    const inBand = (l: Ln, b: (typeof bands)[number]) => l.x0 >= b.x0 && l.x1 <= b.x1 && l.y0 >= b.y0 && l.y1 <= b.y1 && !b.lone.includes(l) &&
      (b.members.includes(l) || b.members.some((m) => Math.max(m.y0 - l.y1, l.y0 - m.y1) <= b.reach));
    // 表单页上一列行号（"34""35""36"…）也是这个样子，不是竖排的字
    if (bands.length && !formPage) lines = lines.filter((l) => !bands.some((b) => inBand(l, b)));
  }
  if (lines.length < 1) return undefined;

  // 分节标题一栏右边的空白：左边三成页宽以内、一个字高以上宽，压在上面的行段（两个像样的字形以上，行号也算）不过两三行（页眉
  // “Form 1040 (1988)”这样个别横穿的行），左边至少三行、右边至少八行
  const channels: Array<{ x0: number; x1: number }> = [];
  if (formPage) {
    const x0 = box.x0, n = Math.max(0, Math.ceil(0.3 * bw)), cover = new Uint16Array(n);
    const real = lines.filter((l) => l.items.filter((it) => it.y1 - it.y0 >= 0.5 * hMed).length >= 2);
    for (const l of real) for (let x = Math.max(0, Math.floor(l.x0 - x0)); x < Math.min(n, Math.ceil(l.x1 - x0)); x++) cover[x]++;
    const tol = Math.max(2, Math.floor(0.03 * real.length));
    let best: { x0: number; x1: number } | undefined;
    for (let a = 0; a < n;) {
      if (cover[a] > tol) { a++; continue; }
      let b = a;
      while (b < n && cover[b] <= tol) b++;
      const g = { x0: x0 + a, x1: x0 + b };
      const left = real.filter((l) => l.x1 <= g.x0 + 1 && l.items.length >= 3).length, right = real.filter((l) => l.x0 >= g.x1 - 1).length;
      if (b - a >= hMed && left >= 3 && right >= 8 && (!best || b - a > best.x1 - best.x0)) best = g;
      a = b;
    }
    if (best) channels.push(best);
  }
  // 表单页上括住几行的大括号（第 34 行"Enter the / larger / of:"右边的"{"，括着两条"●"）：括号左右两边各是一项，同一行隔着它的
  // 行段不并。"Enter the"与"● Your standard deduction … OR"并成一行，三行说明又并成一块，译文成了"填入以下两项中的较大者：{ • …"
  // 一段，与右边两条对不上（2026-12-04 会话 b5230d7c）。认法：比两个半字高还高、高是宽的三倍以上、不宽于一个半字高的一笔
  const braces = formPage ? kept.filter((it) => it.y1 - it.y0 >= 2.5 * hMed && it.y1 - it.y0 <= 8 * hMed &&
    it.y1 - it.y0 >= 3 * (it.x1 - it.x0) && it.x1 - it.x0 <= 1.5 * hMed) : [];
  const braceBetween = (a: Box, b: Box) => {
    const [l, r] = a.x0 <= b.x0 ? [a, b] : [b, a];
    return braces.some((q) => !stacked.has(q.id) && q.x0 >= l.x1 - 0.3 * hMed && q.x1 <= r.x0 + 0.3 * hMed &&
      Math.min(q.y1, l.y1) - Math.max(q.y0, l.y0) > 0 && Math.min(q.y1, r.y1) - Math.max(q.y0, r.y0) > 0);
  };
  const acrossChannel = (a: Box, b: Box) => {
    const [l, r] = a.x0 <= b.x0 ? [a, b] : [b, a];
    return channels.some((c) => l.x0 < c.x0 && l.x1 <= c.x1 - 0.5 && r.x0 >= c.x0 + 0.5 && r.x1 > c.x1);
  };

  // 栏间距：页面中间（左右各 30% 以内）最宽的一段没有行段横穿的空白，宽 5 pt 以上、两边都有不少行段。
  // 允许少数行段压在上面（页码、条码下的号码、个别通栏的字）；大号的字（首页的 Patent Application Publication）不算
  const gutter = (() => {
    const x0 = box.x0 + 0.3 * bw, x1 = box.x0 + 0.7 * bw, n = Math.max(0, Math.ceil(x1 - x0));
    if (n <= 0 || lines.length < 8) return undefined;
    const cover = new Uint16Array(n);
    // 大号字：行高超过一般行（5 个字形以上的行）行高的 1.6 倍
    const usual = median(lines.filter((l) => l.items.length >= 5).map((l) => l.y1 - l.y0)) || 2 * hMed;
    for (const l of lines) {
      if (l.y1 - l.y0 > 1.6 * usual) continue;
      for (let x = Math.max(0, Math.floor(l.x0 - x0)); x < Math.min(n, Math.ceil(l.x1 - x0)); x++) cover[x]++;
    }
    const tol = Math.max(2, Math.floor(0.04 * lines.length));
    let best: { a: number; b: number } | undefined;
    for (let a = 0; a < n; ) {
      if (cover[a] > tol) { a++; continue; }
      let b = a;
      while (b < n && cover[b] <= tol) b++;
      if (!best || b - a > best.b - best.a) best = { a, b };
      a = b;
    }
    if (!best || best.b - best.a < 5) return undefined;
    const g = { x0: x0 + best.a, x1: x0 + best.b };
    // 两边的行只数成行的字（三个字形以上、不矮于半个字高）：扫描下来页边的几个黑点不算一栏（2026-12-03 认购协议第 33 页：
    // 签署栏都在右半页，左边只有一行“as of the day and year…”和页边的几个黑点，被当成两栏，这一行与上一行分在两栏、拆成两块）
    const real = (l: Ln) => l.items.length >= 3 && l.y1 - l.y0 >= 0.5 * hMed;
    const left = lines.filter((l) => l.x1 <= g.x0 + 1 && real(l)).length, right = lines.filter((l) => l.x0 >= g.x1 - 1 && real(l)).length;
    if (left < 6 || right < 6) return undefined;
    // 表格两列之间的空白不是栏间距（2026-12-03 股东协议附表 1 股权结构：最后一列“Shareholding Percentage”和四个百分比凑够
    // 六行，被当成右栏；表上居中的标题“SHAREHOLDING STRUCTURE”按左栏算偏右、不算居中，译文贴着原标题的左端；跨在这道“栏间距”
    // 上的表头“Number of Issued”和它下面的“Shares”分在两栏，拆成两块分开翻译）。空白里有一道竖的表格线贯穿右边各行的高度，
    // 又有两道以上横线横穿这段空白（表格的行线），就是表格的列线，不分栏。分栏排的正文之间有竖线时，没有横线穿过栏间距
    const rightLines = lines.filter((l) => l.x0 >= g.x1 - 1 && real(l));
    const ya = Math.min(...rightLines.map((l) => l.y0)), yb = Math.max(...rightLines.map((l) => l.y1));
    const c0 = Math.max(0, Math.round(((g.x0 - box.x0) / bw) * w)), c1 = Math.min(w - 1, Math.round(((g.x1 - box.x0) / bw) * w));
    const r0 = Math.max(0, Math.round(((ya - box.y0) / bh) * h)), r1 = Math.min(h - 1, Math.round(((yb - box.y0) / bh) * h));
    const ink = (c: number, r: number) => data[r * w + c] < 128;
    let wall = false;
    for (let c = c0; c <= c1 && !wall; c++) {
      let n = 0;
      for (let r = r0; r <= r1; r++) if (ink(c, r) || (c > 0 && ink(c - 1, r)) || (c < w - 1 && ink(c + 1, r))) n++;
      wall = n >= 0.9 * (r1 - r0 + 1);
    }
    if (!wall) return g;
    const pad = Math.round((2 * hMed / bh) * h);
    let crossings = 0, inRule = false;
    for (let r = Math.max(0, r0 - pad); r <= Math.min(h - 1, r1 + pad); r++) {
      let n = 0;
      for (let c = c0; c <= c1; c++) if (ink(c, r)) n++;
      const across = n >= 0.9 * (c1 - c0 + 1);
      if (across && !inRule) crossings++;
      inRule = across;
    }
    return crossings >= 2 ? undefined : g;
  })();
  // 哪一栏：按栏间距的中线分；只有左右都越过中线 2 pt 以上的才算通栏。行首挂在栏外的引号、扫描略歪时，栏边的行会伸进
  // 栏间距一两点，按栏间距的边界算会被当成通栏，与本栏的其他行段分开（2026-11-27：段中间冒出只框着"“steering"的小块）
  const sideOf = (l: Box): "L" | "R" | "X" => {
    if (!gutter) return "X";
    const mid = (gutter.x0 + gutter.x1) / 2;
    return l.x1 <= mid + 2 ? "L" : l.x0 >= mid - 2 ? "R" : "X";
  };
  // 印刷的小号粗体字上下两行的字母粘成的一个连通块（1040 表第 1 页右栏"No. of boxes / checked on 6a"的"No."与"ch"、
  // "dependents / on 6c"的"depe"与"on 6c"，2026-12-06）：比字高一倍多，自成一个行段，两行其余的字各成一段，三段分成几块；
  // 它自己一块按手写算，按 20 pt 写出译文压在右栏上，旁边的印刷字还被当成碰着手写的标签。
  // 认法（表单页）：一个半到三个字高、左右六个字高以内的字形，它右边接着这两行其余的字：一行印刷字（字高的中位数不过一个
  // 字高的一成二，连降部不过一个字高的一成八）从它右端半个字高以内起、往右伸出一个字高以上，上沿对着它的上沿或下沿对着它的
  // 下沿（各差四成字高以内），它比这一行高出六成字高以上。另一头也要对上：另一行这样的字对着它的另一条边；或者它有两行那么高，
  // 是左对齐的一段字的行首——紧挨在它上面或下面的一行印刷字与它左端对齐（半个字高以内）。手写的字跟在标签后面（"ZIP code"
  // 后的"5"），标签在它左边，不算；格子里的手写数字（"13"）右边没有字，不算。
  // 认出来的字形归进对上的那一行（有上一行归上一行），两行的左端都伸到它的左端；行的字高不算它（typical）。在同一行的行段
  // 相并之前认：它夹在"No."与"of your"之间，按墨迹看像一道竖线，两段并不成一行
  if (formPage) {
    const tol = 0.4 * hLetter;
    const moves: Array<[typeof glyphs[number], Ln, Ln | undefined]> = [];
    for (const it of lines.flatMap((l) => l.items)) {
      const ht = it.y1 - it.y0;
      if (ht < 1.4 * hLetter || ht > 4 * hLetter || it.x1 - it.x0 > 6 * hLetter) continue;
      const printedRows = lines.filter((r) => typical(r) <= 1.2 * hLetter + 0.5 && r.y1 - r.y0 <= 1.8 * hLetter && !r.items.includes(it));
      // 大号的标题（字高的中位数一个半字高上下）两行粘在一起：两头对上的两行（两个字形以上，或一个粘连成两个字高宽的词）字高相近
      // （相差三成以内）、它不比两行加起来高出一个字高；它不算大括号（braceBetween）
      const headRows = lines.filter((r) => typical(r) > 1.2 * hLetter + 0.5 && typical(r) <= 1.8 * hLetter &&
        (r.items.length >= 2 || r.x1 - r.x0 >= 2 * hLetter) && !r.items.includes(it));
      const after = printedRows.filter((r) => r.x0 <= it.x1 + 0.5 * hLetter && r.x1 >= it.x1 + hLetter && r.x0 >= it.x0 - 0.5 * hLetter - (it.x1 - it.x0));
      const top = after.find((r) => Math.abs(r.y0 - it.y0) <= tol), bottom = after.find((r) => r !== top && Math.abs(r.y1 - it.y1) <= tol);
      // 两头都对上、左右挨着（半个字高以内或压着）的两行，不必往右接着（表头"(5) No. of months / lived in your home / in 1988"
      // 居中的"in 1988"在它下面）
      const touching = printedRows.filter((r) => r.x0 <= it.x1 + 0.5 * hLetter && r.x1 >= it.x0 - 0.5 * hLetter);
      const top2 = touching.find((r) => Math.abs(r.y0 - it.y0) <= tol);
      const bottom2 = top2 && touching.find((r) => r !== top2 && Math.abs(r.y1 - it.y1) <= tol && (r.y0 + r.y1) / 2 > (top2.y0 + top2.y1) / 2 + 0.5 * hLetter);
      const headTop = headRows.find((r) => r.x0 <= it.x1 + 0.5 * hLetter && r.x1 >= it.x1 + hLetter && Math.abs(r.y0 - it.y0) <= tol);
      const headBottom = headTop && lines.find((r) => r !== headTop && !r.items.includes(it) && (r.items.length >= 2 || r.x1 - r.x0 >= 2 * hLetter) &&
        r.x0 <= it.x1 + 0.5 * hLetter && r.x1 >= it.x1 + hLetter && Math.abs(r.y1 - it.y1) <= tol &&
        Math.abs(typical(r) - typical(headTop)) <= 0.3 * typical(headTop) && ht <= headTop.y1 - headTop.y0 + r.y1 - r.y0 + hLetter);
      if (!(top && bottom) && headTop && headBottom) { moves.push([it, headTop, headBottom]); continue; }
      if (ht > 3.2 * hLetter) continue;
      const row = top ?? bottom ?? top2;
      if (!row || ht < row.y1 - row.y0 + 0.6 * hLetter) continue;
      // 只对上一头的，要有两行那么高（打了叉的勾选框"☒ Form 3800 or"只比旁边的字高一点，不算）
      const leftEdge = (top || bottom) && ht >= 2 * (row.y1 - row.y0) - 0.2 * hLetter && printedRows.some((r) => Math.abs(r.x0 - it.x0) <= 0.5 * hLetter &&
        ((r.y1 >= it.y0 - hLetter && r.y1 <= it.y0 + tol) || (r.y0 >= it.y1 - tol && r.y0 <= it.y1 + hLetter)));
      if (top && bottom) moves.push([it, row, bottom]);
      else if (top2 && bottom2) moves.push([it, top2, bottom2]);
      else if (leftEdge) moves.push([it, row, undefined]);
    }
    // 挨着认出来的一块、上下沿都与它对齐的（同一处上下粘连的另一截字母）也是
    for (let grew = true; grew;) {
      grew = false;
      for (const it of lines.flatMap((l) => l.items)) {
        if (moves.some((m) => m[0] === it) || it.y1 - it.y0 < 1.4 * hLetter || it.y1 - it.y0 > 3.2 * hLetter) continue;
        const by = moves.find(([o]) => Math.max(o.x0 - it.x1, it.x0 - o.x1) <= 0.5 * hLetter && Math.abs(o.y0 - it.y0) <= tol && Math.abs(o.y1 - it.y1) <= tol);
        if (by) { moves.push([it, by[1], by[2]]); grew = true; }
      }
    }
    for (const [it, row, other] of moves) {
      const from = lines.find((l) => l.items.includes(it));
      if (!from) continue;
      stacked.add(it.id);
      twoRow.add(it.id);
      // 分行时已经并进了这一行（它是行首第一个字形）：行框的上下只按这一行别的字算，不罩住下一行
      if (from === row) {
        const own = row.items.filter((g) => !stacked.has(g.id));
        if (own.length) { row.y0 = Math.min(...own.map((g) => g.y0)); row.y1 = Math.max(...own.map((g) => g.y1)); }
        if (other) {
          other.x0 = Math.min(other.x0, it.x0);
          for (const g of other.items) reach.set(g.id, Math.min(reach.get(g.id) ?? Infinity, it.x0));
        }
        continue;
      }
      from.items = from.items.filter((g) => g !== it);
      if (from.items.length) {
        from.x0 = Math.min(...from.items.map((g) => g.x0)); from.x1 = Math.max(...from.items.map((g) => g.x1));
      }
      row.items.push(it);
      row.items.sort((a, b) => a.x0 - b.x0);
      for (const r of other ? [row, other] : [row]) r.x0 = Math.min(r.x0, it.x0);
      if (other) for (const g of other.items) reach.set(g.id, Math.min(reach.get(g.id) ?? Infinity, it.x0));
    }
    lines = lines.filter((l) => l.items.length);
  }
  // 同一行、同一栏的行段并成一行；隔着竖的表格线、框线的不并
  const ruleBetween = (a: Box, b: Box) => wallBetween(a, b);
  // 表单页：b 的字形都比印刷字高一截（一个字高的一成三五以上）、大半伸出 a 这一行印刷字的字身（见上，压在填写线上手写的"2"）
  const tallApart = (a: Ln, b: Ln) => typical(a) <= 1.2 * hLetter && typical(b) >= 1.35 * hLetter &&
    b.items.filter((it) => it.y1 - it.y0 >= 0.5 * hMed && !stacked.has(it.id)).every((it) => it.y1 - it.y0 >= 1.35 * hLetter && !coreHalf(it, a));
  for (let merged = true; merged;) {
    merged = false;
    lines.sort((a, b) => a.x0 - b.x0);
    outer: for (let i = 0; i < lines.length; i++) {
      for (let j = i + 1; j < lines.length; j++) {
        const a = lines[i], b = lines[j];
        if (b.x0 - a.x1 > 6 * hMed) continue;
        if (vOverlap(a, b) < 0.5 * Math.min(a.y1 - a.y0, b.y1 - b.y0)) continue;
        const sa = sideOf(a), sb = sideOf(b);
        if (sa !== sb && !(gutter && sa === "X" && sb === "X")) continue;
        if (ruleBetween(a, b) || (formPage && (acrossChannel(a, b) || braceBetween(a, b) || unlike(typical(a), typical(b)) || tallApart(a, b) || tallApart(b, a)))) continue;
        a.items.push(...b.items);
        a.x0 = Math.min(a.x0, b.x0); a.x1 = Math.max(a.x1, b.x1);
        a.y0 = Math.min(a.y0, b.y0); a.y1 = Math.max(a.y1, b.y1);
        lines.splice(j, 1);
        merged = true;
        break outer;
      }
    }
  }
  // 下划线式的连通块只留在宽度相合的行上：比这一行别的字左右多出两个字高以上的（表格线带着碰到它的字母）拿掉，留在底图上
  if (lined.size) {
    for (const l of lines) {
      if (!l.items.some((it) => lined.has(it as any))) continue;
      const own = l.items.filter((it) => !lined.has(it as any));
      const ox0 = Math.min(...own.map((it) => it.x0)), ox1 = Math.max(...own.map((it) => it.x1));
      l.items = l.items.filter((it) => !lined.has(it as any) || (own.length > 0 && it.x0 >= ox0 - 2 * hMed && it.x1 <= ox1 + 2 * hMed));
      if (l.items.length) { l.x0 = Math.min(...l.items.map((it) => it.x0)); l.x1 = Math.max(...l.items.map((it) => it.x1)); }
    }
    lines = lines.filter((l) => l.items.length);
  }
  // 表单页上一行跨过一道局部的栏间空白的，从空白处拆开（1.4.15）：1988 年 1040 表第 1 页右栏（"No. of your / children on 6c
  // / who:""● lived with you""● didn't live with"……）与左边受抚养人表的最后一栏（"(5) No. of months / lived in your home"、
  // 手写的月数"10"）只隔八到三十几 pt，中间没有竖线，同一行的并成一行、一块，译文把表头和右栏说明搅在一起（2026-12-06
  // 会话 1fd6a0a8）。认法：行里相邻两个字形之间空出一个字高的一成二以上；上下各八个字高以内，另有三行以上印刷字（两个字形
  // 以上，字高的中位数不过一个字高的一成三）的行首在空白右端一个字高以内——左对齐的一栏（表里一栏手写的数字不算）；这些行里
  // 压过空白中间的不过一行；空白右边这一截是印刷字（同上）
  if (formPage) {
    const printedLine = (o: Ln) => o.items.length >= 2 && typical(o) <= 1.3 * hLetter;
    const mid = (l: Ln) => (l.y0 + l.y1) / 2;
    const split: Ln[] = [];
    for (const l of lines) {
      const its = [...l.items].sort((a, b) => a.x0 - b.x0);
      const around = lines.filter((o) => o !== l && Math.abs(mid(o) - mid(l)) <= 8 * hLetter);
      let cur: typeof its = [], right = -Infinity;
      const pieces: Array<typeof its> = [];
      for (const [i, it] of its.entries()) {
        // 空白右边是印刷字才拆（手写的日期"Jan. 1,"与左边的签名照旧一行）
        const rest = its.slice(i);
        if (cur.length && it.x0 - right >= 1.2 * hLetter && rest.length >= 2 && realHeight(rest.map((g) => g.y1 - g.y0)) <= 1.3 * hLetter) {
          const g0 = right, g1 = it.x0, gm = (g0 + g1) / 2;
          const column = around.filter((o) => printedLine(o) && Math.abs(o.x0 - g1) <= hLetter).length;
          const crossing = around.filter((o) => o.items.some((p) => p.x0 < gm && p.x1 > gm)).length;
          if (column >= 3 && crossing <= 1) { pieces.push(cur); cur = []; }
        }
        cur.push(it);
        right = Math.max(right, it.x1);
      }
      pieces.push(cur);
      if (pieces.length === 1) { split.push(l); continue; }
      for (const p of pieces) split.push({ ...l, items: p, x0: Math.min(...p.map((it) => it.x0)), x1: Math.max(...p.map((it) => it.x1)),
        y0: Math.min(...p.map((it) => it.y0)), y1: Math.max(...p.map((it) => it.y1)) });
    }
    lines = split;
  }
  for (const l of lines) l.side = sideOf(l);

  // 本页行距：同一栏里上下相邻两行基线的距离的中位数。基线取行里各字形下沿的中位数：下伸的字母、下标、括号是少数，
  // 不会像行框的中线那样被引号、上下标带偏（2026-11-27：带 V_p、“pancake” 的行被当成另一段）
  const baseOf = new Map<Ln, number>();
  for (const l of lines) baseOf.set(l, median(l.items.map((it) => it.y1)));
  // 没量过基线的行段（表单页在引导点、行号处重新拆过的行段都是）按行框下沿算；行里有上下两行粘连的字形（twoRow）时，
  // 行框的下沿在下一行，按别的字形里最低的下沿算（标题"Adjustments / to Income"的基线落到下一行，字高量成 21 pt、字号推成 30 pt）
  const centre = (l: Ln) => {
    const b = baseOf.get(l);
    if (b !== undefined) return b;
    if (!l.items.some((it) => twoRow.has(it.id))) return l.y1;
    const own = l.items.filter((it) => !twoRow.has(it.id) && it.y1 - it.y0 >= 0.5 * hMed);
    return own.length ? Math.max(...own.map((it) => it.y1)) : l.y1;
  };
  // 碎墨迹（一两个点、逗号、扫描下来的短横：不过三个字形、不到一般行高的六成）不算一行：它们夹在两行之间，相邻两行的
  // 距离被它们切成两半，本页行距按半个行距算（2026-11-30 股东协议第 12 页：行距 13.4 pt 被算成 7.2 pt），之后整段的
  // 末行与上一行隔了 1.9 个"行距"，被拆成单独一块分开翻译，6.4 末句“向第三方发行该等未获认购股份”在拆开处丢了
  const usualH = median(lines.filter((l) => l.items.length >= 5).map((l) => l.y1 - l.y0)) || 2 * hMed;
  // 一排 i 上的点（“limited liability, with its”里八个 i 的点连成一"行"，1 pt 高）也是碎墨迹：不止三个，可每个都只有
  // 点那么大。当成一行时它夹在两行之间，下一行按"隔了半个行距"并不进上一行的块，悬挂缩进的一条拆成了两块（2026-12-01）
  const speck = (l: Ln) => (l.items.length <= 3 && l.y1 - l.y0 < 0.6 * usualH) ||
    (l.y1 - l.y0 < 0.35 * usualH && l.items.every((it) => it.y1 - it.y0 < 0.35 * hMed && it.x1 - it.x0 < 0.6 * hMed));
  // 碎墨迹先归到它挨着的行（上下 0.6 个字高、左右一个字距以内，取最近的）：i 上的点、行首的引号探出行框，单独成"行"时
  // 会按"下一行"并进上面一块（“Exchange Act” 一行的块带走了下一行 (i) 的点），也让下一块的行距按半行算、字号算成 7.5 pt
  {
    const real = lines.filter((l) => !speck(l));
    lines = lines.filter((sp) => {
      if (!speck(sp)) return true;
      let host: Ln | undefined, gap = Infinity;
      for (const l of real) {
        if (l.side !== sp.side || sp.x0 > l.x1 + gapX || sp.x1 < l.x0 - gapX) continue;
        // 表单页上隔着竖的表格线的短行不归（1040 表第 1 页受抚养人表头：第 2 栏的"if under"并进了第 3 栏的"(3) If age 5 …"）；
        // 只是碎点（都不到半个字高：手写日期的逗号、句点）的照旧
        if (formPage && (sp.x0 >= l.x1 || sp.x1 <= l.x0) && sp.items.some((it) => it.y1 - it.y0 >= 0.5 * hMed) && wallBetween(l, sp)) continue;
        const d = Math.max(l.y0 - sp.y1, sp.y0 - l.y1, 0);
        // 表单页上行的上面隔着三成半字高以上的不归：受抚养人社会安全号一栏的竖排虚点（":"）在第 29、30 行之间，归进第 30 行，
        // 块的上沿提到第 29 行的横线上，译文压着线（i 上的点离字只有一两成字高）
        if (formPage && sp.y1 <= l.y0 && d > 0.35 * hMed) continue;
        if (d <= 0.6 * hMed && d < gap) { host = l; gap = d; }
      }
      if (!host) return true;
      host.items.push(...sp.items);
      host.x0 = Math.min(host.x0, sp.x0); host.x1 = Math.max(host.x1, sp.x1);
      return false;
    });
  }
  // 表单页：行在引导点处断开（引导点留在底图上），行首的行号自成一个行段（见上）
  const keepOut = new Set<number>();
  if (formPage) {
    const out: Ln[] = [];
    const make = (items: Ln["items"], from: Ln): Ln => ({ x0: Math.min(...items.map((it) => Math.min(it.x0, reach.get(it.id) ?? Infinity))),
      y0: Math.min(...items.map((it) => it.y0)), x1: Math.max(...items.map((it) => it.x1)), y1: Math.max(...items.map((it) => it.y1)), items, side: from.side });
    // 引导点在行的基线上：按点的下沿与这一行字的基线（像样的字下沿的中位数）比，行里有高出一截的括号、格框时，
    // 上一行的引导点不会算到这一行（第 64 行"estimated"被第 63 行的引导点从中间切开）
    const baseline = (l: Ln) => median(l.items.filter((it) => it.y1 - it.y0 >= 0.5 * hMed).map((it) => it.y1)) || l.y1;
    const onRow = (r: Box, l: Ln) => Math.abs(r.y1 - baseline(l)) <= 0.45 * hMed;
    for (const l of lines) {
      // 行下紧贴着的虚线、细线的碎段（不到三成五字高、比高宽一半以上、在基线上下）不是字，不算这一行的字，块的范围不按它们定；
      // 句点宽高差不多，不算。点大小的小墨迹离同一行的字半个多字高的（引导点漏掉的几个、虚线的碎点）也是。
      // 落在块里的这些碎段仍归块（与块里别的小墨迹一样抹掉）：留在底图上，横在译文的那一行里，Alta Lex 排字时当成格框、
      // 把文本框挪开（第 61 行的译文被挤到右边、折成两行）
      const base = baseline(l);
      const big = l.items.filter((it) => it.y1 - it.y0 > 0.35 * hMed);
      const items = l.items.filter((it) => {
        if (leaderId.has(it.id)) return false;
        const thin = it.y1 - it.y0 <= 0.35 * hMed;
        if (thin && it.x1 - it.x0 >= 1.5 * (it.y1 - it.y0) && it.y0 >= base - 0.15 * hMed) return false;
        if (thin && it.x1 - it.x0 <= 0.6 * hMed && big.length && !big.some((g) => it.x0 - g.x1 <= 0.6 * hMed && g.x0 - it.x1 <= 0.6 * hMed)) return false;
        return true;
      }).sort((a, b) => a.x0 - b.x0);
      if (!items.length) continue;
      const runs = leaderRuns.filter((r) => r.x1 > l.x0 - hMed && r.x0 < l.x1 + hMed && onRow(r, l)).sort((a, b) => a.x0 - b.x0);
      let rest = items;
      for (const r of runs) {
        // 从引导点之前起头的字（连着下面虚线的括号）归前面一段
        const head = rest.filter((it) => it.x0 < r.x0);
        rest = rest.filter((it) => it.x0 >= r.x0);
        if (head.length) out.push({ ...make(head, l), leader: true });
      }
      if (rest.length) out.push(make(rest, l));
    }
    // 只由点、短横组成的行段（页眉下、第 61 行下的虚线）不是字，留在底图上
    lines = out.filter((l) => {
      if (!l.items.every((it) => it.y1 - it.y0 <= 0.45 * hMed)) return true;
      for (const it of l.items) keepOut.add(it.id);
      return false;
    });
    // 紧跟在同一行引导点后面的行段（"▶ 33a""▶ 33b ☐"，也可能是"Yes ☐ No ☐"）各是一项
    // 按行段自己的字形量（不按伸到上一行粘连字形左端的行框，见 reach：右栏"on 6a"被量成紧跟在左栏"check box 6a. . . ."的引导点后面）
    for (const l of lines) {
      const x0 = Math.min(...l.items.map((it) => it.x0));
      if (leaderRuns.some((r) => r.x1 <= x0 + 1 && x0 - r.x1 <= 4 * hMed && onRow(r, l))) l.afterLeader = true;
    }
    // 行首的行号：一行最前面的一个词（词内的字距不到半个字高），三个字形以内、不宽于 3.2 个字高，后面隔开 0.6 个字高以上；
    // 或自成一个行段的这样一个词，右边同一行有说明。
    // 有分节标题一栏时只看它右边（分节标题里"on page 18.)""and W-2P"的头一个词也排成一列）
    const firstWord = (l: Ln) => {
      const its = [...l.items].sort((a, b) => a.x0 - b.x0);
      let k = 1;
      while (k < its.length && its[k].x0 - its[k - 1].x1 <= 0.45 * hMed) k++;
      return { head: its.slice(0, k), rest: its.slice(k) };
    };
    // 行号与说明之间只隔一个词距（"11a Check if:"、右对齐的"b If someone"）时，按说明一栏的起点认：隔开 0.6 个字高以上的行号
    // 后面的说明最常见的起点（取整到 2 pt）。行号在它左边、后面的字从这一栏起头的，也是行号
    const cands: Array<{ l: Ln; head: Ln["items"]; rest: Ln["items"]; x0: number; x1: number; r0: number; next?: Ln; near?: boolean }> = [];
    for (const l of lines) {
      const { head, rest } = firstWord(l);
      const x0 = Math.min(...head.map((it) => it.x0)), x1 = Math.max(...head.map((it) => it.x1));
      if (head.length > 3 || x1 - x0 > 3.2 * hLetter || channels.some((c) => x0 < c.x1 - 1)) continue;
      if (rest.length) {
        const r0 = Math.min(...rest.map((it) => it.x0));
        cands.push({ l, head, rest, x0, x1, r0, near: r0 - x1 < 0.6 * hMed });
        continue;
      }
      // 行号与说明之间隔着一个勾选框（1040 表第 1 页报税身份"2 ☐ Married filing joint return"，隔开近七个字高，勾了的"5 ☒ Qualifying"七个半）也是：
      // 认不出行号，"3"被当成上一行缩进起头的段落的续行并进去，一项一项连成一大块（2026-12-06，会话 1fd6a0a8）
      const next = lines.filter((o) => o !== l && o.x0 >= x1 && o.x0 - x1 <= 8 * hMed && vOverlap(o, l) >= 0.5 * Math.min(o.y1 - o.y0, l.y1 - l.y0))
        .sort((a, b) => a.x0 - b.x0)[0];
      if (next) cands.push({ l, head, rest, x0, x1, r0: next.x0, next });
    }
    const mode = (vs: number[]) => {
      const n = new Map<number, number>();
      for (const v of vs) { const k = Math.round(v / 2) * 2; n.set(k, (n.get(k) ?? 0) + 1); }
      return [...n.entries()].sort((a, b) => b[1] - a[1])[0] ?? [Infinity, 0];
    };
    const [descStart] = mode(cands.filter((c) => !c.near).map((c) => c.r0));
    // 行号一栏：隔开的这些词最常见的左端（三个以上）。左端在这一栏（隔开的）、或在它与说明一栏之间、后面的字从说明一栏起头的
    // （右对齐的"b""c"、只隔一个词距的"11a"）是行号
    const [labelCol, labelCount] = mode(cands.filter((c) => !c.near).map((c) => c.x0));
    const aligned = (c: (typeof cands)[number]) => labelCount >= 3 &&
      ((!c.near && Math.abs(c.x0 - labelCol) <= 1.2 * hMed) || (c.x0 >= labelCol - hMed && c.x1 <= descStart - 0.2 * hMed && Math.abs(c.r0 - descStart) <= 0.6 * hMed));
    for (const c of cands.filter(aligned)) {
      if (c.next) { c.l.rowLabel = true; c.next.labelled = true; continue; }
      lines.push({ ...make(c.head, c.l), rowLabel: true });
      Object.assign(c.l, make(c.rest, c.l), { labelled: true, leader: c.l.leader });
    }
    // 有行号的一行被手写、勾选框切成几段时，后面的段也在这一行上，不是上一项的续行：第 5 行"Qualifying | widow(er) with
    // dependent child (year spouse died"的后一段并进了第 4 行两行的说明（2026-12-06，会话 1fd6a0a8）
    // 同一行：中线与行号相差半个字高以内，在行号右边三十个字高以内（右边另一栏的说明不算）
    const numbers = lines.filter((l) => l.rowLabel);
    for (const l of lines) {
      if (l.labelled || l.rowLabel) continue;
      if (numbers.some((r) => l.x0 >= r.x1 && l.x0 - r.x1 <= 30 * hMed &&
        Math.abs((r.y0 + r.y1) - (l.y0 + l.y1)) / 2 <= 0.5 * hMed)) l.labelled = true;
    }
  }
  const steps: number[] = [];
  for (const side of ["L", "R", "X"] as const) {
    const col = lines.filter((l) => l.side === side && !speck(l)).sort((a, b) => centre(a) - centre(b));
    for (let k = 1; k < col.length; k++) {
      const d = centre(col[k]) - centre(col[k - 1]);
      if (d > 0.8 * hMed && d < 4 * hMed && Math.min(col[k].x1, col[k - 1].x1) - Math.max(col[k].x0, col[k - 1].x0) > 0) steps.push(d);
    }
  }
  // 表单页上各栏交错，上下相邻又左右重叠的行没几对（1040 表第 1 页只有五六对），行距按这几对的中位数算，多一行手写、少一行
  // 就从 9.1 pt 跳到 7.7 pt，两行的说明（第 4 行"Head of household … / enter child's name here."）随之拆成两块。
  // 表单页的行距至少按一个半字高（一个字高的 1.45 倍）算：几行印刷字的行距不会比这更密
  const pagePitch = Math.max(median(steps) || 2 * hMed, formPage ? 1.45 * hLetter : 0);

  // 表格的格（2026-12-03 股东协议附表 1 股权结构：表头“Number of Issued Shares”“Shareholding Percentage”和各格的数字在格里
  // 居中，按本栏版心看不居中，译文贴着原文的左端，表头的译文一行靠左一行缩进；三行的公司名按两端对齐排，“D. E. SHAW
  // COMPOSITE”被拉开到满格）：块的左右两边各有一道竖线，从块的上沿上方到下沿下方（多出四分之一个字高，字母的竖笔够不着）
  // 贯穿，两道竖线之间在块的上方或下方（三个行距以内）有一道横线连着。返回两道竖线的位置（pt）
  const cellCache = new Map<Box, { x0: number; x1: number } | null>();
  const cellOf = (b: Box) => {
    if (cellCache.has(b)) return cellCache.get(b)!;
    const r0 = Math.max(0, py(b.y0 - 0.25 * hMed)), r1 = Math.min(h - 1, py(b.y1 + 0.25 * hMed)), rows = r1 - r0 + 1;
    // 表单页上不算字的笔画：顶着粗横线的一行字里，竖笔（l、4、括号）加上线，从块的上沿到下沿都有墨迹，被当成格的竖线，
    // 行号"15"的框放宽到 88–400 pt，盖住了右边这一行说明（2026-12-04 scan-line-form）
    const wallInk = (c: number, r: number) => dark(c, r) && !(formPage && textIds.has(label[Math.floor(r / f) * gw + Math.floor(c / f)]));
    const wallAt = (c: number) => {
      let miss = 0;
      for (let r = r0; r <= r1; r++) {
        if (wallInk(c, r) || wallInk(c - 1, r) || wallInk(c + 1, r)) continue;
        if (++miss > 0.1 * rows) return false;
      }
      return true;
    };
    const reach = Math.round(0.6 * w);
    let left = -1, right = -1;
    for (let c = px(b.x0) - 2, k = 0; c >= 1 && k < reach; c--, k++) if (wallAt(c)) { left = c; break; }
    for (let c = px(b.x1) + 2, k = 0; c < w - 1 && k < reach; c++, k++) if (wallAt(c)) { right = c; break; }
    let cell: { x0: number; x1: number } | null = null;
    if (left >= 0 && right > left) {
      const across = (r: number) => { let n = 0; for (let c = left; c <= right; c++) if (dark(c, r)) n++; return n >= 0.9 * (right - left + 1); };
      const span = Math.max(3, py(b.y0 + 3 * pagePitch) - py(b.y0));
      let ruled = false;
      for (let r = r0; r >= Math.max(0, r0 - span) && !ruled; r--) ruled = across(r);
      for (let r = r1; r <= Math.min(h - 1, r1 + span) && !ruled; r++) ruled = across(r);
      if (ruled) cell = { x0: box.x0 + ((left + 1) / w) * bw, x1: box.x0 + (right / w) * bw };
    }
    cellCache.set(b, cell);
    return cell;
  };
  interface Bk { lines: Ln[]; x0: number; y0: number; x1: number; y1: number }
  const blocks: Bk[] = [];
  const ruleUnder = (a: Box, b: Box) => floorBetween(a, b);
  // 每栏正文的左右边：五个字形以上的行，左边取一成分位、右边取九成分位（缩进的首行、短的末行不算数）
  const margins = new Map<string, { left: number; right: number }>();
  for (const side of ["L", "R", "X"] as const) {
    const full = lines.filter((l) => l.side === side && !speck(l) && l.items.length >= 5);
    if (full.length < 2) continue;
    const xs = full.map((l) => l.x0).sort((a, c) => a - c), xe = full.map((l) => l.x1).sort((a, c) => a - c);
    margins.set(side, { left: xs[Math.floor(0.1 * (xs.length - 1))], right: xe[Math.ceil(0.9 * (xe.length - 1))] });
  }
  // 首行缩进的一段：块里只有缩进的首行、排到了本栏的右边，下一行回到本栏的左边距（只有一小截也算）。按"左右重叠六成"
  // 与"比块宽出去的行不并"拆成两块分开翻译，句子从中间断开（2026-12-01 复测，股东协议首句“… is entered into on [____], /
  // 2013 among:”译成“于[____]订立：”“2013年由以下各方订立：”）。缩进 1.5 到 8 个字高；短的小标题（排不到右边）不算
  const indentedFirst = (b: Bk, p: Ln, l: Ln) => {
    const m = l.side ? margins.get(l.side) : undefined;
    if (b.lines.filter((x) => !speck(x)).length !== 1) return false;
    const indent = p.x0 - l.x0;
    if (indent < 1.5 * hMed || indent > 8 * hMed || p.items.length < 5) return false;
    if (m && Math.abs(l.x0 - m.left) <= hMed && p.x1 >= m.right - 2 * hMed) return true;
    // 本栏排满的正文行不多、量不出左右边的页（签署页：“IN WITNESS WHEREOF, each of the Parties hereto has duly executed this
    // Agreement / as of the day and year first above written.”下面全是靠右的签署栏，2026-12-03 认购协议第 33 页）：首行很长、
    // 没以句点收尾，下一行在它左边起头、不比它往右宽出去，也是首行缩进的一段
    return (!m || Math.abs(l.x0 - m.left) > hMed) && p.x1 - p.x0 >= 25 * hMed && !endsWithStop(p) && l.x1 <= p.x1 + 2 * hMed;
  };
  // 行尾是句点：最右边的字形右边、落在基线上的一个小点，它正上方（字的中腰）和正下方（逗号的尾巴）都没有墨迹。冒号、
  // 分号上面还有一点，逗号、分号下面有尾巴：只看那一个点，冒号的下点被当成句点，“条件如下：”与下面缩进的 (a) 拆开翻译
  // （2026-12-01 发布前审查）。点只看它自己那几列。小号字的句点不到 1.3 pt，拆连通块时当成噪点丢了，不在行里：到原图上
  // 最右一个字的右边找
  const endsWithStop = (l: Ln) => {
    const last = l.items.reduce((a, it) => (it.x1 > a.x1 ? it : a), l.items[0]);
    if (!last) return false;
    const base = centre(l);
    const inkAt = (c0: number, c1: number, ya: number, yb: number) => {
      let n = 0;
      for (let r = py(ya); r <= py(yb); r++) for (let c = c0; c <= c1; c++) if (dark(c, r)) n++;
      return n;
    };
    // 在 c0..c1 列里找基线上的第一个点，再看它那几列的上下
    const dotIn = (c0: number, c1: number) => {
      let d0 = -1, d1 = -1;
      for (let c = c0; c <= c1; c++) {
        const has = inkAt(c, c, base - 0.3 * hMed, base + 0.05 * hMed) > 0;
        if (has && d0 < 0) d0 = c;
        if (has) d1 = c;
        else if (d0 >= 0) break;
      }
      if (d0 < 0 || (d1 - d0 + 1) * (bw / w) > 0.45 * hMed) return false;
      return inkAt(d0, d1, base - hMed, base - 0.45 * hMed) === 0 && inkAt(d0, d1, base + 0.2 * hMed, base + 0.6 * hMed) === 0;
    };
    if (last.y1 - last.y0 <= 0.35 * hMed && last.x1 - last.x0 <= 0.45 * hMed && Math.abs(last.y1 - base) <= 0.25 * hMed)
      return dotIn(px(last.x0), px(last.x1) - 1);
    return dotIn(px(last.x1 + 0.1), px(last.x1 + 0.7 * hMed));
  };
  // 上一段到此为止、下一行另起一段：段与段之间没有空行时，按行距并成了一块（2026-12-01 复测，US20040163766A1 第 25 页：
  // 权利要求 6 的末项“… surrounding an aperture.”与权利要求 7 的首行挤在一个框里、7.5 pt，后半句另起一框；8 与 9 并成一块）。
  // 上一行以句点收尾，且
  //   - 没排到右边（末行），下一行比本栏左边距缩进 1.5 个字高以上（首行缩进、编号缩进）；或
  //   - 在本栏左边距、不是块里的第一行（悬挂缩进的一条，首行碰巧以句点收尾，后面缩进的是它的续行），块里一半以上的行
  //     在左边距，下一行比它缩进 1.5 到 8 个字高（排满的末行之后首行缩进的新段）。
  // 都居中的两行（标题）不算
  const paragraphEnds = (b: Bk, p: Ln, l: Ln) => {
    const m = l.side ? margins.get(l.side) : undefined;
    if (!m || speck(p) || !endsWithStop(p)) return false;
    if (Math.abs(l.x0 + l.x1 - p.x0 - p.x1) <= 2 * hMed && l.x0 > m.left + 2 * hMed) return false;
    const width = m.right - m.left;
    if (p.x1 <= m.right - 0.15 * width && l.x0 >= m.left + 1.5 * hMed) return true;
    const own = b.lines.filter((x) => !speck(x));
    const atMargin = (x: Ln) => Math.abs(x.x0 - m.left) <= hMed;
    return atMargin(p) && own[0] !== p && own.filter(atMargin).length >= 0.5 * own.length &&
      l.x0 - p.x0 >= 1.5 * hMed && l.x0 - p.x0 <= 8 * hMed;
  };
  // 行首的项目符号"●"：实心、近于方形、比字矮（半个到一个字高）、在字的半腰，后面隔着一个空格
  const bulletFirst = (l: Ln) => {
    const its = [...l.items].sort((a, b) => a.x0 - b.x0);
    if (its.length < 3) return false;
    const g = its[0], wd = g.x1 - g.x0, ht = g.y1 - g.y0;
    if (ht < 0.45 * hLetter || ht > hLetter || wd < 0.45 * hLetter || wd > hLetter || Math.abs(wd - ht) > 0.3 * Math.max(wd, ht)) return false;
    if (g.n / cell(g) < 0.6 || its[1].x0 - g.x1 < 0.3 * hMed) return false;
    const base = centre(l), mid = (g.y0 + g.y1) / 2;
    return mid >= base - 0.8 * hLetter && mid <= base - 0.15 * hLetter;
  };
  for (const l of [...lines].sort((a, b) => a.y0 - b.y0 || a.x0 - b.x0)) {
    let best: Bk | undefined, bestOv = 0;
    for (const b of blocks) {
      // 和块里最后一个成行的行比（碎墨迹并进了块，不当作上一行）
      const p = [...b.lines].reverse().find((x) => !speck(x)) ?? b.lines[b.lines.length - 1];
      if (p.side !== l.side) continue;
      const d = centre(l) - centre(p);
      // 表单页左边分节标题一栏：上下紧挨着的行（行与行的空隙不过半行高）并成一块（“Tax / Compu- / tation”“Please / Sign / Here”），
      // 宽窄不一也并；大号的标题与下面隔开一点的小字注（“Credits”与“(See Instructions on page 18.)”，“Other Taxes”与
      // “(Including Advance EIC Payments)”）各是一块
      if (formPage && channels.some((c) => p.x1 <= c.x1 - 0.5 && l.x1 <= c.x1 - 0.5)) {
        const ov = Math.min(l.x1, p.x1) - Math.max(l.x0, p.x0), gap = l.y0 - p.y1;
        if (ov > 0 && d > 0 && gap <= Math.max(2.5, 0.55 * Math.min(l.y1 - l.y0, p.y1 - p.y0)) && ov + p.x1 > bestOv) { best = b; bestOv = ov + p.x1; }
        continue;
      }
      // 表单页：上下不重叠、中线相隔八成字高以上的两行也算上下两行，不论行距：行距按为数不多的几对行取中位数，少了一行手写
      // （留在底图上）就从 12.5 pt 跳到 13.0 pt，格里挤着的表头"(e) Method / of / figuring depreciation"（行距一个字高）
      // 拆成三块（2026-12-07，1988 年 Form 4562）
      const stackedRows = formPage && l.y0 >= p.y1 - 0.15 * hLetter && d >= 0.8 * hLetter;
      if ((d < 0.5 * pagePitch && !stackedRows) || d > 1.3 * pagePitch) continue;
      // 表单页：大括号两边的行不并成一块（见 braces）；以"●"起头的一行是另一条（第 34 行括号里的两条）
      if (formPage && (braceBetween(p, l) || bulletFirst(l))) continue;
      if (paragraphEnds(b, p, l)) continue;
      // 表单页：接着引导点的一行、有自己行号的一行各是一项，不与上一行并成一段
      if (formPage && (p.leader || l.labelled || p.rowLabel || l.rowLabel || p.afterLeader || l.afterLeader || unlike(typical(p), typical(l)))) continue;
      // 表单页：比块的左端靠右一大截（六个字高以上、块宽的四分之一以上）起头、又不居中的短行，是另一栏的标签，不是这一段的续行
      // （签名栏上方的"Your occupation"并进了上面两行声明，译文末尾多出"日期 您的职业"，2026-12-04 会话 b5230d7c）
      // 碰巧在块的正中下方的短词（"Date"）也是：居中的续行至少有块宽的四分之一
      if (formPage && l.x0 - b.x0 > Math.max(6 * hMed, 0.25 * (b.x1 - b.x0)) &&
        (Math.abs(l.x0 + l.x1 - b.x0 - b.x1) > 4 * hMed || l.x1 - l.x0 < 0.25 * (b.x1 - b.x0))) continue;
      const ov = Math.min(l.x1, p.x1) - Math.max(l.x0, p.x0);
      // 表单页：有行号的一行（"24 Reimbursed …"）不接左边一截分节标题（"Adjustments"断下的"nts"）当首行缩进的续行。
      // 整行在左边、隔着表格竖线的也不是续行（1.4.19）：ABB 登记摘录备注一栏，左边编号栏里下一条记录的编号“1”接在上一条
      // 记录后面当了续行，块跨过竖线、盖住了编号栏，又往下够到了再下一条（2026-12-09 会话 60464e6d）
      if (indentedFirst(b, p, l) && !ruleUnder(p, l) && !(formPage && p.labelled) && !ruledApart(l, p)) {
        if (ov + p.x1 > bestOv) { best = b; bestOv = ov + p.x1; }
        continue;
      }
      if (ov < 0.6 * Math.min(l.x1 - l.x0, p.x1 - p.x0)) continue;
      // 比块宽出去的行不并（另一栏、旁边的格），居中排的除外：表头格里"Center / Divergence / Angle"一行比一行宽，
      // 中线对齐（图 9，2026-11-27）
      // 只限宽窄相近的行：居中的短标题（“RECITALS”）下面紧接着一行通栏的正文，中线也对得上，却是另一段
      const centred = Math.abs(l.x0 + l.x1 - b.x0 - b.x1) <= 2 * hMed && l.x1 - l.x0 <= 3 * (b.x1 - b.x0);
      // 同一格里左端对齐的行照并（格里的公司名折成长短不一的三行：“NORTHWIND COMPOSITE / INVESTMENTS ASIA 8 (CAYMAN) /
      // LIMITED”，第二行比第一行宽出去）
      const pc = cellOf(p), lc = pc && Math.abs(l.x0 - p.x0) <= hMed ? cellOf(l) : null;
      const sameCell = !!(pc && lc && Math.abs(pc.x0 - lc.x0) <= 2 && Math.abs(pc.x1 - lc.x1) <= 2);
      if ((!centred && !sameCell && (l.x0 < b.x0 - 2 * hMed || l.x1 > b.x1 + 2 * hMed)) || ruleUnder(p, l)) continue;
      if (ov > bestOv) { best = b; bestOv = ov; }
    }
    if (!best) { blocks.push({ lines: [l], x0: l.x0, y0: l.y0, x1: l.x1, y1: l.y1 }); continue; }
    best.lines.push(l);
    best.x0 = Math.min(best.x0, l.x0); best.x1 = Math.max(best.x1, l.x1);
    best.y0 = Math.min(best.y0, l.y0); best.y1 = Math.max(best.y1, l.y1);
  }
  const blockTypical = (b: Bk) => realHeight(b.lines.flatMap((l) => l.items.filter((it) => !stacked.has(it.id)).map((it) => it.y1 - it.y0)));
  // 与更大的块大半重叠的块并进去（没并进行里的零星行段）：否则识别时大块的框里也看得到这几个字，换成文字后会重复
  for (let merged = true; merged;) {
    merged = false;
    blocks.sort((a, b) => (b.x1 - b.x0) * (b.y1 - b.y0) - (a.x1 - a.x0) * (a.y1 - a.y0));
    outer: for (let i = 0; i < blocks.length; i++) {
      for (let j = i + 1; j < blocks.length; j++) {
        const a = blocks[i], b = blocks[j];
        const ix = Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0), iy = Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0);
        if (ix <= 0 || iy <= 0 || ix * iy < 0.3 * (b.x1 - b.x0) * (b.y1 - b.y0)) continue;
        // 表单页：手写的字与压在它上面、旁边的印刷小字各是一块（见上）
        if (formPage && unlike(blockTypical(a), blockTypical(b))) continue;
        a.lines.push(...b.lines);
        a.lines.sort((x, y) => centre(x) - centre(y));
        a.x0 = Math.min(a.x0, b.x0); a.x1 = Math.max(a.x1, b.x1);
        a.y0 = Math.min(a.y0, b.y0); a.y1 = Math.max(a.y1, b.y1);
        blocks.splice(j, 1);
        merged = true;
        break outer;
      }
    }
  }
  // 零星的小块（i 的点、重音、上标挤出来的一两个字形）：并进挨着的块（四周半个字高以内）
  const usualLine = median(blocks.flatMap((b) => b.lines.filter((l) => l.items.length >= 5).map((l) => l.y1 - l.y0))) || 2 * hMed;
  for (let i = blocks.length - 1; i >= 0; i--) {
    const b = blocks[i];
    if (b.lines.reduce((n, l) => n + l.items.length, 0) > 3 || b.y1 - b.y0 >= 0.8 * usualLine) continue;
    const cx = (b.x0 + b.x1) / 2, cy = (b.y0 + b.y1) / 2, m = 0.6 * hMed;
    // 表单页上在块的末行下面的不并（签名栏上方的"Date"并进了上面的声明）
    const host = blocks.find((o) => o !== b && cx >= o.x0 - m && cx <= o.x1 + m && cy >= o.y0 - m && cy <= o.y1 + (formPage ? 0 : m) && o.lines.reduce((n, l) => n + l.items.length, 0) > 3 &&
      !(formPage && unlike(blockTypical(o), blockTypical(b))));
    if (!host) continue;
    host.lines.push(...b.lines);
    host.lines.sort((x, y) => centre(x) - centre(y));
    host.x0 = Math.min(host.x0, b.x0); host.x1 = Math.max(host.x1, b.x1);
    host.y0 = Math.min(host.y0, b.y0); host.y1 = Math.max(host.y1, b.y1);
    blocks.splice(i, 1);
  }
  // 表格一栏里一条一条的记录（1.4.19）：左边隔着竖线的一栏是每条记录的编号（不过三个字形，与这条记录的首行同一基线），
  // 编号对着的行各起一块。2026-12-09 会话 60464e6d 的 ABB 登记摘录（照片，一页的表格没有横线隔开各条）：备注一栏 13 条记录
  // 并成一块 36 行，右边日期一栏 31 行（各有编号）并成一块，译文按段落排进块里，与左边的编号对不上行。
  // 编号一栏里还有对不着任何一行字的编号（诉状纸左边每行一个的行号，空行、标题旁边也有）时不拆：那是行号，不是记录的编号。
  // 表单页另有按行号拆行的规则，不走这里
  if (!formPage) {
    const lineOf = new Map<number, Ln>(), blockOf = new Map<Ln, Bk>();
    for (const b of blocks) for (const l of b.lines) { blockOf.set(l, b); for (const it of l.items) lineOf.set(it.id, l); }
    const allLines = blocks.flatMap((b) => b.lines.filter((l) => !speck(l)));
    const labelSized = (g: Box & { id: number }) => g.y1 - g.y0 >= 0.5 * hLetter && g.y1 - g.y0 <= 1.6 * hLetter && (lineOf.get(g.id)?.items.length ?? 0) <= 3;
    const rowLabel = (b: Bk, l: Ln) => {
      const base = centre(l);
      const near = glyphs.filter((g) => {
        const host = lineOf.get(g.id);
        return (!host || blockOf.get(host) !== b) && labelSized(g) && g.x1 <= l.x0 - 0.2 * hMed && g.x1 >= l.x0 - 6 * hMed && Math.abs(g.y1 - base) <= 0.35 * hMed;
      });
      if (!near.length || near.length > 3) return undefined;
      const right = near.reduce((a, g) => (g.x1 > a.x1 ? g : a));
      const first = l.items.reduce((a, it) => (it.x0 < a.x0 ? it : a));
      if (!wallBetween(right, first)) return undefined;
      return { x0: Math.min(...near.map((g) => g.x0)), x1: right.x1, y1: base };
    };
    for (let i = blocks.length - 1; i >= 0; i--) {
      const b = blocks[i];
      const own = b.lines.filter((l) => !speck(l)).sort((x, y) => centre(x) - centre(y));
      if (own.length < 3) continue;
      const labels = own.map((l) => rowLabel(b, l));
      const at = own.map((_, k) => k).filter((k) => labels[k]);
      if (at.length < 2 || !at.some((k) => k > 0)) continue;
      // 编号一栏：各个编号的左右范围（放宽一个字高），整页这一栏里成编号大小的字形按基线分行，对不着任何一行字的算行号
      const lx0 = Math.min(...at.map((k) => labels[k]!.x0)) - hMed, lx1 = Math.max(...at.map((k) => labels[k]!.x1)) + hMed;
      const strip = glyphs.filter((g) => labelSized(g) && (g.x0 + g.x1) / 2 >= lx0 && (g.x0 + g.x1) / 2 <= lx1).sort((a, c) => a.y1 - c.y1);
      const stripRows: number[] = [];
      for (const g of strip) if (!stripRows.length || g.y1 - stripRows[stripRows.length - 1] > 0.35 * hMed) stripRows.push(g.y1);
      const orphans = stripRows.filter((y) => !allLines.some((l) => l.x0 > lx1 - hMed && Math.abs(centre(l) - y) <= 0.35 * hMed)).length;
      if (orphans >= 2 && orphans >= 0.2 * stripRows.length) continue;
      const pieces: Bk[] = [];
      for (const [k, l] of own.entries()) {
        if (k === 0 || labels[k]) pieces.push({ lines: [], x0: Infinity, y0: Infinity, x1: -Infinity, y1: -Infinity });
        pieces[pieces.length - 1].lines.push(l);
      }
      // 碎墨迹归到基线最近的一块
      for (const l of b.lines.filter((x) => speck(x))) {
        const c = centre(l);
        const host = pieces.reduce((a, p) => (Math.min(...p.lines.map((x) => Math.abs(centre(x) - c))) < Math.min(...a.lines.map((x) => Math.abs(centre(x) - c))) ? p : a));
        host.lines.push(l);
      }
      for (const p of pieces) {
        p.lines.sort((x, y) => centre(x) - centre(y));
        for (const l of p.lines) { p.x0 = Math.min(p.x0, l.x0); p.y0 = Math.min(p.y0, l.y0); p.x1 = Math.max(p.x1, l.x1); p.y1 = Math.max(p.y1, l.y1); }
      }
      blocks.splice(i, 1, ...pieces);
    }
  }
  const keep = blocks.filter((b) => {
    const items = b.lines.reduce((n, l) => n + l.items.length, 0);
    // 竖排的字：一行一个字形、块又细又高；竖排的一个词（转了 90° 的页眉里的 "2004"）：高是宽的两倍以上、每行不过两个字形
    if (b.lines.length >= 3 && median(b.lines.map((l) => l.items.length)) <= 1.5 && b.y1 - b.y0 > 3 * (b.x1 - b.x0)) return false;
    if (b.y1 - b.y0 > 2 * (b.x1 - b.x0) && b.y1 - b.y0 > 1.5 * hMed && median(b.lines.map((l) => l.items.length)) <= 2) return false;
    // 孤立的小墨迹（污点、半个标点）
    return items >= 2 || b.y1 - b.y0 >= 0.6 * hMed;
  });
  if (!keep.length) return undefined;

  // 行距只看像样的行（5 个字形以上）：并进块里的上下标、零星行段夹在中间会把行距算小
  const pitchOf = (b: Bk) => {
    const own = b.lines.filter((l) => !speck(l));
    const full = own.filter((l) => l.items.length >= 5 || own.length <= 3).sort((x, y) => centre(x) - centre(y));
    // 同一行里分开的两段（表里一行的左右两格、隔得很开的数值）基线差不多，不算行距
    const steps = full.slice(1).map((l, k) => centre(l) - centre(full[k])).filter((d) => d > 0.5 * hMed);
    if (!steps.length) return 0;
    // 基线落在网格上（300 dpi 的图每格约 0.5 pt）：9.9 pt 的行距量出来是 9.6、10.1 交替，取中位数总偏向一边。
    // 取中位数上下一成半以内的平均值（段与段之间的空行不算）
    const m = median(steps), near = steps.filter((d) => Math.abs(d - m) <= 0.15 * m);
    return near.reduce((a, d) => a + d, 0) / near.length;
  };
  // 字号按字高推：字高取"基线以上的高度"靠上的一段，即大写字母、升部、括号的高度，常见的正文字体是字号的 0.66–0.76，按 0.7 算。
  // 小写为主的正文行与全大写的页眉、附图号量的是同一个高度，下伸的字母只算基线以上的部分。
  // 不按行距推：专利公报正文的行距只有字号的 1.03 倍（9.6 pt 的字、9.9 pt 的行距），按"行距 ≈ 1.2 倍字号"推小了一成半；
  // 也不取字形高度的中位数：正文行量到的是 x 高度、全大写的行是大写高度，单行的页眉按正文的比例换算大了四成（2026-11-27）。
  // 多行块的字号不超过行距（字比行距大，行就叠在一起了）
  // 取上 30% 到上 5% 之间的平均值：字框落在约 0.5 pt 的网格上，单取一个分位数，字高就差出一成（字号在 8.5 与 9.5 之间跳）
  const capOf = (b: Bk) => {
    // 目录的引导点不算：一行“SHARE CAPITAL ………… 4”里一百个点、七个字母，按分位数取到的全是点，字高量成 3.5 pt、
    // 字号推成 5 pt（2026-12-01 复测，股东协议目录第 2–5、7、8、11、12 条的译文只有别的条目一半大）。只在点占了
    // 一半以上时去掉：正文里的句号、逗号去掉了，分位数往上移，正文的字号跟着变大
    // 上下两行粘连的字形（twoRow）不算：归在下一行时从下一行的基线量到上一行的顶，量出两行高
    const all = b.lines.flatMap((l) => l.items.filter((it) => !twoRow.has(it.id)).map((it) => ({ d: centre(l) - it.y0, tiny: it.y1 - it.y0 < 0.5 * hLetter })));
    const dotted = all.filter((x) => x.tiny).length >= 0.5 * all.length && all.some((x) => !x.tiny);
    const v = all.filter((x) => !dotted || !x.tiny).map((x) => x.d).filter((x) => x > 0.3 * hMed).sort((x, y) => x - y);
    if (!v.length) return hMed;
    const top = v.slice(Math.floor(0.7 * v.length), Math.max(Math.floor(0.7 * v.length) + 1, Math.ceil(0.95 * v.length)));
    return top.reduce((a, x) => a + x, 0) / top.length;
  };
  const half = (v: number) => Math.round(v * 2) / 2;
  // 正文的字高按全页算：同一种正文，各段单独量出来的字高差一两个网格（0.5 pt），字号就在 9 与 9.5 之间跳。三行以上的块
  // 取全页的中位数，字高与它相差一成以内的多行块都按它算；标题、页眉、表格里的数值仍按各自的字高
  const bodyCap = median(keep.filter((b) => b.lines.filter((l) => l.items.length >= 5).length >= 3).map(capOf));
  // 目录各条也按同一个字高算：同一种字，各条单独量出来在 11.5、12.5、13.5 pt 之间跳，译文看着大小不一（2026-12-01 复测，
  // 股东协议目录）。三条以上带引导点的单行块算目录行，与它们同在一行（条号）或同一栏（折行的条目名）、字高相差一成五以内的块
  // 都按目录行的中位数算；目录以外的块不动
  const dottedRow = (b: Bk) => {
    if (b.lines.length !== 1) return false;
    const items = b.lines[0].items, tiny = items.filter((it) => it.y1 - it.y0 < 0.5 * hLetter).length;
    return tiny >= 8 && tiny >= 0.5 * items.length && tiny < items.length;
  };
  const tocRows = keep.filter(dottedRow);
  const tocCap = tocRows.length >= 3 ? median(tocRows.map(capOf)) : 0;
  const tocX0 = tocRows.length ? median(tocRows.map((b) => b.x0)) : 0;
  const inToc = (b: Bk) =>
    tocCap > 0 && b.lines.length <= 2 &&
    (dottedRow(b) || Math.abs(b.x0 - tocX0) <= 2 * hLetter || tocRows.some((t) => Math.min(t.y1, b.y1) - Math.max(t.y0, b.y0) >= 0.5 * Math.min(t.y1 - t.y0, b.y1 - b.y0))) &&
    b.y0 >= Math.min(...tocRows.map((t) => t.y0)) - 3 * hLetter && b.y1 <= Math.max(...tocRows.map((t) => t.y1)) + 3 * hLetter;
  const heightOf = (b: Bk) => {
    const own = capOf(b);
    if (inToc(b) && Math.abs(own - tocCap) <= 0.15 * tocCap) return tocCap;
    return bodyCap && b.lines.filter((l) => l.items.length >= 5).length >= 2 && Math.abs(own - bodyCap) <= 0.1 * bodyCap ? bodyCap : own;
  };
  // 阅读顺序：通栏的块（跨栏的标题、栏间距里的页码）和横贯全页的大段空白（页眉行与正文之间，1.5 倍行距以上）把页面分成
  // 上下几段，每段里先左栏从上到下、再右栏从上到下。按纵坐标排时左右栏交错（左栏 [0001] 后面是右栏的 [0007]），
  // 按块的先后翻译时上下文跳来跳去，栏尾接到下一栏的句子也断开；页眉行右边的日期也不该排到左栏正文的后面
  const cuts: number[] = [];
  {
    let reach = -Infinity;
    for (const b of [...keep].sort((a, c) => a.y0 - c.y0)) {
      if (reach > -Infinity && b.y0 - reach >= 1.5 * pagePitch) cuts.push((reach + b.y0) / 2);
      reach = Math.max(reach, b.y1);
    }
  }
  const bandOf = (b: Bk) => cuts.filter((c) => c < b.y0).length;
  const sideB = (b: Bk) => (gutter && b.x0 >= gutter.x0 - 1 && b.x1 <= gutter.x1 + 1 ? "X" : sideOf(b));
  // 栏里按行排：上下大半重叠的块（表里同一行的格、一行里分开的两段）从左到右，不按上沿差的一两个像素排
  // （图 9 表头的三格按上沿排成了从右到左，2026-11-27）
  const rows = (bs: Bk[]) => {
    const sorted = [...bs].sort((a, c) => a.y0 - c.y0 || a.x0 - c.x0), res: Bk[] = [];
    for (let i = 0; i < sorted.length;) {
      const head = sorted[i];
      let j = i + 1;
      while (j < sorted.length && Math.min(head.y1, sorted[j].y1) - Math.max(head.y0, sorted[j].y0) >= 0.5 * Math.min(head.y1 - head.y0, sorted[j].y1 - sorted[j].y0)) j++;
      res.push(...sorted.slice(i, j).sort((a, c) => a.x0 - c.x0));
      i = j;
    }
    return res;
  };
  const ordered: Bk[] = [];
  let band: Bk[] = [], at = 0;
  const flush = () => { ordered.push(...rows(band.filter((b) => sideB(b) !== "R")), ...rows(band.filter((b) => sideB(b) === "R"))); band = []; };
  for (const b of [...keep].sort((a, c) => bandOf(a) - bandOf(c) || a.y0 - c.y0 || a.x0 - c.x0)) {
    if (bandOf(b) !== at) { flush(); at = bandOf(b); }
    if (gutter && sideB(b) === "X") { flush(); ordered.push(b); } else band.push(b);
  }
  flush();
  // 版面位置（块的范围扩到完整字形之前定下来）：栏、第几段、页眉页脚
  // 行数：同一基线上被隔开的几段（字母碰到表格线，“Percenta｜e”）算一行
  const realLines = (b: Bk) => {
    // 行的上下沿不算上下两行粘连的字形（twoRow）：它够到另一行，"(Including / Advance EIC / Payments)"三行被量成互相重叠、
    // 算成一行；块的行数又是全页判断粗体的基准（两行以上的块），少了一块，基准挪一点，第 2 页行号 41、47、57、58 不再标粗体
    const span = (l: Ln) => {
      const own = l.items.filter((it) => !twoRow.has(it.id));
      return own.length && own.length < l.items.length
        ? { y0: Math.min(...own.map((it) => it.y0)), y1: Math.max(...own.map((it) => it.y1)) } : { y0: l.y0, y1: l.y1 };
    };
    const rows = b.lines.map(span).filter((l) => l.y1 - l.y0 >= 0.5 * hMed).sort((a, c) => a.y0 - c.y0);
    let n = 0;
    for (let k = 0; k < rows.length; k++) {
      if (rows.slice(0, k).some((q) => Math.min(q.y1, rows[k].y1) - Math.max(q.y0, rows[k].y0) >= 0.5 * Math.min(q.y1 - q.y0, rows[k].y1 - rows[k].y0))) continue;
      n++;
    }
    return n || 1;
  };
  const place = new Map<Bk, { col: "L" | "R" | "X"; band: number }>(ordered.map((b) => [b, { col: sideB(b), band: bandOf(b) }]));
  const furnitureBands = new Set<number>();
  {
    const used = [...new Set(ordered.map(bandOf))].sort((a, c) => a - c);
    if (used.length > 1) {
      const top = ordered.filter((b) => bandOf(b) === used[0]), bottom = ordered.filter((b) => bandOf(b) === used[used.length - 1]);
      if (top.every((b) => realLines(b) === 1) && Math.max(...top.map((b) => b.y1)) <= box.y0 + 0.12 * bh) furnitureBands.add(used[0]);
      if (bottom.every((b) => realLines(b) === 1) && Math.min(...bottom.map((b) => b.y0)) >= box.y0 + 0.9 * bh) furnitureBands.add(used[used.length - 1]);
    }
  }
  // 每个连通块属于哪一块（从 1 起）：块图只画这一块自己的字，框与框有重叠时，换成文字后不会在别的框里留下这几个字的影子
  const owner = new Uint16Array(components + 1);
  const out: ScanTextBlock[] = [];
  // 块的范围按其中字形的完整外接框算：行框的高度封了顶（不让一行吞掉上下行），连着下划线的字母、高括号会伸出行框；
  // 按行框裁图会把伸出去的部分裁掉，底图上又已抹掉——那几个字就没了（图 8 标题里的 p 和括号，2026-11-27）
  for (const b of ordered) for (const l of b.lines) for (const it of l.items) {
    b.x0 = Math.min(b.x0, it.x0); b.x1 = Math.max(b.x1, it.x1);
    b.y0 = Math.min(b.y0, it.y0); b.y1 = Math.max(b.y1, it.y1);
  }
  ordered.forEach((b, k) => { for (const l of b.lines) for (const it of l.items) owner[it.id] = k + 1; });
  // 整个落在块里、没分进行的小墨迹归这一块：比 1.3 pt 小、拆连通块时当成噪点丢掉的（i 上的点、小号字的句点、扫描的污点），
  // 没分进行的零星字形，以及块里的细线（与字分开的下划线）。块图是白底的，不归进来时块图里的 i 没有点（识别成 ı），
  // 底图上的点又被块图盖住，换成译文后散在译文上（US20040163766A1 的正文，每页上千个像素，2026-11-27）。
  // 图形连通块（附图、表格线）不动
  // 首行 i 上的点、行尾的句点会探出字形的外接框一点：小墨迹放宽到块外 0.4 个字高，归进来后块的范围跟着扩大
  {
    const graphic = new Uint8Array(components + 1), glyph = new Uint8Array(components + 1);
    for (const it of kept) (it.kind === "graphic" ? graphic : glyph)[it.id] = 1;
    // 签名的笔画（认作手写的字形）落在块的框里、却在块里各行的左右以外的，不归块：签署栏那一块的框伸到上面一行的行尾，
    // 盖住了签名里的一小笔（“Huang”的“ua”，夹在 H 与带降部的“ng”之间，在“in the presence of:”的行尾以外），归进去，
    // 块换成译文时连同它一起抹掉（2026-12-01 复测，scan-witness 第三组）。在某一行左右以内的（行里的逗号）照旧归块
    const hand = new Uint8Array(components + 1);
    for (const it of kept) if (inScribble.has(it)) hand[it.id] = 1;
    const grow: Array<[number, number, number, number] | undefined> = ordered.map(() => undefined);
    for (let id = 1; id <= components; id++) {
      if (owner[id] || graphic[id] || leaderId.has(id) || keepOut.has(id)) continue;
      const cp = comps[id - 1];
      const x0 = box.x0 + cp.c0 * ux, y0 = box.y0 + cp.r0 * uy, x1 = box.x0 + (cp.c1 + 1) * ux, y1 = box.y0 + (cp.r1 + 1) * uy;
      const m = !glyph[id] && x1 - x0 < 1.3 && y1 - y0 < 1.3 ? Math.max(0.5, 0.4 * hMed) : 0.5;
      const k = ordered.findIndex((b) => x0 >= b.x0 - m && x1 <= b.x1 + m && y0 >= b.y0 - m && y1 <= b.y1 + m);
      if (k < 0) continue;
      if (hand[id] && !ordered[k].lines.some((l) => (y0 + y1) / 2 >= l.y0 - 0.3 * hLetter && (y0 + y1) / 2 <= l.y1 + 0.3 * hLetter &&
        x1 >= l.x0 - 0.5 * hLetter && x0 <= l.x1 + 0.5 * hLetter)) continue;
      owner[id] = k + 1;
      const g = grow[k] ?? [x0, y0, x1, y1];
      grow[k] = [Math.min(g[0], x0), Math.min(g[1], y0), Math.max(g[2], x1), Math.max(g[3], y1)];
    }
    for (const [k, g] of grow.entries()) {
      if (!g) continue;
      const b = ordered[k];
      b.x0 = Math.min(b.x0, g[0]); b.y0 = Math.min(b.y0, g[1]); b.x1 = Math.max(b.x1, g[2]); b.y1 = Math.max(b.y1, g[3]);
    }
  }
  // 下划线（2026-12-01 复测，股东协议第 1 页标题、“RECITALS”、“1.1 Definitions.”）：与字分开、贴在一行字下面的细横线，
  // 全大写、没有下降字母的一行，线落在块的范围以外，不归任何块，留在底图上：换成译文后译文比原文短的线比字长，长的字跑到线外。
  // 带下降字母的小标题（“Board Composition.”）线和 p 连成一个连通块，跟着字归进块、抹掉了，译文却没有下划线——同一份译文里
  // 两种结果。认法：横躺着的细长连通块（不到三成字高粗、一个半字高以上长），上沿在某一行的基线上下（基线以上一成五字高到
  // 以下六成字高），七成以上落在这一行的左右范围里（表格线、填空的长线伸出行外，不算）。归进这一块（底图上抹掉，块图里有），
  // 记下每行划了线的范围：各行都划了线的写 "all"；只有首行开头一段的写这一段在首行的起止；别的写 "part"
  const underlines: Array<ScanTextBlock["underline"]> = ordered.map(() => undefined);
  {
    const inLine = new Uint8Array(components + 1);
    for (const b of ordered) for (const l of b.lines) for (const it of l.items) inLine[it.id] = 1;
    const graphicId = new Uint8Array(components + 1);
    for (const it of kept) if (it.kind === "graphic" || inScribble.has(it)) graphicId[it.id] = 1;
    const rowsOf = ordered.map((b) => b.lines.filter((l) => l.y1 - l.y0 >= 0.5 * hMed).sort((x, y) => centre(x) - centre(y)));
    const spans = rowsOf.map((rows) => rows.map((l) => l.items.filter((it) => lined.has(it as any)).map((it) => [it.x0, it.x1] as [number, number])));
    const thinMax = Math.max(2.5, 0.35 * hLetter);
    for (let id = 1; id <= components; id++) {
      if (inLine[id] || graphicId[id]) continue;
      const cp = comps[id - 1];
      const x0 = box.x0 + cp.c0 * ux, y0 = box.y0 + cp.r0 * uy, x1 = box.x0 + (cp.c1 + 1) * ux, y1 = box.y0 + (cp.r1 + 1) * uy;
      if (y1 - y0 > Math.max(thinMax, 0.012 * (x1 - x0)) || x1 - x0 < 1.5 * hLetter || x1 - x0 < 4 * (y1 - y0)) continue;
      let best: [number, number] | undefined, dist = Infinity;
      for (const [k, rows] of rowsOf.entries()) {
        if (owner[id] && owner[id] !== k + 1) continue;
        for (const [r, l] of rows.entries()) {
          const base = centre(l), d = y0 - base;
          if (d < -0.15 * hLetter || d > 0.6 * hLetter) continue;
          const lap = Math.min(x1, l.x1 + 0.5 * hLetter) - Math.max(x0, l.x0 - 0.5 * hLetter);
          if (lap < 0.7 * (x1 - x0) || Math.abs(d) >= dist) continue;
          best = [k, r]; dist = Math.abs(d);
        }
      }
      if (!best) continue;
      const [k, r] = best, b = ordered[k];
      owner[id] = k + 1;
      spans[k][r].push([x0, x1]);
      b.x0 = Math.min(b.x0, x0); b.x1 = Math.max(b.x1, x1); b.y1 = Math.max(b.y1, y1);
    }
    for (const [k, rows] of rowsOf.entries()) {
      const merged = rows.map((l, r) => {
        const out: Array<[number, number]> = [];
        for (const [a, c] of [...spans[k][r]].sort((x, y) => x[0] - y[0])) {
          const last = out[out.length - 1];
          if (last && a - last[1] <= 0.8 * hLetter) last[1] = Math.max(last[1], c); else out.push([a, c]);
        }
        return out.map(([a, c]) => [Math.max(a, l.x0), Math.min(c, l.x1)] as [number, number]).filter(([a, c]) => c > a);
      });
      const frac = rows.map((l, r) => merged[r].reduce((t, [a, c]) => t + c - a, 0) / Math.max(1e-6, l.x1 - l.x0));
      if (!frac.some((v) => v > 0)) continue;
      if (frac.every((v) => v >= 0.8)) underlines[k] = "all";
      // 首行开头的一段（条款号后的小标题）：首行另有划线的词（“Share Capital. Schedule 1 sets forth…”里的 Schedule 1）只记开头这段
      else if (merged[0].length >= 1 && frac.slice(1).every((v) => v <= 0.05) &&
        ((merged[0].length === 1 && frac[0] >= 0.1) || ((merged[0][0][0] - rows[0].x0) / Math.max(1e-6, rows[0].x1 - rows[0].x0) <= 0.15 &&
          (merged[0][0][1] - merged[0][0][0]) / Math.max(1e-6, rows[0].x1 - rows[0].x0) >= 0.1))) {
        const l = rows[0], wd = l.x1 - l.x0, [a, c] = merged[0][0];
        underlines[k] = [Math.round(((a - l.x0) / wd) * 1000) / 1000, Math.round(((c - l.x0) / wd) * 1000) / 1000];
      } else underlines[k] = "part";
    }
  }
  // （印刷的字：不算碎墨迹的字高中位数不过本页字高的一倍半，最高的一个（勾选框、括号）不过两个字高；手写的块不动）
  const plainText = (b: Bk) => {
    const hs = b.lines.flatMap((l) => l.items.filter((it) => !stacked.has(it.id)).map((it) => it.y1 - it.y0)).filter((v) => v >= 0.5 * hMed);
    return hs.length > 0 && median(hs) <= 1.5 * hMed && Math.max(...hs) <= 2 * hLetter;
  };
  // 碰着手写、签名的印刷标签（1.4.13）：表单页上签名、手写的笔画压着印刷的标签，与标签的几个字母连成一个大的连通块，
  // 这几个字母不算字形，留在底图上；标签的其余部分各自成块，换成译文。1988 年 1040 表第 2 页（2026-12-05 会话 ca0c2a1f）：
  // "Spouse's signature (if joint return, BOTH must sign)"只有"s""ure (if joint return,""must"成块，译文里只见"必须"夹在
  // 英文中间；"Preparer's social security no."的"Preparer'"连在上面手写的"salesman"上，译成"Preparer'的社会安全号码"；
  // "Check if self-employed"的"Check""self-em"连在格线上，只译出"若"。
  // 认法：一块印刷字（字高的中位数不过一个字高的一成以上）的某一行，行端外半个字高以内起、一个半字高以内，有一个字以上的
  // 墨迹属于外来的连通块（没归块的图形：签名的笔画；或手写块里的字形；不是整页的格线网、不是细长的线、不是引导点），
  // 这些墨迹不是线条（横竖都不够长），而且是字母：与行相交的竖向墨迹段伸出行外的不过行内的四分之一。"ZIP code"后面紧贴着
  // 手写的"5"（比印刷字高一倍，伸出行外的比行内的多），标签本身完整，照常换成译文。
  // 这样的行从行端顺着行往外找，到空出六成字高以上、到竖线、到连着半个字高以上的手写字（墨迹段大半伸出行外）为止；范围里
  // 同一行的印刷块（"Spouse's"一行的三块）在这几行上的字并成一块标签，上下紧挨、左右重叠的标签（"Check if"与
  // "self-employed"）并成一块。标签记 touched "label"（1.4.14；1.4.13 是 true，调用方保留块图、译文另注，标签英文留在页上，
  // 会话 f78a422c）：调用方去掉框里底图的墨迹、译文写在原处；"Your signature"整个与签名连成一团、连块都不是，先单独救出来（rescued）
  const touchedBlocks = new Set<Bk>();
  const fusedLabels = new Map<Bk, (typeof fusedRows)[number]>();
  // 标签（印刷字）还是手写（1.4.14）：调用方把标签的译文写在原处（底图上这一块框里的墨迹由它去掉），手写保留块图
  const touchedKind = new Map<Bk, "label" | "hand">();
  // 救出来的字（"Your signature"与签名连成一团的那个字形）先各是一块，只作找标签的种子：成了标签的，标签按阅读顺序插回原处；
  // 没成标签的不出块，照旧留在底图上
  const rescuedBks = new Set<Bk>();
  if (formPage) {
    for (const g of rescued) {
      if (owner[g.id]) continue;
      const b: Bk = { lines: [{ x0: g.x0, y0: g.y0, x1: g.x1, y1: g.y1, items: [g] }], x0: g.x0, y0: g.y0, x1: g.x1, y1: g.y1 };
      ordered.push(b); underlines.push(undefined); owner[g.id] = ordered.length;
      place.set(b, { col: sideB(b), band: bandOf(b) });
      rescuedBks.add(b);
    }
    const graphicOf = new Uint8Array(components + 1);
    for (const it of kept) if (it.kind === "graphic") graphicOf[it.id] = 1;
    const longPx = Math.max(6, Math.round((1.5 * hMed / bw) * w));
    const inkAt = (x: number, y: number) => x >= 0 && x < w && y >= 0 && y < h && data[y * w + x] < 128;
    const span = (x: number, y: number, dx: number, dy: number) => {
      let n = 1;
      for (let k = 1; k < longPx && inkAt(x - k * dx, y - k * dy); k++) n++;
      for (let k = 1; k < longPx && n < longPx && inkAt(x + k * dx, y + k * dy); k++) n++;
      return n;
    };
    const ruleAt = (x: number, y: number) => span(x, y, 1, 0) >= longPx || span(x, y, 0, 1) >= longPx;
    const compAt = (x: number, y: number) => label[Math.floor(y / f) * gw + ((x / f) | 0)];
    // 外来的墨迹：没归块的图形连通块（签名的笔画），或手写块里的字形（手写的一笔与几个字母连成一个字形大小的连通块）
    const foreign = (id: number) => {
      if (!id || leaderId.has(id) || (owner[id] ? plainText(ordered[owner[id] - 1]) : !graphicOf[id])) return false;
      const cp = comps[id - 1], cw = (cp.c1 - cp.c0 + 1) * ux, ch = (cp.r1 - cp.r0 + 1) * uy;
      return cw < 0.4 * bw && ch < 0.4 * bh && Math.min(cw, ch) >= 1.5 * hLetter;
    };
    const hPx = Math.max(1, Math.round((hLetter / bw) * w));
    // 一列里与行（t–bt）相交的竖向墨迹段（不算竖线）：行内、行外各多少像素
    const column = (x: number, t: number, bt: number): [number, number] => {
      let a = 0, o = 0;
      for (let y = t; y <= bt; y++) {
        if (!inkAt(x, y) || (y > t && inkAt(x, y - 1))) continue;
        let y0 = y, y1 = y;
        while (inkAt(x, y0 - 1)) y0--;
        while (inkAt(x, y1 + 1)) y1++;
        if (y1 - y0 + 1 < longPx) { a += Math.min(y1, bt) - Math.max(y0, t) + 1; o += Math.max(0, t - y0) + Math.max(0, y1 - bt); }
        y = y1;
      }
      return [a, o];
    };
    const seeds: Array<{ b: Bk; x0: number; x1: number; rows: Ln[] }> = [];
    for (const b of ordered) {
      if (!plainText(b)) continue;
      let ext: { x0: number; x1: number } | undefined;
      const hits: Ln[] = [];
      for (const l of b.lines) {
        // 印刷字的一行：字高（不算碎点）的中位数不过一个字高的一成以上。手写"LEON, NC"的逗号（8.2 pt）单独成了一块，挨着手写
        // 的"NC"，不是标签
        const real = l.items.map((it) => it.y1 - it.y0).filter((v) => v >= 0.5 * hMed);
        if (l.y1 - l.y0 < 0.5 * hMed || !real.length || median(real) > 1.1 * hLetter) continue;
        const t = py(l.y0), bt = py(l.y1), bandH = bt - t + 1;
        // 行端外挨着标签的字母（行端外：半个字高以内起、一个半字高以内的非线条墨迹，属于外来的图形连通块）
        const touches = (side: number) => {
          const edge = side > 0 ? px(l.x1) : px(l.x0);
          let count = 0, near = false;
          for (let n = 1; n <= Math.round(1.5 * hPx); n++) {
            const x = edge + side * n;
            for (let y = t; y <= bt; y++) {
              if (!inkAt(x, y) || !foreign(compAt(x, y)) || ruleAt(x, y)) continue;
              count++;
              if (n <= 0.5 * hPx) near = true;
            }
          }
          if (!near || count < 0.15 * bandH * hPx) return false;
          // 挨着的是标签的字母，不是手写的字：与行相交的竖向墨迹段伸出行外的不过行内的四分之一。"ZIP code"后面紧贴着手写的
          // "5"（比印刷字高一倍），标签本身是完整的，照常换成译文
          let inBand = 0, outBand = 0;
          for (let n = 1; n <= Math.round(1.5 * hPx); n++) { const [a, o] = column(edge + side * n, t, bt); inBand += a; outBand += o; }
          return outBand <= 0.25 * inBand;
        };
        // 顺着行往外：到空出六成字高、竖线（这一列行里的墨迹都是线条，占行高八成以上）为止。按字母间的空分段，一段里要有
        // 一笔竖着占行高四成五以上（字母的竖画；窄的标点除外）：签名横着扫过这一行的弧线（"Your signature"右边"Endicott C. Ellis"
        // 的"C"、"E"的上沿）只是薄薄一道，不是字母，标签到此为止（1.4.14；1.4.13 一路走到"Date""Your occupation"）
        const walk = (side: number, from: number) => {
          let x = from, last = from, blank = 0, tall = 0, segOpen = false, segMax = 0, segFrom = from, segLast = from;
          for (let n = 1; n <= 40 * hPx; n++) {
            x = from + side * n;
            if (x < 0 || x >= w) break;
            let ink = 0, rule = 0;
            for (let y = t; y <= bt; y++) if (inkAt(x, y)) { if (ruleAt(x, y)) rule++; else ink++; }
            if (!ink && rule >= 0.8 * bandH) break;
            if (!ink) {
              if (segOpen) {
                segOpen = false;
                // 窄的一段（撇号、逗号、句点、连字符，不到三成半字高宽）不看竖画，接着往外找；后面有字母才算进来
                if (segMax >= 0.45 * bandH) last = segLast;
                else if (Math.abs(segLast - segFrom) + 1 > 0.35 * hPx) break;
              }
              if (++blank >= 0.6 * hPx) break;
              continue;
            }
            // 手写的字（墨迹段大半伸出行外）连着半个字高以上：标签到此为止。压过标签的一笔窄，不算
            const [a, o] = column(x, t, bt);
            if (o > 0.5 * a) { if (++tall >= 0.5 * hPx) break; continue; }
            if (!segOpen) { segOpen = true; segMax = 0; segFrom = x; }
            segMax = Math.max(segMax, a); segLast = x; blank = 0; tall = 0;
          }
          if (segOpen && segMax >= 0.45 * bandH) last = segLast;
          return box.x0 + ((side > 0 ? last + 1 : last) / w) * bw;
        };
        // 只取行端这一段（字间空不过一个半字高的那几个字）：表单的一行可以连着隔得很远的几个标签（"Your signature"
        // "Date""Your occupation"成了一行）
        const its = [...l.items].sort((a, c) => a.x0 - c.x0);
        let leftEnd = its[0].x1, rightStart = its[its.length - 1].x0;
        for (let k = 1; k < its.length && its[k].x0 - its[k - 1].x1 <= 1.5 * hLetter; k++) leftEnd = its[k].x1;
        for (let k = its.length - 2; k >= 0 && its[k + 1].x0 - its[k].x1 <= 1.5 * hLetter; k--) rightStart = its[k].x0;
        const whole = leftEnd >= l.x1 - 0.01;
        for (const side of [-1, 1]) {
          if (!touches(side)) continue;
          // 碰着的这一端往外找；行只这一段时另一端也往外找（"Your signature"只漏出一个字母，右边"ture"连着签名"Endicott"
          // 的"t"，那一端看不出是字母）
          let x0 = side > 0 ? rightStart : l.x0, x1 = side > 0 ? l.x1 : leftEnd;
          if (side > 0) x1 = Math.max(x1, walk(1, px(l.x1))); else x0 = Math.min(x0, walk(-1, px(l.x0)));
          if (whole) { if (side > 0) x0 = Math.min(x0, walk(-1, px(l.x0))); else x1 = Math.max(x1, walk(1, px(l.x1))); }
          ext = ext ?? { x0, x1 };
          ext.x0 = Math.min(ext.x0, x0); ext.x1 = Math.max(ext.x1, x1);
          if (!hits.includes(l)) hits.push(l);
        }
      }
      if (ext) seeds.push({ b, ...ext, rows: hits });
    }
    // 碰着手写的标签一行（fusedRows）先来：整行成一块印刷标签（不记 touched，底图上标签的墨迹这里去掉，见 fusedLabels）
    const fusedSeeds = new Map<Bk, (typeof fusedRows)[number]>();
    for (const r of [...fusedRows].reverse()) {
      const o = r.prints.map((p) => owner[(p as any).id]).find((v) => v > 0);
      if (!o) continue;
      const b = ordered[o - 1], rows = b.lines.filter((l) => l.items.some((it) => r.prints.includes(it as any)));
      if (!rows.length) continue;
      const sd = { b, x0: r.x0, x1: r.x1, rows };
      seeds.unshift(sd);
      fusedSeeds.set(b, r);
    }
    // 手写的块（表单页上不是印刷字的块：填的日期、职业、事务所的名称地址）：块只收了归块的字形，同一行手写的其余笔画（连成
    // 大团的、认作签名笔画的）留在底图上，块图里只有半个词——配偶职业"insurance salesman"只有"r"成块，纳税人的职业分在
    // "rance salesm""MAN"两块，识别读不全，译文无从注出。每一行顺着行往两边找，到空出一个多字高、到竖线、到印刷字的块为止；
    // 范围里同一行的手写块并进来。也记 touched：块图是框里全部的墨迹，调用方保留块图，读得出的词另注
    const handSeeds: Array<{ b: Bk; x0: number; x1: number }> = [];
    const printedOwner = (x: number, y: number) => { const o = owner[compAt(x, y)]; return o > 0 && plainText(ordered[o - 1]); };
    // 手写的字比印刷的高得多：字形（不算碎点）高度的中位数在字高的 1.4 倍以上。不是印刷块的不一定是手写：一行里三个勾选框
    // 撑高了的说明行（"Check if: ☐ You were 65 or older ☐ Blind …"）也不算印刷的块，当成手写补全，连着后面的引导点留成了
    // 图。左边分节标题一栏里的大号印刷标题（"Other Taxes""Payments""Please Sign Here"）也不动
    const handTall = (b: Bk) => {
      const hs = b.lines.flatMap((l) => l.items.map((it) => it.y1 - it.y0)).filter((v) => v >= 0.5 * hMed);
      return hs.length > 0 && median(hs) >= 1.4 * hLetter;
    };
    for (const b of ordered) {
      if (plainText(b) || touchedBlocks.has(b) || !handTall(b) || channels.some((c) => b.x1 <= c.x1 + 0.5)) continue;
      const ext = { x0: b.x0, x1: b.x1 };
      for (const r of b.lines) {
        if (r.y1 - r.y0 < hLetter) continue;
        // 印刷的标签只在行的中间四成里认：标签的上下沿碰着手写一行的边，不算挡住
        const t = py(r.y0), bt = py(r.y1), c0 = t + Math.round(0.3 * (bt - t)), c1 = bt - Math.round(0.3 * (bt - t));
        for (const side of [-1, 1]) {
          const edge = side > 0 ? px(r.x1) : px(r.x0);
          let last = edge, blank = 0;
          for (let n = 1; n <= 60 * hPx; n++) {
            const x = edge + side * n;
            if (x < 0 || x >= w) break;
            let ink = 0, rule = 0, label = false;
            for (let y = t; y <= bt; y++) {
              if (!inkAt(x, y)) continue;
              if (y >= c0 && y <= c1 && printedOwner(x, y)) { label = true; break; }
              if (ruleAt(x, y)) rule++; else ink++;
            }
            if (label || (!ink && rule >= 0.8 * (bt - t + 1))) break;
            if (!ink) { if (++blank >= 1.2 * hPx) break; continue; }
            blank = 0; last = x;
          }
          const at = box.x0 + ((side > 0 ? last + 1 : last) / w) * bw;
          if (side > 0) ext.x1 = Math.max(ext.x1, at); else ext.x0 = Math.min(ext.x0, at);
        }
      }
      if (ext.x0 < b.x0 - 0.5 * hLetter || ext.x1 > b.x1 + 0.5 * hLetter) handSeeds.push({ b, ...ext });
    }
    // 归属先按块记：下面要拆块、并块，最后再换回下标
    const ownerBk: Array<Bk | undefined> = new Array(components + 1);
    for (let id = 1; id <= components; id++) if (owner[id]) ownerBk[id] = ordered[owner[id] - 1];
    const underOf = new Map(ordered.map((b, k) => [b, underlines[k]] as const));
    const onRow = (l: Box, m: Box) => Math.min(l.y1, m.y1) - Math.max(l.y0, m.y0) >= 0.5 * Math.min(l.y1 - l.y0, m.y1 - m.y0);
    const refit = (b: Bk) => {
      b.x0 = Math.min(...b.lines.map((l) => l.x0)); b.x1 = Math.max(...b.lines.map((l) => l.x1));
      b.y0 = Math.min(...b.lines.map((l) => l.y0)); b.y1 = Math.max(...b.lines.map((l) => l.y1));
    };
    const gone = new Set<Bk>(), after = new Map<Bk, Bk[]>();
    const labelSeeds = new Set<Bk>();
    // 标签（1.4.14）：只取碰着手写的那几行上、标签左右范围里的字——种子块和范围里的印刷块在这几行上的字，成一块新的标签块。
    // 这些块别的字照旧是原来的块。声明一段的末行就是"Your signature"那一行：整段并进标签块的话，调用方去掉框里的墨迹时
    // 连签名的上半截一起去掉了；同一行远处的"Date""Your occupation"也照旧各是一块
    for (const sd of seeds) {
      const moved: Array<{ from: Ln; items: Ln["items"] }> = [];
      let x0 = sd.x0, x1 = sd.x1;
      for (let grew = true; grew;) {
        grew = false;
        for (const o of [sd.b, ...ordered]) {
          if (gone.has(o) || !plainText(o) || touchedBlocks.has(o)) continue;
          for (const m of o.lines) {
            if (!sd.rows.some((r) => onRow(r, m))) continue;
            const take = m.items.filter((it) => (it.x0 + it.x1) / 2 >= x0 - 0.5 && (it.x0 + it.x1) / 2 <= x1 + 0.5);
            if (!take.length) continue;
            moved.push({ from: m, items: take });
            m.items = m.items.filter((it) => !take.includes(it));
            const sib = seeds.find((q) => q !== sd && q.b === o);
            if (sib && (sib.x0 < x0 || sib.x1 > x1)) { x0 = Math.min(x0, sib.x0); x1 = Math.max(x1, sib.x1); grew = true; }
          }
          const left = o.lines.filter((m) => m.items.length);
          if (left.length !== o.lines.length) {
            for (const m of left) Object.assign(m, { x0: Math.min(...m.items.map((it) => it.x0)), x1: Math.max(...m.items.map((it) => it.x1)),
              y0: Math.min(...m.items.map((it) => it.y0)), y1: Math.max(...m.items.map((it) => it.y1)) });
            if (left.length) { o.lines = left; refit(o); } else gone.add(o);
          } else if (o.lines.some((m) => moved.some((mv) => mv.from === m))) {
            for (const m of o.lines) Object.assign(m, { x0: Math.min(...m.items.map((it) => it.x0)), x1: Math.max(...m.items.map((it) => it.x1)),
              y0: Math.min(...m.items.map((it) => it.y0)), y1: Math.max(...m.items.map((it) => it.y1)) });
            refit(o);
          }
        }
      }
      if (!moved.length) continue;
      // 一行一行：同一行来自几块的字并成一行
      const lab: Ln[] = [];
      for (const mv of moved) {
        const same = lab.find((l) => onRow(l, { x0: 0, x1: 0, y0: Math.min(...mv.items.map((it) => it.y0)), y1: Math.max(...mv.items.map((it) => it.y1)) }));
        const items = [...(same?.items ?? []), ...mv.items].sort((a, c) => a.x0 - c.x0);
        const line: Ln = { ...mv.from, items, x0: Math.min(...items.map((it) => it.x0)), x1: Math.max(...items.map((it) => it.x1)),
          y0: Math.min(...items.map((it) => it.y0)), y1: Math.max(...items.map((it) => it.y1)) };
        if (same) lab.splice(lab.indexOf(same), 1, line); else lab.push(line);
      }
      lab.sort((a, c) => centre(a) - centre(c));
      const label: Bk = { lines: lab, x0, x1, y0: 0, y1: 0 };
      refit(label);
      label.x0 = Math.min(label.x0, x0); label.x1 = Math.max(label.x1, x1);
      for (const l of lab) for (const it of l.items) ownerBk[it.id] = label;
      after.set(sd.b, [...(after.get(sd.b) ?? []), label]);  // 排在种子块之后；种子块空了也照样占着它的位置
      place.set(label, place.get(sd.b) ?? { col: sideB(label), band: bandOf(label) });
      const fr = fusedSeeds.get(sd.b);
      if (fr && sd.x0 === fr.x0 && sd.x1 === fr.x1) { fusedLabels.set(label, fr); continue; }
      touchedBlocks.add(label); touchedKind.set(label, "label"); labelSeeds.add(label);
    }
    // 上下紧挨、左右重叠的标签并成一块（"Check if"与"self-employed"）
    for (let again = true; again;) {
      again = false;
      for (const a of labelSeeds) for (const c of labelSeeds) {
        if (a === c || gone.has(a) || gone.has(c) || c.y0 < a.y0) continue;
        const lap = Math.min(a.x1, c.x1) - Math.max(a.x0, c.x0);
        if (lap < 0.3 * Math.min(a.x1 - a.x0, c.x1 - c.x0) || c.y0 - a.y1 > 0.6 * hLetter) continue;
        a.lines.push(...c.lines); a.lines.sort((x, y) => centre(x) - centre(y));
        a.x0 = Math.min(a.x0, c.x0); a.x1 = Math.max(a.x1, c.x1); a.y0 = Math.min(a.y0, c.y0); a.y1 = Math.max(a.y1, c.y1);
        for (const l of c.lines) for (const it of l.items) ownerBk[it.id] = a;
        gone.add(c); again = true;
      }
    }
    // 手写：范围里同一行的手写块整块并进来
    for (const sd of handSeeds) {
      const b = sd.b;
      if (gone.has(b)) continue;
      for (const o of ordered) {
        if (o === b || gone.has(o) || plainText(o) || touchedBlocks.has(o)) continue;
        if (!b.lines.some((l) => o.lines.some((m) => onRow(l, m))) || o.x1 < sd.x0 - 0.5 || o.x0 > sd.x1 + 0.5) continue;
        b.lines.push(...o.lines); gone.add(o);
        for (const l of o.lines) for (const it of l.items) ownerBk[it.id] = b;
        const sib = handSeeds.find((q) => q.b === o);
        if (sib) { sd.x0 = Math.min(sd.x0, sib.x0); sd.x1 = Math.max(sd.x1, sib.x1); }
        b.y0 = Math.min(b.y0, o.y0); b.y1 = Math.max(b.y1, o.y1);
      }
      b.x0 = Math.min(b.x0, sd.x0); b.x1 = Math.max(b.x1, sd.x1);
      b.lines.sort((x, y) => centre(x) - centre(y));
      touchedBlocks.add(b); touchedKind.set(b, "hand");
    }
    for (const b of rescuedBks) if (!after.has(b)) gone.add(b);
    if (gone.size || after.size) {
      // 新的标签块排在种子块后面；去掉并空了的块；归属、划线换回下标。救出来的种子排在最后，它的标签按阅读顺序插回：
      // 同一段版面里左栏在右栏前，同一栏里上面的在前，同一行左边的在前
      const next: Bk[] = [], late: Bk[] = [];
      for (const b of ordered) {
        if (!gone.has(b)) next.push(b);
        for (const l of after.get(b) ?? []) if (!gone.has(l)) (rescuedBks.has(b) ? late : next).push(l);
      }
      const rank = (b: Bk) => (place.get(b)!.col === "R" ? 1 : 0);
      for (const l of late) {
        const pl = place.get(l)!;
        const at = next.findIndex((o) => {
          const po = place.get(o)!;
          if (po.band !== pl.band) return po.band > pl.band;
          if (rank(o) !== rank(l)) return rank(o) > rank(l);
          return o.y0 > l.y0 + 0.5 * hLetter || (Math.abs(o.y0 - l.y0) <= 0.5 * hLetter && o.x0 > l.x0);
        });
        next.splice(at < 0 ? next.length : at, 0, l);
      }
      const index = new Map(next.map((b, k) => [b, k + 1] as const));
      for (let id = 1; id <= components; id++) owner[id] = ownerBk[id] && index.has(ownerBk[id]!) ? index.get(ownerBk[id]!)! : 0;
      underlines.length = 0; underlines.push(...next.map((b) => underOf.get(b)));
      for (const b of gone) { touchedBlocks.delete(b); touchedKind.delete(b); }
      ordered.splice(0, ordered.length, ...next);
    }
  }
  // 居中（2026-12-01 复测，股东协议封面“SHAREHOLDERS' AGREEMENT”：译文“股东协议”靠在原标题的左端，偏到页面左边）：
  // 不超过三行、各行的中点都在版心（本栏）正中、两边都比版心的边缩进两个字高以上的块。版心：本栏多行正文的左右边；
  // 没有多行正文的页（封面）以页上最左的块（页脚的文件号也在左边距上）为左边，按中线对称出右边，中线取宽块（页宽六成以上）
  // 的中点，没有宽块的取页面的中线（扫描件整体偏了几个 pt，正文的中线才是准的）
  const cellSide = new Map<Bk, "center" | "left" | "either">();
  const centred = (() => {
    const out = new Set<Bk>();
    const cols = new Map<string, Bk[]>(), groupOf = new Set<Bk>();
    for (const b of ordered) { const c = place.get(b)!.col; cols.set(c, [...(cols.get(c) ?? []), b]); }
    for (const members of cols.values()) {
      const multi = members.filter((b) => realLines(b) >= 2 && !furnitureBands.has(place.get(b)!.band));
      let left: number, right: number, mid: number;
      if (multi.length) {
        left = Math.min(...multi.map((b) => b.x0)); right = Math.max(...multi.map((b) => b.x1)); mid = (left + right) / 2;
      } else {
        // 中线：三块以上、宽窄不一（左端相差四个字高以上）而中点相同的块（封面的标题、各方名称）共同的中点；目录各条左右端
        // 都一样，中点相同不说明居中。没有这样的一组时取左边距（含页脚）到最右的块的中间
        const loose = members.filter((b) => !furnitureBands.has(place.get(b)!.band));
        let group: Bk[] = [];
        for (const b of loose) {
          const c = (b.x0 + b.x1) / 2, near = loose.filter((o) => Math.abs((o.x0 + o.x1) / 2 - c) <= Math.max(4, 0.6 * hLetter));
          const xs = near.map((o) => o.x0);
          if (near.length >= 3 && Math.max(...xs) - Math.min(...xs) >= 4 * hLetter && near.length > group.length) group = near;
        }
        left = Math.min(...members.map((b) => b.x0));
        const far = Math.max(...(loose.length ? loose : members).map((b) => b.x1));
        mid = group.length ? median(group.map((b) => (b.x0 + b.x1) / 2)) : (left + far) / 2;
        right = Math.max(far, 2 * mid - left);
        // 这一组里最宽的一行（封面最长的当事人名称）两边可能没留出两个字高，也是居中
        for (const b of group) groupOf.add(b);
      }
      // 表格比本栏的正文宽（附表 1 的股权结构表：块都在格里，最宽的块也不到表宽）：表上居中的标题按表的左右边算
      const cells = members.map(cellOf).filter((c): c is { x0: number; x1: number } => !!c);
      if (cells.length) {
        left = Math.min(left, ...cells.map((c) => c.x0)); right = Math.max(right, ...cells.map((c) => c.x1));
        if (multi.length) mid = (left + right) / 2;
      }
      const tol = Math.max(4, 0.6 * hLetter);
      const off = (o: Bk) => Math.abs((o.x0 + o.x1) / 2 - mid) > tol;
      for (const b of members) {
        const rows = b.lines.filter((l) => l.y1 - l.y0 >= 0.5 * hMed);
        // 格里的块按格看：各行的中点都在格的正中，两边离竖线都有一个字高以上（靠左的格里的字贴着左边的线）。快排满一格的
        // （表头“Number of Issued”两边只留出半个字高）看同一列别的格：有居中的、没有靠左的，也是居中
        const own = cellOf(b);
        if (own) {
          const cm = (own.x0 + own.x1) / 2;
          // 同一基线上被隔开的几段（字母碰到表格线，“Percenta｜e”）合成一行看
          const bands: Array<{ x0: number; x1: number; y0: number; y1: number; n: number }> = [];
          for (const l of [...rows].sort((a, c) => a.x0 - c.x0)) {
            const o = bands.find((q) => Math.min(q.y1, l.y1) - Math.max(q.y0, l.y0) >= 0.5 * Math.min(q.y1 - q.y0, l.y1 - l.y0));
            if (o) { o.x0 = Math.min(o.x0, l.x0); o.x1 = Math.max(o.x1, l.x1); o.n += l.items.length; }
            else bands.push({ x0: l.x0, x1: l.x1, y0: l.y0, y1: l.y1, n: l.items.length });
          }
          const long = bands.filter((l) => l.n >= 3 || l.x1 - l.x0 >= 2 * hLetter);
          const full = long.length ? long : bands;
          if (!full.length || full.length > 4) { cellSide.set(b, "left"); continue; }
          const mid = full.every((l) => Math.abs((l.x0 + l.x1) / 2 - cm) <= tol);
          const roomy = b.x0 - own.x0 >= 1.2 * hLetter && own.x1 - b.x1 >= 1.2 * hLetter;
          cellSide.set(b, mid && roomy ? "center" : mid ? "either" : "left");
          if (mid && roomy) out.add(b);
          continue;
        }
        if (!rows.length || rows.length > 3 || !rows.every((l) => Math.abs((l.x0 + l.x1) / 2 - mid) <= tol)) continue;
        // 行里有大段空白的（表头一行的几格）不是居中的一行字
        if (rows.some((l) => { const xs = [...l.items].sort((a, c) => a.x0 - c.x0); return xs.some((it, i) => i > 0 && it.x0 - Math.max(...xs.slice(0, i).map((q) => q.x1)) > 3 * hLetter); })) continue;
        // 左端与另外两块以上不居中的块对齐的，是靠左的一栏（目录第 6 条“PRE-EMPTIVE RIGHT … ENTITIES”恰好在正中）
        if (members.filter((o) => o !== b && Math.abs(o.x0 - b.x0) <= 0.5 * hLetter && off(o)).length >= 2) continue;
        // 两三行、长短不一、各行中点相同的（专利的“CHARGED PARTICLE SOURCE AND OPERATION / THEREOF”）：首行占满版心也是居中
        const widths = rows.map((l) => l.x1 - l.x0);
        const stacked = rows.length >= 2 && Math.max(...widths) - Math.min(...widths) >= 4 * hLetter;
        if (!stacked && !groupOf.has(b) && (b.x0 - left < 2 * hLetter || right - b.x1 < 2 * hLetter)) continue;
        out.add(b);
      }
    }
    for (const [b, side] of cellSide) {
      if (side !== "either") continue;
      const own = cellOf(b)!;
      const same = [...cellSide].filter(([o]) => o !== b && Math.abs(cellOf(o)!.x0 - own.x0) <= 2 && Math.abs(cellOf(o)!.x1 - own.x1) <= 2);
      if (same.some(([, s]) => s === "center") && !same.some(([, s]) => s === "left")) out.add(b);
    }
    return out;
  })();
  // 表单页上一行说明的字号不超过本页说明的字号（五个字形以上、字高不比本页一般的字高出两成五的单行块，字号的中位数）：字号按
  // 基线以上的高度推，行里的勾选框、"$"、括号比字高，"Check ▶ ☐ if Form 2210 … Penalty: $"一行推成 16.5 pt（其他行 10.5–12.5），
  // Alta Lex 排字时最小只缩到它的一半出头，译文放不下一行，折成两行压过下面的横线（2026-12-04 会话 b5230d7c，"罚款"越行）
  const sizeOf = (b: Bk) => { const pitch = pitchOf(b); return Math.max(5, Math.min(40, half(Math.min(heightOf(b) / 0.7, pitch > 0 ? pitch : Infinity)))); };
  // 分节标题一栏（左边的"Payments""Credits"）不算，也不动
  const rowText = (b: Bk) => plainText(b) && !channels.some((c) => b.x1 <= c.x1 + 0.5);
  // 底图：只抹掉分了块的字形自己的像素
  const cleared = Uint8Array.from(data);
  for (let y = 0; y < h; y++) {
    const row = y * w, gr = Math.floor(y / f) * gw;
    for (let x = 0; x < w; x++) if (data[row + x] < 128 && owner[label[gr + ((x / f) | 0)]]) cleared[row + x] = 255;
  }
  // 碰到表格线的字母：下伸的 g、p 落在格底的横线上，与整张表格线连成一个连通块（图形），不归任何一块，换成译文后留在格里
  // （2026-12-03 股东协议附表 1：“Shareholding Percentage”的译文“持股比例”下面露出一个“g”）。在各块的行里（上下各多半个字高）
  // 找这样的墨迹：去掉横竖都很长的线条像素后，剩下的一小团（不过 1.3 个字高）挨着线条、从行里伸出来，就是字母，一并抹掉
  // 一块里同一基线上的几段合成一行（字母碰到表格线时，线两边的字分成了两段：“Percenta｜e”）
  // 表单页上手写的块不找：手写的字碰着填写线，不是表格线带着的字母
  const letterRows = ordered.flatMap((b, k) => (formPage && !plainText(b) ? [] : [{ b, k }])).flatMap(({ b, k }) => {
    const bands: (Ln & { block: number })[] = [];
    for (const l of [...b.lines].sort((a, c) => a.x0 - c.x0)) {
      const o = bands.find((q) => Math.min(q.y1, l.y1) - Math.max(q.y0, l.y0) >= 0.5 * Math.min(q.y1 - q.y0, l.y1 - l.y0));
      if (o) { o.x0 = Math.min(o.x0, l.x0); o.x1 = Math.max(o.x1, l.x1); o.y0 = Math.min(o.y0, l.y0); o.y1 = Math.max(o.y1, l.y1); }
      else bands.push({ ...l, items: [...l.items], block: k });
    }
    return bands;
  });
  // 抹掉的字母也归进它那一块：块图原来只收归块的字形，与表格线连成一团的字母从底图抹掉了，块图里却没有。表单行号"49"的
  // "9"坐在格底的横线上：块图里只剩"4"，识别读成"4"、按原样保留块图，第 49 行右侧的行号只剩"4"（2026-12-05 会话
  // ca0c2a1f，1988 年 1040 表第 2 页）。块的框伸到这些字母，块图里画上它们
  // 只收像字母的一团：有这一行字高的一半以上、竖着落在这一行上、横着挨着这一行的字（隔不过 0.4 个字高，字母间的空）。抹掉的还有
  // 线条的小截（大括号的一段、格线拐角、斑点），它们照旧只从底图抹掉，不进块图、不撑大块的框
  const letterOf = new Int32Array(w * h);
  for (const { block, pixels, band } of ruleLetters(letterRows, cleared)) {
    let x0 = w, x1 = -1, y0 = h, y1 = -1;
    for (const p of pixels) {
      cleared[p] = 255;
      const x = p % w, y = (p - x) / w;
      x0 = Math.min(x0, x); x1 = Math.max(x1, x); y0 = Math.min(y0, y); y1 = Math.max(y1, y);
    }
    const top = py(band.y0), bottom = py(band.y1), bandH = Math.max(1, bottom - top), mid = (y0 + y1) / 2;
    const gap = Math.max(0, px(band.x0) - x1, x0 - px(band.x1)) * (bw / w);
    if (y1 - y0 + 1 < 0.5 * bandH || mid < top - 0.2 * bandH || mid > bottom + 0.2 * bandH || gap > 0.4 * hMed) continue;
    for (const p of pixels) letterOf[p] = block + 1;
  }
  // 碰着手写的标签（fusedLabels）：与手写连成一个字形的几个字母，落在标签一行上、竖着不伸出这一行（上下各三成字高以内）的墨迹
  // 归标签这一块、从底图上去掉；伸出去的一笔（手写）连同它在这一行里的那一截留在底图上
  for (const [lb, fr] of fusedLabels) {
    const k = ordered.indexOf(lb);
    if (k < 0) continue;
    const top = py(fr.y0), foot = py(fr.y1), slack = Math.max(1, Math.round(0.3 * ((hLetter / bh) * h)));
    const r0 = Math.max(0, top - slack), r1 = Math.min(h - 1, foot + slack);
    for (const g of fr.fused) {
      const id = (g as any).id as number, c0 = Math.max(0, px(g.x0) - 1), c1 = Math.min(w - 1, px(g.x1) + 1), cw = c1 - c0 + 1;
      const mine = (x: number, y: number) => x >= 0 && x < w && y >= 0 && y < h && data[y * w + x] < 128 && label[Math.floor(y / f) * gw + ((x / f) | 0)] === id;
      // 这一行里的墨迹按 8 邻接分团：碰着这一行的上下边、又在边外接着同一个字形的一团是伸进来的手写笔画（"O"的上半圈），
      // 别的是标签的字母
      const seen = new Uint8Array(cw * (r1 - r0 + 1));
      for (let y = r0; y <= r1; y++) for (let x = c0; x <= c1; x++) {
        if (seen[(y - r0) * cw + x - c0] || !mine(x, y)) continue;
        const cells: number[] = [], stack = [y * w + x];
        let hand = false;
        seen[(y - r0) * cw + x - c0] = 1;
        while (stack.length) {
          const i = stack.pop()!, xx = i % w, yy = (i - xx) / w;
          cells.push(i);
          for (let dy = -1; dy <= 1; dy++) for (let dx = -1; dx <= 1; dx++) {
            const x2 = xx + dx, y2 = yy + dy;
            if (!mine(x2, y2)) continue;
            if (y2 < r0 || y2 > r1 || x2 < c0 || x2 > c1) { hand = true; continue; }
            const q = (y2 - r0) * cw + x2 - c0;
            if (seen[q]) continue;
            seen[q] = 1; stack.push(y2 * w + x2);
          }
        }
        if (hand) continue;
        for (const i of cells) { cleared[i] = 255; letterOf[i] = k + 1; }
      }
    }
  }
  // 块图里的浅笔画（1.4.22）：块图原来只画灰度低于 128 的墨迹。拍照的页上笔画浅的字（faintInk）加深后，比分界浅一截的笔画
  // 仍在 128 以上：小数点、斜杠、冒号的点整个不在块图里，逗号只剩头部像句点，i 上的点没了（2026-12-10 会话 60464e6d、
  // 12-11 会话 6efe8934，ABB 登记摘录：只看块图识别时“CHF 2.50”读成“2 50”，“…615-2/a”读成“…615-2 a”）。ABB 上的小数点
  // 最深处 173、大半在 185–210，纸色 254、分界 185：按分界取也只剩两三个像素。这类页上比纸色深出三成半（纸色到分界的距离，
  // ABB 是 230 以下）、又不到墨迹的像素按八邻接连成片：
  //   - 连着墨迹的（字的浅边、逗号的尾巴、挨着数字的小数点）：片里的墨迹只属于一块、不连着别的东西（表格线、别的块、没分块
  //     的字）时归这一块；
  //   - 不连墨迹的一小片（不到 1.2 个字高见方，四个像素以上，最深处比纸色深出六成）：中心落在某一块的某一行里（行的左右各
  //     放宽六成字高，上下各放宽三成字高；行尾的句点、冒号也在里面），所在的格子里没有别的东西的墨迹，归这一块，块的范围
  //     跟着扩大。
  // 块图里按 128–200 的灰画上（原灰度按比例压深一些：块图要拼进识别用的图、缩小后再减色，太浅的灰点会变成白）；底图上块的范围
  // 里比纸色深的浅灰本来就补成纸色（colorBackground）。黑白扫描、没有加深的页不经过这里，块图与原来逐字节相同
  const faintOf = faint ? new Uint16Array(w * h) : undefined;
  const faintBox = new Map<number, { x0: number; y0: number; x1: number; y1: number }>();
  let faintTone = (v: number) => v;
  if (faint && faintOf) {
    const hist = new Uint32Array(256);
    let sampled = 0;
    for (let i = 0; i < w * h; i += 7) { hist[data[i]]++; sampled++; }
    let paper = 255;
    for (let v = 0, n = 0; v < 256; v++) { n += hist[v]; if (n >= sampled / 2) { paper = v; break; } }
    const lim = Math.max(faint.otsu, Math.round(paper - 0.35 * (paper - faint.otsu))), deep = paper - 0.6 * (paper - faint.otsu);
    faintTone = (v: number) => Math.min(200, Math.round(128 + ((v - 128) * 72) / Math.max(1, lim - 128)));
    const perPt = w / bw;
    const minBlob = Math.max(4, Math.round(0.3 * perPt * perPt)), capPx = 1.2 * hLetter * perPt;
    const skipBlock = (k: number) => touchedBlocks.has(ordered[k - 1]) || fusedLabels.has(ordered[k - 1]);
    const cellOwner = (i: number) => {
      const x = i % w, lab = label[Math.floor((i - x) / w / f) * gw + ((x / f) | 0)];
      return lab ? owner[lab] : -1;
    };
    const seen = new Uint8Array(w * h), stack = new Int32Array(w * h), light: number[] = [];
    for (let start = 0; start < w * h; start++) {
      if (seen[start] || data[start] >= lim) continue;
      let top = 0, ink = 0, mine = 0, mixed = false, x0 = w, y0 = h, x1 = -1, y1 = -1, darkest = 255;
      stack[top++] = start;
      seen[start] = 1;
      light.length = 0;
      while (top) {
        const i = stack[--top], x = i % w, y = (i - x) / w;
        if (data[i] < 128) {
          ink++;
          // 墨迹归哪一块：从表格线上拆下来的字母按 letterOf，别的按所在格子的连通块；不归块的（线、图、没分块的字）算别的东西
          const o = letterOf[i] || Math.max(0, cellOwner(i));
          if (!o || (mine && o !== mine)) mixed = true;
          else mine = o;
        } else {
          light.push(i);
          if (data[i] < darkest) darkest = data[i];
          if (x < x0) x0 = x;
          if (x > x1) x1 = x;
          if (y < y0) y0 = y;
          if (y > y1) y1 = y;
        }
        for (let dy = -1; dy <= 1; dy++) {
          const ny = y + dy;
          if (ny < 0 || ny >= h) continue;
          for (let dx = -1; dx <= 1; dx++) {
            const nx = x + dx;
            if (nx < 0 || nx >= w) continue;
            const j = ny * w + nx;
            if (!seen[j] && data[j] < lim) { seen[j] = 1; stack[top++] = j; }
          }
        }
      }
      if (!light.length) continue;
      if (ink) {
        if (!mixed && mine && !skipBlock(mine)) for (const i of light) faintOf[i] = mine;
        continue;
      }
      if (light.length < minBlob || darkest >= deep || x1 - x0 + 1 > capPx || y1 - y0 + 1 > capPx) continue;
      const pt = (cx: number, cy: number) => [box.x0 + (cx / w) * bw, box.y0 + (cy / h) * bh];
      const [cx, cy] = pt((x0 + x1 + 1) / 2, (y0 + y1 + 1) / 2);
      const k = ordered.findIndex((b) => b.lines.some((l) => cx >= l.x0 - 0.6 * hLetter && cx <= l.x1 + 0.6 * hLetter &&
        cy >= l.y0 - 0.3 * hLetter && cy <= l.y1 + 0.3 * hLetter)) + 1;
      if (!k || skipBlock(k) || light.some((i) => { const o = cellOwner(i); return o !== -1 && o !== k; })) continue;
      // 细长的一小片顺着它的方向一个字高以内接着不归块的墨迹（表格线、框线）：是线浅了的一截，不是标点。拍照的表格里格线
      // 常有一截浅的，紧挨着行尾的那截归进块图，识别会读成"l"或"|"（ABB 上没有这样的片；按同样的道理防着）
      const bwPx = x1 - x0 + 1, bhPx = y1 - y0 + 1, reach = Math.round(hLetter * perPt);
      const lineAt = (x: number, y: number) => x >= 0 && x < w && y >= 0 && y < h && data[y * w + x] < 128 && cellOwner(y * w + x) === 0;
      let onRule = false;
      if (bhPx >= 3 * bwPx) {
        for (let d = 1; d <= reach && !onRule; d++) for (let x = x0 - 1; x <= x1 + 1 && !onRule; x++) onRule = lineAt(x, y0 - d) || lineAt(x, y1 + d);
      } else if (bwPx >= 3 * bhPx) {
        for (let d = 1; d <= reach && !onRule; d++) for (let y = y0 - 1; y <= y1 + 1 && !onRule; y++) onRule = lineAt(x0 - d, y) || lineAt(x1 + d, y);
      }
      if (onRule) continue;
      for (const i of light) faintOf[i] = k;
      const [px0, py0] = pt(x0, y0), [px1, py1] = pt(x1 + 1, y1 + 1);
      const g = faintBox.get(k - 1);
      faintBox.set(k - 1, g ? { x0: Math.min(g.x0, px0), y0: Math.min(g.y0, py0), x1: Math.max(g.x1, px1), y1: Math.max(g.y1, py1) }
        : { x0: px0, y0: py0, x1: px1, y1: py1 });
    }
  }
  const letterBox = new Map<number, { x0: number; y0: number; x1: number; y1: number }>();
  for (let i = 0; i < w * h; i++) {
    if (!letterOf[i]) continue;
    const x = i % w, y = (i - x) / w, k = letterOf[i] - 1;
    const xs = box.x0 + (x / w) * bw, ys = box.y0 + (y / h) * bh, xe = box.x0 + ((x + 1) / w) * bw, ye = box.y0 + ((y + 1) / h) * bh;
    const o = letterBox.get(k);
    if (!o) letterBox.set(k, { x0: xs, y0: ys, x1: xe, y1: ye });
    else { o.x0 = Math.min(o.x0, xs); o.y0 = Math.min(o.y0, ys); o.x1 = Math.max(o.x1, xe); o.y1 = Math.max(o.y1, ye); }
  }
  const formSize = formPage ? median(ordered.filter((b) => realLines(b) === 1 && rowText(b) && b.lines.reduce((n, l) => n + l.items.length, 0) >= 5).map(sizeOf)) : 0;
  const stems: number[] = [], glyphCount: number[] = [];
  // 标签块的框（像素）：手写的块图不带框里的墨迹（见下）
  const labelRects = ordered.filter((b) => touchedKind.get(b) === "label").map((b) => ({ x0: px(b.x0 - 1), y0: py(b.y0 - 1), x1: px(b.x1 + 1.5), y1: py(b.y1 + 1) }));
  const inLabel = (x: number, y: number) => labelRects.some((r) => x >= r.x0 && x < r.x1 && y >= r.y0 && y < r.y1);
  for (const [k, b] of ordered.entries()) {
    const pitch = pitchOf(b);
    const own = sizeOf(b);
    const size = formSize > 0 && rowText(b) ? Math.min(own, formSize) : own;
    // 两端对齐：除末行外，大多数行的右端齐在栏的右边上（取行右端的上四分位数，行尾挂出去的连字符、引号不算）
    const body = b.lines.filter((l) => l.items.length >= 5).sort((x, y) => centre(x) - centre(y));
    const edge = body.length ? [...body.map((l) => l.x1)].sort((x, y) => x - y)[Math.floor(0.75 * (body.length - 1))] : b.x1;
    const ends = body.slice(0, -1).filter((l) => l.x1 >= edge - Math.max(1.5, 0.3 * hMed)).length;
    // 格里的块排满到格的右边才是两端对齐（三行的公司名，末行短，前两行的右端恰好相近，不是两端对齐）
    const inCell = cellOf(b);
    const full = !inCell || edge >= inCell.x1 - 1.5 * hLetter;
    const align: ScanTextBlock["align"] = centred.has(b) ? "center" : body.length >= 3 && ends >= 0.7 * (body.length - 1) && full ? "both" : "left";
    // 四周留一点空：框正好贴着字时，换成文字后最后一个字母可能折到下一行
    // 不连墨迹的浅笔画（faintBox，见上）伸到块外的，块的范围也跟着扩大
    const lb = letterBox.get(k), fb = faintBox.get(k);
    const bx0 = Math.min(b.x0, lb?.x0 ?? b.x0, fb?.x0 ?? b.x0), by0 = Math.min(b.y0, lb?.y0 ?? b.y0, fb?.y0 ?? b.y0);
    const bx1 = Math.max(b.x1, lb?.x1 ?? b.x1, fb?.x1 ?? b.x1), by1 = Math.max(b.y1, lb?.y1 ?? b.y1, fb?.y1 ?? b.y1);
    const x0 = Math.max(box.x0, bx0 - 1), y0 = Math.max(box.y0, by0 - 1), x1 = Math.min(box.x1, bx1 + 1.5), y1 = Math.min(box.y1, by1 + 1);
    const c0 = Math.max(0, Math.floor(((x0 - box.x0) / bw) * w)), c1 = Math.min(w, Math.ceil(((x1 - box.x0) / bw) * w));
    const r0 = Math.max(0, Math.floor(((y0 - box.y0) / bh) * h)), r1 = Math.min(h, Math.ceil(((y1 - box.y0) / bh) * h));
    const pw = Math.max(1, c1 - c0), ph = Math.max(1, r1 - r0), crop = new Uint8Array(pw * ph).fill(255);
    // 碰着手写的标签、补全了的手写（见上）：块图是框里全部的墨迹；手写的块不带框里印刷字的块的字、标签块框里的墨迹（那些块
    // 换成译文，标签框里的墨迹由调用方去掉：手写的块图叠在上面，英文又露出来）
    // 碰着手写的标签一行（fusedLabels）：块图是框里全部的墨迹，标签与手写连成一团的字母也在里面，读得出整行标签
    const touchedHere = touchedBlocks.has(b) || fusedLabels.has(b), handHere = touchedHere && touchedKind.get(b) === "hand";
    for (let y = 0; y < ph; y++) {
      const row = (r0 + y) * w, gr = Math.floor((r0 + y) / f) * gw;
      for (let x = 0; x < pw; x++) {
        const i = row + c0 + x;
        if (data[i] < 128) {
          const o = owner[label[gr + (((c0 + x) / f) | 0)]];
          if (o === k + 1 || letterOf[i] === k + 1 ||
            (touchedHere && !(handHere && ((o > 0 && plainText(ordered[o - 1])) || inLabel(c0 + x, r0 + y))))) crop[y * pw + x] = data[i];
        } else if (faintOf && faintOf[i] === k + 1) crop[y * pw + x] = faintTone(data[i]);
      }
    }
    // 行数不算单独成行的 i 上的点、上标（比半个字高还矮的行段）
    const { col, band } = place.get(b)!;
    // 块图的白底透明（1.4.0）：块的框盖到签名的一角（签署栏那一块伸到上一行的行尾），留着原图的块（没读出字、只有签名标记）
    // 的白底把框里签名的笔画盖住（2026-12-01 复测，第 24 页第 2 位见证人签名的上沿）
    // 竖笔的粗细：块图里横向的墨迹段的平均长度（pt）。横笔、下划线、粘连的字是长段，只算三成字号以内的
    {
      const perPt = w / bw, cap = 0.3 * size * perPt;
      let runs = 0, runPx = 0;
      for (let y = 0; y < ph; y++) {
        let cur = 0;
        for (let x = 0; x <= pw; x++) {
          if (x < pw && crop[y * pw + x] < 255) cur++;
          else if (cur) { if (cur <= cap) { runs++; runPx += cur; } cur = 0; }
        }
      }
      stems.push(runs >= 20 ? runPx / runs / perPt : 0);
      glyphCount.push(b.lines.reduce((t, l) => t + l.items.length, 0));
    }
    // 格里的块：译文可以用到整个格宽（表头“Number of Issued / Shares”原文折成两行，框只有第一行那么宽，“已发行股份数目”放不下
    // 一行）。居中的块两边都放到格边，靠左的只往右放；框里的原图仍按原位置、原大小
    const pad = Math.max(1.5, Math.min(4, 0.3 * hLetter));
    const frame = inCell && inCell.x1 - inCell.x0 > 2 * pad
      ? { x0: Math.min(x0, align === "center" ? inCell.x0 + pad : x0), x1: Math.max(x1, inCell.x1 - pad) } : undefined;
    out.push({ x0, y0, x1, y1, lines: realLines(b), pitch: pitch > 0 ? pitch : 1.2 * size, size, align, col, band,
      ...(frame && (frame.x0 < x0 - 0.5 || frame.x1 > x1 + 0.5) ? { frame } : {}),
      ...(underlines[k] ? { underline: underlines[k] } : {}),
      ...(furnitureBands.has(band) ? { furniture: true } : {}), ...(touchedBlocks.has(b) ? { touched: touchedKind.get(b) } : {}), png: encodePngBits(pw, ph, crop, true), pxW: pw, pxH: ph });
  }
  // 粗体（2026-12-01 复测，股东协议封面的标题和各方名称、“4. BOARD OF DIRECTORS”：译文都成了常规体）：竖笔比本页正文粗出
  // 两成五以上——按字号折算的粗细与绝对粗细都要粗：只看折算的，全是 x 高度字母的“among”字号量小了、折算后显粗；只看绝对的，
  // 字号大的常规体标题显粗。正文：本页两行以上的块的中位数；没有的页（封面）取最细的块（页上全是粗体时一个也不标，不会标错）
  {
    const ok = out.map((b, k) => stems[k] > 0 && !b.furniture && glyphCount[k] >= 3);
    const body = out.map((_, k) => k).filter((k) => ok[k] && out[k].lines >= 2);
    const pool = body.length ? body : out.map((_, k) => k).filter((k) => ok[k]);
    if (pool.length) {
      const at = (k: number) => (body.length ? median(pool.map((j) => stems[j])) : stems[k]);
      const ref = body.length ? -1 : pool.reduce((a, k) => (stems[k] < stems[a] ? k : a), pool[0]);
      const absRef = at(ref), relRef = body.length ? median(pool.map((j) => stems[j] / out[j].size)) : stems[ref] / out[ref].size;
      const sizeMed = median(out.filter((b) => !b.furniture).map((b) => b.size));
      for (const [k, b] of out.entries()) {
        if (!stems[k] || b.lines > 3 || glyphCount[k] < 2) continue;
        // 比本页一般的字大三成以上的（大标题）还要按字号折算后粗：常规体的大字笔画本来就粗
        if (stems[k] >= 1.25 * absRef && (b.size <= 1.3 * sizeMed || stems[k] / b.size >= 1.25 * relRef)) b.bold = true;
      }
    }
  }
  if (process.env.BLOCK_DEBUG) for (const [k, b] of out.entries()) console.error(JSON.stringify({ k, b: [b.x0, b.y0, b.x1, b.y1].map(Math.round), size: b.size, align: b.align, bold: b.bold, underline: b.underline, touched: b.touched, stem: Math.round(stems[k] * 1000) / 1000 }));
  if (color) {
    // 彩色页：抹掉的是块的字形；块的范围里另外抹掉扫描的碎点（不到 1.3 pt、没归进块的小墨迹）。签名这样的大笔画不动
    const erase = new Uint8Array(w * h), inBlock = new Uint8Array(w * h);
    for (let i = 0; i < w * h; i++) if (data[i] < 128 && cleared[i] >= 128) erase[i] = 1;
    const tinyCols = Math.max(1, Math.ceil(1.3 / ux)), tinyRows = Math.max(1, Math.ceil(1.3 / uy));
    for (const b of out) {
      const c0 = Math.max(0, px(b.x0)), c1 = Math.min(w - 1, px(b.x1)), r0 = Math.max(0, py(b.y0)), r1 = Math.min(h - 1, py(b.y1));
      for (let r = r0; r <= r1; r++) {
        const gr = Math.floor(r / f) * gw;
        for (let c = c0; c <= c1; c++) {
          const i = r * w + c;
          inBlock[i] = 1;
          if (erase[i] || data[i] >= 128) continue;
          const id = label[gr + ((c / f) | 0)], cp = id ? comps[id - 1] : undefined;
          if (!cp || (cp.c1 - cp.c0 < tinyCols && cp.r1 - cp.r0 < tinyRows)) erase[i] = 1;
        }
      }
    }
    return { blocks: out, background: colorBackground(color, data, erase, inBlock, w, h), figures, form: formPage };
  }
  return { blocks: out, background: encodePngBits(w, h, cleared), figures, form: formPage };

  function ruleLetters(rows: (Ln & { block: number })[], now: Uint8Array): { block: number; pixels: number[]; band: Ln }[] {
    const longPx = Math.max(6, Math.round((1.5 * hMed / bw) * w));
    // 线的粗细上限（1.2 pt，至少 3 像素）：一段线条的一小截不比它粗；同一条线上的接触点相差不过它
    const thick = Math.max(3, Math.round((1.2 / bh) * h));
    const isInk = (i: number) => now[i] < 128;
    const run = (i: number, step: number, limit: number, x: number) => {
      let n = 1;
      for (let k = 1, j = i - step; k < limit && j >= 0 && (step !== 1 || x - k >= 0) && isInk(j); k++, j -= step) n++;
      for (let k = 1, j = i + step; k < limit && j < w * h && (step !== 1 || x + k < w) && isInk(j); k++, j += step) n++;
      return n;
    };
    const found: { block: number; pixels: number[]; band: Ln }[] = [];
    // 每个像素归了哪一团（从 1 起）
    const seen = new Int32Array(w * h);
    let blobs = 0;
    for (const l of rows) {
      // 行尾碰到竖线的字母（“LIMITE｜D”）在行外：左右各多一个字高
      const c0 = Math.max(0, px(l.x0 - hMed)), c1 = Math.min(w - 1, px(l.x1 + hMed));
      const r0 = Math.max(0, py(l.y0 - 0.5 * hMed)), r1 = Math.min(h - 1, py(l.y1 + 0.5 * hMed));
      const lineBottom = py(l.y1 - 0.2 * hMed);
      // 线条像素：横的（1）、竖的（2），都不是的 0
      const ruleAt = (i: number, x: number) => (run(i, 1, longPx, x) >= longPx ? 1 : run(i, w, longPx, x) >= longPx ? 2 : 0);
      for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) {
        const i = r * w + c;
        if (seen[i] || !isInk(i) || ruleAt(i, c)) continue;
        // 一团：八邻接、不含线条像素。从这一行里的墨迹起，连着的整团都算进来（1.4.6：原来只看这一行的范围以内，
        // 伸出这一行的线条被截成一小段，像个字母）；比字母大的（超过 1.3 个字高）不再往下找
        const size = Math.round((1.3 * hMed / bh) * h);
        const blob: number[] = [i], id = ++blobs;
        seen[i] = id;
        let touches = false, big = false, bx0 = c, bx1 = c, by0 = r, by1 = r;
        const contacts: number[] = [];
        for (let k = 0; k < blob.length && !big; k++) {
          const q = blob[k], qx = q % w, qy = (q - qx) / w;
          for (let dy = -1; dy <= 1 && !big; dy++) for (let dx = -1; dx <= 1; dx++) {
            const nx = qx + dx, ny = qy + dy;
            if ((!dx && !dy) || nx < 0 || nx >= w || ny < 0 || ny >= h) continue;
            const n = ny * w + nx;
            if (!isInk(n)) continue;
            const o = ruleAt(n, nx);
            if (o) { touches = true; contacts.push(o === 1 ? -1 - ny : 1 + nx); continue; }
            // 接着别的行已经看过、不是字母的一团：同一笔更长的线
            if (seen[n]) { if (seen[n] !== id) { big = true; break; } continue; }
            seen[n] = id;
            blob.push(n);
            bx0 = Math.min(bx0, nx); bx1 = Math.max(bx1, nx); by0 = Math.min(by0, ny); by1 = Math.max(by1, ny);
            if (bx1 - bx0 > size || by1 - by0 > size) { big = true; break; }
          }
        }
        if (big || by0 > lineBottom || blob.length < 4) continue;
        // 表单页：整团落在这一行上下各半个字高以内才是这一行的字母。手写的字（配偶职业"insurance"的 i、a）从行下伸上来碰着
        // 标签"Spouse's occupation"一行的范围，又碰着下面的填写线，当成字母抹掉，手写缺了笔画（2026-12-04 会话 b5230d7c）
        if (formPage && (by0 < r0 || by1 > r1)) continue;
        // 线条的一段，不是字母（1.4.6）：
        //   - 接着两条线（两条横线、两条竖线，或一横一竖）：判断框的斜边（从框的上沿到接箭头线的尖角）、圆角框的弧
        //     （上沿到下沿）；
        //   - 只接着一条线、却不比线粗：略斜的框线、箭头线逐行错开的一小段（横竖都不够长，不算"线条像素"）。
        // 字母只碰到一条线，而且比线粗：下伸的 g 落在格底的横线上，D 被右边的竖线穿过。原来这些线段都当成碰到线的字母
        // 抹掉：WO2017038541A1 第 6、10、22、31 页的流程图，判断框的斜边、"エンド"框的弧、YES 旁的箭头线在底图上断开
        // （2026-12-04）。contacts：碰到的横线记 -1-y，竖线记 1+x
        let hy0 = Infinity, hy1 = -Infinity, vx0 = Infinity, vx1 = -Infinity;
        for (const v of contacts) {
          if (v < 0) { hy0 = Math.min(hy0, -1 - v); hy1 = Math.max(hy1, -1 - v); } else { vx0 = Math.min(vx0, v - 1); vx1 = Math.max(vx1, v - 1); }
        }
        const lines = (hy1 < hy0 ? 0 : hy1 - hy0 > thick ? 2 : 1) + (vx1 < vx0 ? 0 : vx1 - vx0 > thick ? 2 : 1);
        if (lines >= 2) continue;
        if ((hy1 >= hy0 && by1 - by0 + 1 <= thick) || (vx1 >= vx0 && bx1 - bx0 + 1 <= thick)) continue;
        //   - 细细的一竖（一横），两头顺着它的方向都接着线、旁边没有贴着同方向的线（1.4.22）：是格线浅了、断开的一截，不是
        //     字母。ABB 登记摘录（2026-12-11 会话 6efe8934）表头"Ref"右边那道竖线：上端浅了一截，上头碰着表头的横线，下头断断
        //     续续地接到下一道横线，横竖都不够长、不算线条像素，当成"Ref"的末一个字母归进块图（原来是"Registered office"一行
        //     先看到它、隔得远不收，按块的先后时有时无）。每一头：在它自己的宽度（高度）里一个字高以内走到线条像素，路上一半以上的
        //     像素行（列）有墨迹（紧挨着的算接着）。碰着格线的细字母只有一头接着线；贴着竖线的字母（"lived"的 l、被竖线穿过的
        //     D 的半边）旁边就是那道线，照旧是字母
        {
          const wide = bx1 - bx0 + 1, tall = by1 - by0 + 1, reach = Math.max(3, Math.round((hMed / bh) * h));
          const vertical = wide <= 2 * thick && tall >= 3 * wide, horizontal = tall <= 2 * thick && wide >= 3 * tall;
          const ruleIs = (x: number, y: number, kind: number) => x >= 0 && x < w && y >= 0 && y < h && isInk(y * w + x) && ruleAt(y * w + x, x) === kind;
          let beside = false;
          if (vertical) {
            for (let y = by0; y <= by1 && !beside; y++) for (const x of [bx0 - 2, bx0 - 1, bx1 + 1, bx1 + 2]) if (ruleIs(x, y, 2)) { beside = true; break; }
          } else if (horizontal) {
            for (let x = bx0; x <= bx1 && !beside; x++) for (const y of [by0 - 2, by0 - 1, by1 + 1, by1 + 2]) if (ruleIs(x, y, 1)) { beside = true; break; }
          }
          const joins = (sign: number) => {
            let inked = 0;
            for (let d = 1; d <= reach; d++) {
              let ink = false, rule = false;
              if (vertical) {
                const y = sign < 0 ? by0 - d : by1 + d;
                if (y < 0 || y >= h) return false;
                for (let x = bx0; x <= bx1; x++) if (isInk(y * w + x)) { ink = true; if (ruleAt(y * w + x, x)) rule = true; }
              } else {
                const x = sign < 0 ? bx0 - d : bx1 + d;
                if (x < 0 || x >= w) return false;
                for (let y = by0; y <= by1; y++) if (isInk(y * w + x)) { ink = true; if (ruleAt(y * w + x, x)) rule = true; }
              }
              if (rule) return d <= 2 || inked >= 0.5 * (d - 1);
              if (ink) inked++;
            }
            return false;
          };
          if ((vertical || horizontal) && !beside && joins(-1) && joins(1)) continue;
        }
        // 挨着线条：连通块是按约 2 像素的格子连的，隔着一两个像素的字母和线条已连成一块；在这个距离内找线条像素
        for (let y = Math.max(0, by0 - f - 1); y <= Math.min(h - 1, by1 + f + 1) && !touches; y++)
          for (let x = Math.max(0, bx0 - f - 1); x <= Math.min(w - 1, bx1 + f + 1) && !touches; x++)
            if (isInk(y * w + x) && ruleAt(y * w + x, x)) touches = true;
        if (!touches) continue;
        // 已经归了块的字形不算（它们已抹掉）；这团里没有块的字形才是表格线带着的字母
        if (blob.some((q) => owner[label[Math.floor(Math.floor(q / w) / f) * gw + (((q % w) / f) | 0)]])) continue;
        found.push({ block: l.block, pixels: blob, band: l });
      }
    }
    return found;
  }
}

/**
 * 彩色扫描页（1.4.5）的底图：彩色原图上抹掉分了块的字形和块里的碎点（erase）。这些像素、紧挨着它们的三圈压缩毛边和
 * 块的范围里比纸色深的浅灰（都不算红色的）
 * 按四周没抹的像素由外向里补（压在红色印章上的黑字补成印章的红，别处补成纸色）；与纸色只差一点的像素取纸色（扫描的
 * 噪点，图片小很多）。红色的印章、签名、别的颜色都照原样留着
 */
function colorBackground(color: { data: Uint8Array | Uint8ClampedArray; ch: 1 | 3 | 4 }, ink: Uint8Array | Uint8ClampedArray,
  erase: Uint8Array, inBlock: Uint8Array, w: number, h: number): Buffer {
  const { data, ch } = color;
  const at = (i: number, k: number) => (ch === 1 ? data[i] : data[i * ch + k]);
  const redness = (i: number) => (ch === 1 ? 0 : data[i * ch] - Math.max(data[i * ch + 1], data[i * ch + 2]));
  const hist = [new Uint32Array(256), new Uint32Array(256), new Uint32Array(256)];
  let total = 0;
  for (let i = 0; i < w * h; i += 7) {
    if (ink[i] < 200 || redness(i) >= 25) continue;
    for (let k = 0; k < 3; k++) hist[k][at(i, k)]++;
    total++;
  }
  const paper = hist.map((hc) => { let n = 0; for (let v = 0; v < 256; v++) { n += hc[v]; if (n >= total / 2) return v; } return 255; });
  if (!total) paper.fill(255);
  const paperInk = Math.round(0.299 * paper[0] + 0.587 * paper[1] + 0.114 * paper[2]);
  // 抹掉的像素（erase），再向外三圈（JPEG 压缩在字的四周留下一圈比纸色深一点的灰边）
  const gone = erase;
  let ring = gone;
  for (let pass = 0; pass < 3; pass++) {
    const next = Uint8Array.from(ring);
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
      if (!ring[y * w + x]) continue;
      for (let dy = -1; dy <= 1; dy++) for (let dx = -1; dx <= 1; dx++) {
        const nx = x + dx, ny = y + dy;
        if (nx >= 0 && nx < w && ny >= 0 && ny < h) next[ny * w + nx] = 1;
      }
    }
    ring = next;
  }
  const out = new Uint8Array(w * h * 3);
  const unknown = new Uint8Array(w * h);
  let todo: number[] = [];
  for (let i = 0; i < w * h; i++) {
    const c0 = at(i, 0), c1 = at(i, 1), c2 = at(i, 2);
    // 毛边、块的范围里比纸色深出一截的浅灰（印刷字的残影）也补：译文写在这里，残影会让人当成没抹干净的原文。签名的
    // 深色笔画（灰度不到 100）不补。压在印章上的黑字留下的暗红（红通道不到 185，印章本身的红在 200 以上）同样补成印章的红
    const near0 = ring[i] || inBlock[i];
    const faint = near0 && ink[i] >= 100 && ink[i] < paperInk - 4 && redness(i) < 25;
    const murky = near0 && redness(i) >= 25 && at(i, 0) < 185;
    if (gone[i] || faint || murky) { unknown[i] = 1; todo.push(i); continue; }
    const near = Math.max(Math.abs(c0 - paper[0]), Math.abs(c1 - paper[1]), Math.abs(c2 - paper[2])) <= 24;
    out[3 * i] = near ? paper[0] : c0; out[3 * i + 1] = near ? paper[1] : c1; out[3 * i + 2] = near ? paper[2] : c2;
  }
  // 由外向里补：每一遍，四周已知的像素有三个以上的取它们的平均
  for (let pass = 0; pass < 12 && todo.length; pass++) {
    const fill: Array<[number, number, number, number]> = [], rest: number[] = [];
    for (const i of todo) {
      const x = i % w, y = (i - x) / w;
      let n = 0, r = 0, g = 0, b = 0;
      for (let dy = -1; dy <= 1; dy++) for (let dx = -1; dx <= 1; dx++) {
        const nx = x + dx, ny = y + dy;
        if ((!dx && !dy) || nx < 0 || nx >= w || ny < 0 || ny >= h) continue;
        const j = ny * w + nx;
        if (unknown[j]) continue;
        n++; r += out[3 * j]; g += out[3 * j + 1]; b += out[3 * j + 2];
      }
      if (n >= 3) fill.push([i, r / n, g / n, b / n]); else rest.push(i);
    }
    if (!fill.length) break;
    for (const [i, r, g, b] of fill) { out[3 * i] = Math.round(r); out[3 * i + 1] = Math.round(g); out[3 * i + 2] = Math.round(b); unknown[i] = 0; }
    todo = rest;
  }
  for (const i of todo) { out[3 * i] = paper[0]; out[3 * i + 1] = paper[1]; out[3 * i + 2] = paper[2]; }
  // 灰度的扫描（pdf.js 把 8 位灰度图也给成 RGB）写成灰度图，小三分之二
  let gray = true;
  for (let i = 0; i < w * h && gray; i += 3) if (Math.abs(out[3 * i] - out[3 * i + 1]) > 2 || Math.abs(out[3 * i + 1] - out[3 * i + 2]) > 2) gray = false;
  if (gray) {
    const one = new Uint8Array(w * h);
    for (let i = 0; i < w * h; i++) one[i] = out[3 * i + 1];
    return encodePng(w, h, one, 1);
  }
  return encodePng(w, h, out, 3);
}

/**
 * 彩色扫描页的“印刷墨迹”灰度（1.4.5）：拆块、认字都看它。红色（印章、红色的签名）按最亮的通道算，就不是墨迹，
 * 不拆进文字块、也不被当成附图，留在底图上；黑色、深蓝、深灰按亮度算。黑字压在红章上的地方三个通道都暗，仍是墨迹
 */
export function printInk(pixels: { data: Uint8Array | Uint8ClampedArray; w: number; h: number; ch: 1 | 3 | 4 }): { data: Uint8Array; w: number; h: number } {
  const { data, w, h, ch } = pixels;
  const out = new Uint8Array(w * h);
  for (let i = 0, j = 0; i < w * h; i++, j += ch) {
    if (ch === 1) { out[i] = data[j]; continue; }
    const r = data[j], g = data[j + 1], b = data[j + 2];
    out[i] = r - Math.max(g, b) > 50 ? Math.max(r, g, b) : Math.round(0.299 * r + 0.587 * g + 0.114 * b);
  }
  return { data: out, w, h };
}

/**
 * 拍照或灰度扫描的页上笔画浅的字（1.4.19）：拆块按灰度 128 认墨迹，笔画灰到 130–150 的字（2026-12-09 会话 60464e6d，
 * 用手机拍的 ABB 登记摘录：页眉、表头的细字）在 128 处断成一粒粒的碎点，碎点不到 1.3 pt 当成噪点丢掉，剩下的笔画连不成字，
 * 这些字既不进块，也不算附图，留在底图上没有翻译。这种页的灰度直方图在墨迹与纸色之间的分界（Otsu 阈值）高出 128 一大截，
 * 按 128 二值化时的碎点（不过 2×2 像素的连通块）比按分界二值化时多出几倍。三条都满足才算：
 *   - 分界在 170 以上（黑白扫描、1 位图没有中间灰度，分界是 0；彩色签署页的分界在 146–168）；
 *   - 按 128 二值化有 300 个以上连通块（有成页的字），其中一成以上是碎点；
 *   - 碎点比按分界二值化多出三倍以上（彩色签署页的淡紫底纹在分界处反而碎得更多）。
 * 返回分界与取墨迹的灰度上限（分界的 0.92 倍）；不是这种页返回 undefined
 */
export function faintInk(ink: { data: Uint8Array | Uint8ClampedArray; w: number; h: number }): { otsu: number; cut: number } | undefined {
  const { data, w, h } = ink;
  const hist = new Float64Array(256);
  for (let i = 0; i < w * h; i++) hist[data[i]]++;
  let sum = 0;
  for (let v = 0; v < 256; v++) sum += v * hist[v];
  let w0 = 0, m0 = 0, best = -1, otsu = 0;
  for (let t = 0; t < 255; t++) {
    w0 += hist[t]; m0 += t * hist[t];
    const w1 = w * h - w0;
    if (!w0 || !w1) continue;
    const d = m0 / w0 - (sum - m0) / w1, v = w0 * w1 * d * d;
    if (v > best) { best = v; otsu = t; }
  }
  if (otsu < 170) return undefined;
  const at128 = speckCount(data, w, h, 128);
  if (at128.n < 300 || at128.tiny < 0.1 * at128.n) return undefined;
  const atOtsu = speckCount(data, w, h, otsu);
  if (at128.tiny < 3 * Math.max(1, atOtsu.tiny)) return undefined;
  return { otsu, cut: Math.round(0.92 * otsu) };
}

/** 把 faintInk 找出的浅笔画加深：灰度在 cut 以下的压到 128 以下（拆块认作墨迹），cut 到分界之间的挪到 128 到分界之间，分界以上（纸色）不动 */
export function darkenFaint(data: Uint8Array, faint: { otsu: number; cut: number }): void {
  const { otsu, cut } = faint, lut = new Uint8Array(256);
  for (let v = 0; v < 256; v++) lut[v] = v < cut ? Math.floor((v * 127) / cut) : v < otsu ? Math.round(128 + ((v - cut) * (otsu - 128)) / (otsu - cut)) : v;
  for (let i = 0; i < data.length; i++) data[i] = lut[data[i]];
}

/** 灰度低于 thr 的像素按八邻接连成的块数，与其中外接框不过 2×2 像素的碎点数 */
function speckCount(data: Uint8Array | Uint8ClampedArray, w: number, h: number, thr: number): { n: number; tiny: number } {
  const seen = new Uint8Array(w * h), stack = new Int32Array(w * h);
  let n = 0, tiny = 0;
  for (let s = 0; s < w * h; s++) {
    if (seen[s] || data[s] >= thr) continue;
    let top = 0, x0 = w, x1 = -1, y0 = h, y1 = -1;
    seen[s] = 1; stack[top++] = s;
    while (top) {
      const i = stack[--top], x = i % w, y = (i - x) / w;
      x0 = Math.min(x0, x); x1 = Math.max(x1, x); y0 = Math.min(y0, y); y1 = Math.max(y1, y);
      for (let dy = -1; dy <= 1; dy++) {
        const ny = y + dy;
        if (ny < 0 || ny >= h) continue;
        for (let dx = -1; dx <= 1; dx++) {
          const nx = x + dx, j = ny * w + nx;
          if (nx < 0 || nx >= w || seen[j] || data[j] >= thr) continue;
          seen[j] = 1; stack[top++] = j;
        }
      }
    }
    n++;
    if (x1 - x0 < 2 && y1 - y0 < 2) tiny++;
  }
  return { n, tiny };
}

/** 成行的字形：相邻（间距不超过约一个字）且对齐的字形连成一行；数长度 ≥ 150 pt、至少 12 个字形的行，横竖都算 */
function countLines(glyphs: Box[], minGlyphs = 12, minWidth = 150): number {
  return lineBoxes(glyphs, minGlyphs, minWidth).length;
}

/**
 * 成行的字形的外接框（横排的；竖排的行转置回页面坐标）。只算顺着这一行读的字（见 readsAlong）：
 * 虚线的一段段、并排的一串转了向的标注连成的"行"不算
 */
function lineBoxes(glyphs: Box[], minGlyphs = 12, minWidth = 150): Box[] {
  const n: Box[] = [];
  for (const vertical of [false, true]) {
    // 竖排时把坐标转置，按同一套逻辑数
    const g = glyphs.map((b) => (vertical ? { x0: b.y0, x1: b.y1, y0: b.x0, y1: b.x1 } : b)).sort((a, b) => a.x0 - b.x0);
    const used = new Uint8Array(g.length);
    let across: ReturnType<typeof acrossGap> | undefined;
    for (let i = 0; i < g.length; i++) {
      if (used[i]) continue;
      used[i] = 1;
      let count = 1, x0 = g[i].x0, x1 = g[i].x1, y0 = g[i].y0, y1 = g[i].y1;
      const members = [i];
      for (let j = i + 1; j < g.length; j++) {
        if (used[j]) continue;
        const q = g[j];
        if (q.x0 - x1 > 14) break;
        // 同一行：纵向范围与行大半重合
        const ov = Math.min(y1, q.y1) - Math.max(y0, q.y0);
        if (ov < 0.4 * Math.min(y1 - y0, q.y1 - q.y0)) continue;
        used[j] = 1;
        count++;
        members.push(j);
        x1 = Math.max(x1, q.x1);
        // 行高不随着并进来的字无限长高（否则一行会吞掉上下行）
        if (y1 - y0 < 14) { y0 = Math.min(y0, q.y0); y1 = Math.max(y1, q.y1); }
      }
      if (count < minGlyphs || x1 - x0 < minWidth || y1 - y0 > 24) continue;
      if (!readsAlong(g, members, (across ??= acrossGap(g)))) continue;
      n.push(vertical ? { x0: y0, x1: y1, y0: x0, y1: x1 } : { x0, x1, y0, y1 });
    }
  }
  return n;
}

/**
 * 连成一"行"的字形（g 里的下标，按 x0 从左到右；竖排的已转置成横排）是不是顺着这一行读的字（1.4.6）：
 *   - 字形垂直于行的方向不到 2 pt 的（中位数）是虚线的一段段、点线，不是字；
 *   - 三分之二以上的字形，上下（竖排时左右）紧挨着行外的另一个字形、比与同一行左右相邻的字形还近的，是并排的一串转了向的
 *     标注：每个标注竖着写（"20−1""20−2"……），各标注的第一个字、第二个字分别连成一"行"。一行字左右的字距比上下的行距小，
 *     字与上下行之间隔着行距。
 * 原来这两样都算成行：WO2017038541A1 图 25–27（第 27–29 页）时间轴下并排的标注 F1T…F15T、20−1…20−15，图 6（第 8 页）
 * 虚线框的竖边，在图形块里连成两行以上，整块被当成表格、文本框而不是附图，页面当成文字页按块拆开——转了向的标注排成横的
 * 文本框、拆成单字，图 26 斜排的一串矩形被当成字从底图上抹掉（2026-12-04 会话 f9f23b1f）
 */
function readsAlong(g: Box[], members: number[], across: (i: number, row: ReadonlySet<number>) => number): boolean {
  const thick = members.map((i) => g[i].y1 - g[i].y0).sort((a, b) => a - b);
  if (thick[thick.length >> 1] < 2) return false;
  const row = new Set(members);
  let stacked = 0;
  for (let k = 0; k < members.length; k++) {
    const b = g[members[k]];
    const before = k > 0 ? Math.max(0, b.x0 - g[members[k - 1]].x1) : Infinity;
    const after = k + 1 < members.length ? Math.max(0, g[members[k + 1]].x0 - b.x1) : Infinity;
    if (across(members[k], row) < Math.min(before, after)) stacked++;
  }
  return 3 * stacked < 2 * members.length;
}

/**
 * 每个字形上下（行外）最近的字形隔多远：横向与它大半重合（不少于两者中较窄者的一半）、上下不交叠（容 0.5 pt）的字形里
 * 最近的那个，没有的是 Infinity。按横向 8 pt 一格分桶，只看它横跨的那几格
 */
function acrossGap(g: Box[]): (i: number, row: ReadonlySet<number>) => number {
  const CELL = 8;
  const buckets = new Map<number, number[]>();
  for (let i = 0; i < g.length; i++) {
    for (let c = Math.floor(g[i].x0 / CELL); c <= Math.floor(g[i].x1 / CELL); c++) (buckets.get(c) ?? buckets.set(c, []).get(c)!).push(i);
  }
  return (i, row) => {
    const b = g[i];
    let best = Infinity;
    for (let c = Math.floor(b.x0 / CELL); c <= Math.floor(b.x1 / CELL); c++) {
      for (const j of buckets.get(c) ?? []) {
        if (j === i || row.has(j)) continue;
        const q = g[j];
        if (Math.min(b.x1, q.x1) - Math.max(b.x0, q.x0) < 0.5 * Math.min(b.x1 - b.x0, q.x1 - q.x0)) continue;
        const gap = Math.max(q.y0 - b.y1, b.y0 - q.y1);
        if (gap < -0.5) continue;
        best = Math.min(best, Math.max(0, gap));
      }
    }
    return best;
  };
}

/**
 * 没有文字层的整页扫描图看起来是不是文字页：成行的字很多；或者满页都是字形、没有比字大的线条。
 * 附图页有线框、箭头、曲线（外接框占了页面的相当一部分），标注都是短的。
 */
/**
 * 文字页还是附图页。blocks（--scan-blocks，文字按块放进文本框、图形留在垫底的图上）时另认两种文字页：
 *   - 签署页：成行的字不长（两栏的“SIGNED by …”“for and on behalf of”），签名、印章是零星的图形块；
 *   - 附表页：表格线是一个大的图形块，框里是一行行的名称、数字。
 * 附图以外的短行在 6 行以上、附图区域不到页面的一成半，就是文字页（2026-11-30 股东协议第 24、25 页：附图以外 52 行、
 * 11 行，附图区域 0.07、0.02；US20040163766A1 的附图页：附图区域 0.25 以上）。不分块时整页换成识别出的段落，
 * 签名、印章就没了，所以照旧
 */
export function looksLikeText(sc: Pick<ScanSplit, "textLines" | "glyphCount" | "graphicArea"> & Partial<Pick<ScanSplit, "wordLines" | "figureArea">>, blocks = false): boolean {
  if (sc.textLines >= 12 || (sc.graphicArea < 0.05 && sc.glyphCount >= 60)) return true;
  if (!blocks) return false;
  // 只有两三行正文的签署页（"IN WITNESS WHEREOF…"两行、公司名、"By:""Title:"和签名、页脚的“[Signature Page …]”）：
  // 短行不到 6 行，原来判成附图页，整页保留成图、不做文字识别（Project Panther APA 第 100、101 页，2026-12-03：成行的字 3 行、
  // 短行 4 行，附图区域 0.02、0.03）。附图区域不到页面的二十分之一、又有三行以上长行的，也是文字页
  return ((sc.wordLines ?? 0) >= 6 && (sc.figureArea ?? 1) < 0.15 && sc.glyphCount >= 100) ||
    (sc.textLines >= 3 && (sc.figureArea ?? 1) < 0.05 && sc.glyphCount >= 100);
}

/**
 * 扫描歪了多少（1.4.5，彩色扫描页）：印刷墨迹的点按各个角度投影到纵轴上，行最“齐”的角度（各行墨迹数的平方和最大）。
 * 正值：字行往右上方斜。不到 0.25° 的、算不出的返回 0。Series B 认购协议第 33、34 页歪了约 1.2°，一行字左右两端差出
 * 一个字高还多，左半行和右半行连不成一行，“IN WITNESS WHEREOF …”拆成两块分开翻译
 */
export function skewOf(ink: { data: Uint8Array | Uint8ClampedArray; w: number; h: number }): number {
  const { data, w, h } = ink;
  const step = Math.max(1, Math.round(Math.max(w, h) / 1200));
  const xs: number[] = [], ys: number[] = [];
  for (let y = 0; y < h; y += step) for (let x = 0; x < w; x += step) if (data[y * w + x] < 128) { xs.push(x / step); ys.push(y / step); }
  if (xs.length < 200 || xs.length > 400000) return 0;
  const H = Math.ceil(h / step) + Math.ceil(w / step) + 2;
  const score = (deg: number) => {
    const t = Math.tan((deg * Math.PI) / 180), rows = new Float64Array(2 * H);
    for (let i = 0; i < xs.length; i++) { const r = Math.round(ys[i] + xs[i] * t) + H; if (r >= 0 && r < 2 * H) rows[r]++; }
    let s = 0;
    for (let r = 0; r < rows.length; r++) s += rows[r] * rows[r];
    return s;
  };
  let best = 0, bestScore = score(0);
  for (let d = -4; d <= 4.0001; d += 0.1) { const v = score(d); if (v > bestScore) { best = d; bestScore = v; } }
  const coarse = best;
  for (let d = coarse - 0.1; d <= coarse + 0.1001; d += 0.02) { const v = score(d); if (v > bestScore) { best = d; bestScore = v; } }
  // 比不歪时齐不了多少的不算（没有成行的字，或本来就正）
  if (Math.abs(best) < 0.25 || bestScore < 1.05 * score(0)) return 0;
  return best;
}

/**
 * 按 skewOf 的角度把扫描图转正（双线性取样），图外的部分填纸色（页面四周的中位色）
 */
export function deskewPixels(pixels: { data: Uint8Array | Uint8ClampedArray; w: number; h: number; ch: 1 | 3 | 4 }, deg: number): { data: Uint8Array; w: number; h: number; ch: 1 | 3 | 4 } {
  const { data, w, h, ch } = pixels;
  const out = new Uint8Array(w * h * ch);
  const fill: number[] = [];
  for (let k = 0; k < ch; k++) {
    const v: number[] = [];
    for (let x = 0; x < w; x += 8) { v.push(data[x * ch + k], data[((h - 1) * w + x) * ch + k]); }
    for (let y = 0; y < h; y += 8) { v.push(data[(y * w) * ch + k], data[(y * w + w - 1) * ch + k]); }
    v.sort((a, b) => a - b);
    fill.push(v[Math.floor(v.length / 2)] ?? 255);
  }
  const t = (deg * Math.PI) / 180, cos = Math.cos(t), sin = Math.sin(t), cx = (w - 1) / 2, cy = (h - 1) / 2;
  for (let Y = 0; Y < h; Y++) {
    for (let X = 0; X < w; X++) {
      const u = X - cx, v = Y - cy;
      const sx = u * cos + v * sin + cx, sy = -u * sin + v * cos + cy;
      const o = (Y * w + X) * ch;
      const x0 = Math.floor(sx), y0 = Math.floor(sy);
      if (x0 < 0 || y0 < 0 || x0 >= w - 1 || y0 >= h - 1) { for (let k = 0; k < ch; k++) out[o + k] = fill[k]; continue; }
      const fx = sx - x0, fy = sy - y0;
      const i00 = (y0 * w + x0) * ch, i01 = i00 + ch, i10 = i00 + w * ch, i11 = i10 + ch;
      for (let k = 0; k < ch; k++) {
        const top = data[i00 + k] * (1 - fx) + data[i01 + k] * fx, bottom = data[i10 + k] * (1 - fx) + data[i11 + k] * fx;
        out[o + k] = Math.round(top * (1 - fy) + bottom * fy);
      }
    }
  }
  return { data: out, w, h, ch };
}
