/**
 * 版面重建：把 PDF 的"字在哪里、线在哪里"还原成 Word 的"段落、表格、分栏"
 *
 * 核心思路：Word 是流式排版，PDF 是绝对定位。为了在 Word 里得到同样的版面：
 *   - 表格：由边框线段构成的网格还原（含合并单元格、每条边框的有无/粗细/颜色、底纹、垂直对齐）；
 *   - 段落：按基线聚成行、按行距/缩进/是否折行聚成段，推断对齐方式、首行/悬挂缩进、制表位；
 *   - 位置：每段采用"固定行距 = PDF 实测行距"，段前距 = 与上一块的实测间距，使每一行的基线都落在原位置；
 *   - 分栏：检测贯穿版心的空白栏间距，用连续分节 + 分栏还原双栏排版；
 *   - 图片：以页面绝对坐标浮动定位（不参与文字流），位置与原 PDF 一致；
 *   - 每一页以分页开始，页与页之间不会互相推挤。
 */

import type { FillRect, ImageBox, PageModel, PathBox, Seg, Span } from "./extract.js";
import { collectHyphenated, collectWords, isSoftHyphen, wordCounts } from "../../documents/hyphen.js";
import { romanPage, settleFurniture, toRoman, type FrontMatter, type Furniture, type FurniturePick } from "./furniture.js";
import { measureWord } from "./fonts.js";
import { detectDropCaps, detectEquations, detectIconPaths, detectFigures, detectImageGrids, detectMaskInk, rawBase, rasterBox, removeInside, spansText, textHighlights, type Box, type MathCtx } from "./raster.js";
import { ruleXAt, ruleYAt, type FormRule, type ScanPiece, type ScanTextBlock } from "./scanLayer.js";
import { planDiagram, type DiagramPlan } from "./diagram.js";
import { takeWatermark, type WatermarkPlan } from "./watermark.js";

export interface Run {
  text: string;
  tab?: boolean;
  /** 行尾换行（逐行一致模式） */
  br?: boolean;
  /** 字符间距（pt，每个字符之后），还原 PDF 中的紧缩/加宽 */
  spacing?: number;
  /** 本行在原 PDF 中被压紧（两端对齐时压缩了词间距）：逐行一致模式下按实测值紧缩，保证不会折行 */
  lineSpacing?: number;
  /** 本段实测的字符间距（样式中的紧缩/加宽） */
  paraSpacing?: number;
  font: string;
  size: number;
  bold: boolean;
  italic: boolean;
  color: string;
  underline?: boolean;
  strike?: boolean;
  vertAlign?: "superscript" | "subscript";
  smallCaps?: boolean;
  /** 字距加宽的文字实测的字符间距（pt），优先于按样式统计的间距 */
  tracking?: number;
  /** 域（页眉页脚中的页码、总页数） */
  field?: "PAGE" | "NUMPAGES";
  /** 域的数字格式：页码补零到的位数（PAGE \# "000000"） */
  fieldDigits?: number;
  /** 页码写成罗马数字（PAGE \* roman / ROMAN：前置部分的页脚"~i~"） */
  fieldFormat?: "roman" | "ROMAN";
  /** 原 PDF 的分页位置（写成 lastRenderedPageBreak，浏览器预览据此分页） */
  pageMark?: boolean;
  /** 行内图片（没有文字编码的公式 / 符号）：text 为占位符 U+FFFC */
  img?: ImageBox;
  /** 行内图片底边在基线以下的距离（pt），写成字符位置（降低） */
  imgLower?: number;
  /** 行内图片的缩放比例（比行距略高的图缩小到正好放进一行，不撑高行距、不被固定行距裁掉） */
  imgScale?: number;
  /** 文字底色（突出显示 / 字符底纹），RRGGBB */
  shade?: string;
}

export interface TabStop { pos: number; align: "left" | "right"; /** 点状前导符（目录的引导点） */ leader?: "dot" }
export interface Border { width: number; color: string }

export interface Para {
  kind: "p";
  runs: Run[];
  /** 制表位只用于首行编号后的正文（编号比悬挂缩进宽）：跨页合并时不算"带制表位的段落" */
  labelTab?: boolean;
  align: "left" | "center" | "right" | "both";
  indLeft: number;
  indRight: number;
  firstLine: number;
  spaceBefore: number;
  lineHeight: number;
  /** 制表位（相对版心/栏的左边界，pt）；行末顶到右边界的编号等用右对齐制表位 */
  tabs: TabStop[];
  heading?: number;
  pageBreakBefore?: boolean;
  columnBreakBefore?: boolean;
  borderBottom?: Border;
  images?: ImageBox[];
  tiny?: boolean;
  sectionEnd?: SectionProps;
  size: number;
  /** 分隔线、竖线、色块等图形：页面绝对坐标，不参与文字流 */
  shapes?: Array<{ kind: "line" | "rect"; x0: number; y0: number; x1: number; y1: number; width: number; color: string; behind: boolean }>;
  /** 页眉页脚等：以页面绝对坐标定位的文本框（挂在页首锚点段落上，不参与文字流，不会被挤动） */
  textBoxes?: Array<{ x: number; y: number; w: number; h: number; para: Para; /** 框里的文字按框宽折行、框随文字长高（没有文字层的页上的文字块） */ wrap?: boolean; /** 给调用方的框名（pdf2word-block 页.块） */ name?: string; /** 给调用方的说明（wp:docPr 的 descr：文字块的版面位置、行数、字号、行距的 JSON） */ descr?: string }>;
  /** 逐行一致模式：每一行的 run 范围、自然宽度与可用宽度，用于最终的"不折行"校验 */
  lineFits?: Array<{ start: number; end: number; natural: number; chars: number; avail: number }>;
  /** 独占一段的行内图片（行间公式、图）：随文字流移动，前后文字增减时不会与文字重叠 */
  inlineImages?: ImageBox[];
  /** 随段落浮动、文字环绕的图片（首字下沉、作者照片等旁边有文字的图）：相对栏左边界 / 段落顶部定位 */
  floats?: Array<{ img: ImageBox; dx: number; dy: number }>;
  /** 区域（栏 / 页）的最后一段、第一段：流式模式下用于合并被分栏、分页切断的段落 */
  regionEnd?: boolean;
  regionStart?: boolean;
  /** 识别文字层（扫描件）上的段落：字号按字种给、逐行忽大忽小，跨页合并时字号放宽比较 */
  ocr?: boolean;
  /** 最后一行排满到右边界（段落可能在此被切断） */
  lastFull?: boolean;
  /** 原 PDF 中新的一页从这一段开始（流式模式）：写成 lastRenderedPageBreak，浏览器预览据此分页 */
  pageMark?: boolean;
  /** 与下段同页（表题与表格、图与图题不分开） */
  keepNext?: boolean;
  /** 页眉中的图片（徽标等）：相对页边距左边界 / 段落顶部定位，不环绕文字 */
  hfImages?: Array<{ img: ImageBox; dx: number; dy: number }>;
  /** 单倍行距（随字号）：关系图文本框里的段落，调用方缩小字号时行距跟着变小（固定行距不变，缩了字也放不下） */
  autoLine?: boolean;
  /** 关系图页（diagram.ts）：整页的图形与原位文本框，写成一个以页面绝对坐标定位的 Word 组合，挂在页首锚点段落上 */
  diagram?: DiagramPlan;
}

export interface Cell {
  width: number;
  gridSpan: number;
  vMerge?: "restart" | "continue";
  borders: { top: Border | null; left: Border | null; bottom: Border | null; right: Border | null };
  shade?: string;
  vAlign: "top" | "center" | "bottom";
  blocks: Para[];
  /**
   * 格内文字在原 PDF 上的位置（页面坐标，pt）：首行左端、首末行基线、行数、字号。只在排版阶段使用（判断无框线表格里
   * 只有第一格有字的行是不是上一行名称的折行），不写进 Word
   */
  geo?: {
    x0: number; firstBase: number; lastBase: number; lines: number; size: number;
    /** 末行右端、各行右端的最大值、首行第一个词的宽度（判断下一行的第一个词放不放得进上一行） */
    lastX1: number; maxX1: number; firstWord: number;
  };
}

export interface Table {
  kind: "table";
  /** 行高规则：逐行一致模式下固定行高（与原文完全一致，不会被撑高） */
  exactRows?: boolean;
  indent: number;
  colWidths: number[];
  rows: Array<{ height: number; cells: Cell[] }>;
  /** 浮动表格（页面绝对坐标，pt）：旁边并排有文字时使用，不占文字流 */
  float?: { x: number; y: number };
}

export type Block = Para | Table;

export interface SectionProps {
  cols: number; colWidths: number[]; colGap: number;
  /** 本节从第一页开始（流式模式）：首页使用"首页"页眉页脚 */
  titlePg?: boolean;
  /** 前置部分（罗马数字页码）的节：用前置部分的页眉页脚 */
  front?: boolean;
  /** 正文的第一节（前置部分之后）：从下一页开始，页码重新编号 */
  restart?: boolean;
  /** 前置部分的第一节（前面有封面）：从下一页开始，按罗马数字从前置部分第一页印的数编起 */
  frontStart?: boolean;
  /** 印页码之前的几页（专利公报的扉页和续页）的节：这几页都用首页的页眉页脚，不显示页码 */
  lead?: boolean;
  /** 本节的纸张大小（与全文不同时：横向的附图页夹在纵向的页中间）；省略时用全文的 */
  pageW?: number;
  pageH?: number;
  /** 本节从新的一页开始（纸张大小变了的节：分节符本身换页） */
  newPage?: boolean;
  /**
   * 本节的上边距（流式模式，与全文不同时）：扉页、前置部分之后的正文一节，正文各页都比扉页低一截起排（专利公报的
   * 说明书页顶有页眉，正文从页眉下两行起排）；省略时用全文的
   */
  marginTop?: number;
}

/** 页眉 / 页脚（流式模式）：首页、奇数页（默认）、偶数页 */
export interface HeaderSet { default?: Para[]; first?: Para[]; even?: Para[] }

export interface DocModel {
  pageW: number;
  pageH: number;
  margins: { top: number; bottom: number; left: number; right: number };
  blocks: Block[];
  finalSection: SectionProps;
  bodyFont: string;
  bodySize: number;
  stats: {
    pages: number; paragraphs: number; tables: number; images: number; vectorShapes: number; rotatedText: number; columnPages: number; figures: number; equations: number; inlineMath?: number;
    /**
     * 扫描页的位图层（可编辑排版）：拆开的文字页、格线垫底 + 文字放进文本框的表单页（页码从 1 起）；作为行内图片插回的漏认字、
     * 没保留的页眉页脚块与零散墨迹的个数，换成页码文字的页数
     */
    scan?: { textPages: number[]; formPages: number[]; blocks: number; inline: number; formWords: number; furniture: number; stray: number; pageNumbers: number; header: number; blockPages?: number[]; textBlocks?: number };
    /** 按原页保留图形、文字放进原位文本框的关系图页（页码从 1 起）；图形、文本框的个数 */
    diagram?: { pages: number[]; shapes: number; boxes: number };
  };
  /** 渲染为图片的区域中的文字（计入完整性校验） */
  rasterText: string;
  mode: LayoutMode;
  /** 流式模式：真正的页眉页脚（含页码域） */
  headers?: HeaderSet;
  footers?: HeaderSet;
  headerDist?: number;
  footerDist?: number;
  /** 第一页的页码（PDF 中印刷的页码不从 1 开始时） */
  pageNumStart?: number;
  /**
   * 前置部分（流式模式）：这几页的页眉页脚、罗马数字页码的格式与起始值（前置部分第一页印的数，目录第一页印 i 时是 1）；
   * bodyStart：正文第一页的页码
   */
  front?: { headers: HeaderSet; footers: HeaderSet; fmt: "lowerRoman" | "upperRoman"; start: number; bodyStart: number };
  /**
   * 印刷页码从第 page 页（从 0 起）才是 1、前面几页不印页码时（原文第 3 页印 1）：Word 的页码不能从负数起，
   * 前面几页单独成节（用首页的页眉页脚），正文一节从这一页起、从 1 编页。footer：这几页是否也用首页的页脚
   * （首页页脚里收了首页的注释时不用）
   */
  lead?: { page: number; footer: boolean };
  /**
   * 水印（流式模式，watermark.ts）：每页重复的浅色大图形，写进页眉、按页面绝对坐标衬在文字下方（Word 组合 pdf2word-watermark）
   */
  watermark?: WatermarkPlan;
  /** 需要告诉用户的版面取舍（如写不进 Word 页眉页脚的内容） */
  notes?: string[];
}

// ---------------------------------------------------------------------------
// 行
// ---------------------------------------------------------------------------

export interface Line {
  spans: Span[];
  x0: number; x1: number;
  top: number; bottom: number;
  baseline: number;
  size: number;
}

const CELL_MARGIN = 2.85; // pt，单元格左右边距（57 twips）
/**
 * 合同、法规里的条款编号：1.1 / 1.1.1 / 第一条 / （一） / (12) / (aa) / Article 5 / Section 2.1。
 * 律所文件的多级编号几乎都是"编号 + 制表符 + 悬挂缩进"，续行从编号后的正文位置起排
 */
const CLAUSE_LABEL = /^(\d{1,3}(\.\d{1,3}){1,4}\.?|第[一二三四五六七八九十百零〇\d]+[条章节款项]|[（(]\s*(\d{1,3}|[a-zA-Z]{1,2}|[ivxlcIVXLC]{1,6}|[一二三四五六七八九十]{1,3})\s*[)）]|[一二三四五六七八九十]{1,3}[、.．]|(Article|ARTICLE|Section|SECTION|Clause|CLAUSE)\s+\d{1,3}(\.\d{1,3})*\.?)$/;
/**
 * 行首是独立成段的编号 / 列表符号（单独一个文字片段）。minGap：编号与正文之间至少隔多宽（pt）。
 * 编号比悬挂缩进略窄时（"10.1"、"(iii)"），制表符只留下两三磅的间距，与普通空格差不多宽
 */
function labelLead(l: Line, minGap = 0): boolean {
  if (l.spans.length < 2) return false;
  const t = l.spans[0].text.trim(), gap = l.spans[1].x0 - l.spans[0].x1;
  return (BULLET.test(t) || CLAUSE_LABEL.test(t)) && gap > minGap;
}
/**
 * 行首连着的几个编号（"(d)⇥(i)⇥The Purchase Price …"：款号、项号叠在一行开头，各隔一个制表间距）各占一个文字片段：
 * 有几个。只算第一个时，第二个编号后的制表间距被当成行内的大间距，首行之后的续行另起一段：“…the Net” 与
 * “Working Capital as reflected …” 分开翻译，译成“增加额为净”（Project Panther APA 第 2.8(d)(i) 款，2026-12-03）
 */
function leadLabels(l: Line): number {
  let k = 0;
  while (k + 1 < l.spans.length) {
    const t = l.spans[k].text.trim();
    if (!(BULLET.test(t) || CLAUSE_LABEL.test(t))) break;
    k++;
  }
  return k;
}
/**
 * 行首的横线是上一行末尾片假名词的长音（"フ レ" / "— 厶"：识别文字层把长音"ー"认成破折号"—"），不是列表符号。
 * 当成列表符号时，"フレーム""パッケージ""ハードディスク"等词在行尾断开、下一行另起一段（2026-12-04 WO2017038541A1）。
 * 上一行以数字结束时同理：附图标记 "20-15" 在 "20" 后折行，"-15" 不是列表项
 */
const longVowel = (prev: string, first: string): boolean => /^[—–\-ー]$/.test(first) && /[ァ-ヶ\d]$/.test(prev.trimEnd());
/** 行首是编号、后面隔着制表间距（不是普通的词间空格）：新的条款 / 列表项 */
const labelHead = (l: Line): boolean => labelLead(l, 0.3 * l.size);
/**
 * 识别文字层（扫描件）里被拆成几个文字片段的段落号 / 权利要求号："[01" "00]"、"[01" "0 1" "]"、"[ 請 求 項" "1 0 ]"：
 * 识别框之间留了两三磅的空隙，编号认不出来，"[01" 之后到正文的大间距被当成制表间距，首行单独成段、正文的边界按页边算，
 * 一段话断成几段分别翻译（2026-12-04 WO2017038541A1 100 页版：[0100]、[0101]、[0113]、[0117]、[0119]、[0121]、[0131]
 * 等 14 段，权利要求书 [請求項 1] 起每一项）。合成一个片段（去掉中间的空格），后面的判断按普通的段落号处理。
 * 附图说明的 "[図N]" 同样是每一条的编号：认不出时，排满一行的上一条以句号结束，下一条被当成同一段的续行并进去
 */
function joinSplitLabel(l: Line): void {
  const first = l.spans[0];
  if (!first || first.img || l.spans.length < 3) return;
  const head = first.text.trim();
  if (!head.startsWith("[") || head.includes("]")) return;
  let text = head;
  for (let k = 1; k < Math.min(l.spans.length - 1, 4); k++) {
    const s = l.spans[k];
    if (s.img || s.x0 - l.spans[k - 1].x1 > Math.max(first.size, s.size)) return;
    const t = s.text.trim();
    // 右括号和后面的正文认在同一个识别框里（"[ 図" "12" "] 注目被写体…"）：括号归编号，其余的字留作正文
    const close = t.indexOf("]");
    const rest = close >= 0 ? t.slice(close + 1).trim() : "";
    text += close >= 0 ? t.slice(0, close + 1) : t;
    if (close < 0) continue;
    const label = text.replace(/\s+/g, "");
    if (!/^\[(?:[\dIlO]{2,6}|請求項\d{1,3}|図\d{1,3})\]$/.test(label)) return;
    const parts = l.spans.slice(0, k + 1);
    const sum = (f: (x: Span) => number | undefined) => (parts.every((x) => f(x) !== undefined) ? parts.reduce((t, x) => t + f(x)!, 0) : undefined);
    // 括号后还有正文时，按字数估出括号的右端，正文从那里起排
    const cut = rest ? s.x0 + ((s.x1 - s.x0) * (s.text.indexOf("]") + 1)) / Math.max(1, s.text.length) : s.x1;
    const merged: Span = {
      ...first, text: label, x1: cut, top: Math.min(...parts.map((x) => x.top)), bottom: Math.max(...parts.map((x) => x.bottom)),
      ...(rest ? { natural: undefined, wordW: undefined } : { natural: sum((x) => x.natural), wordW: sum((x) => x.wordW) }),
    };
    const tail: Span[] = rest ? [{ ...s, text: rest, x0: cut + 0.3 * s.size, natural: undefined, wordW: undefined }] : [];
    l.spans.splice(0, k + 1, merged, ...tail);
    return;
  }
}
/**
 * 编号被字体拆成两个文字片段：粗体的"3"、常规体的"."（2026-12-07 会话 4e39afc1，ON Semiconductor 保密协议第 3 条）。
 * 各自都不像编号，这一行不算以编号起头：编号后的制表间距被当成两端对齐拉开的词距，写成一个空格，第 3 条的编号与
 * 标题挤在一起，别的条都隔着制表符。两段紧挨着（相隔不过一成字号）、合起来是编号、后一段只是标点的，并成一段，
 * 用前一段的字体
 */
function joinStyledLabel(l: Line): void {
  if (l.spans.length < 3) return;
  const [a, b] = l.spans;
  if (a.img || b.img || a.fill || b.fill) return;
  const ta = a.text.trim(), tb = b.text.trim();
  if (!ta || !tb || tb.length > 2 || /\p{L}|\d/u.test(tb) || BULLET.test(ta) || CLAUSE_LABEL.test(ta)) return;
  if (Math.abs(b.x0 - a.x1) > 0.1 * a.size || Math.abs(b.baseline - a.baseline) > 0.1 * a.size) return;
  const label = ta + tb;
  if (!BULLET.test(label) && !CLAUSE_LABEL.test(label)) return;
  const sum = (f: (x: Span) => number | undefined) => (f(a) !== undefined && f(b) !== undefined ? f(a)! + f(b)! : undefined);
  l.spans.splice(0, 2, { ...a, text: label, x1: b.x1, natural: sum((x) => x.natural), wordW: sum((x) => x.wordW) });
}
const BULLET = /^(\[ ?\d(?: ?\d){0,3} ?\]|\[ ?(?:請 ?求 ?項|図) ?\d(?: ?\d){0,2} ?\]|[•·▪■□◆◇○●◦‣⁃∙➢➤►▸☐☑☒\-–—*]|\(?\d{1,3}[.)、]|\(?[a-zA-Z][.)]|\([ivxIVX]+\)|[ivxIVX]+[.)]|[一二三四五六七八九十]+[、.．])$/;
const CJK = /[⺀-鿿豈-﫿＀-￯　-〿]/;

/**
 * 两端对齐的文字，大部分行的边界落在同一个坐标上（栏/版心的边）；个别行（长网址、悬挂标点）会越界。
 * 取出现最多的坐标作为边界；找不到明显的众数时退回最大/最小值。
 */
function edgeOf(values: number[], side: "max" | "min"): number {
  if (!values.length) return 0;
  const counts = new Map<number, number>();
  for (const v of values) { const k = Math.round(v * 2) / 2; counts.set(k, (counts.get(k) ?? 0) + 1); }
  // 允许 ±0.5pt 的抖动
  const score = (k: number) => (counts.get(k) ?? 0) + (counts.get(k - 0.5) ?? 0) + (counts.get(k + 0.5) ?? 0);
  const need = Math.max(3, Math.ceil(values.length * 0.15));
  const cands = [...counts.keys()].filter((k) => score(k) >= need);
  if (!cands.length) return side === "max" ? Math.max(...values) : Math.min(...values);
  return side === "max" ? Math.max(...cands) : Math.min(...cands);
}

function median(xs: number[]): number {
  if (!xs.length) return 0;
  const s = [...xs].sort((a, b) => a - b);
  return s[Math.floor(s.length / 2)];
}

function finishLine(spans: Span[]): Line {
  spans.sort((a, b) => a.x0 - b.x0);
  const bySize = new Map<number, number>();
  for (const s of spans) bySize.set(s.size, (bySize.get(s.size) ?? 0) + s.text.trim().length);
  const size = [...bySize.entries()].sort((a, b) => b[1] - a[1] || b[0] - a[0])[0][0];
  const main = spans.filter((s) => Math.abs(s.size - size) < 0.6);
  const baseline = median(main.map((s) => s.baseline));
  return {
    spans,
    x0: Math.min(...spans.map((s) => s.x0)),
    x1: Math.max(...spans.map((s) => s.x1)),
    top: Math.min(...main.map((s) => s.top)),
    bottom: Math.max(...main.map((s) => s.bottom)),
    baseline,
    size,
  };
}

export function buildLines(spans: Span[]): Line[] {
  const sorted = [...spans].sort((a, b) => a.baseline - b.baseline || a.x0 - b.x0);
  const groups: Array<{ spans: Span[]; top: number; bottom: number; baseline: number }> = [];
  for (const s of sorted) {
    let best: (typeof groups)[number] | null = null;
    let bestD = Infinity;
    for (let i = groups.length - 1; i >= 0 && i >= groups.length - 12; i--) {
      const g = groups[i];
      const overlap = Math.min(g.bottom, s.bottom) - Math.max(g.top, s.top);
      const minH = Math.min(g.bottom - g.top, s.bottom - s.top);
      if (overlap < 0.45 * minH) continue;
      // 同字号的文字必须共享基线（行距小于字框高度时，仅看重叠会误并到上一行）；小字号的上下标允许偏移
      const gSize = Math.max(...g.spans.map((x) => x.size));
      const d0 = Math.abs(g.baseline - s.baseline);
      if (Math.abs(gSize - s.size) < 0.6 ? d0 > 0.2 * s.size : d0 > 0.5 * Math.max(gSize, s.size)) continue;
      // 重音符号（ȳ 的横线）与它下面的字母横向重叠，但属于同一行：不算冲突，成行后并成组合字符
      const accentLike = (x: Span) => ACCENT_ONLY.test(x.text) && !x.img;
      // 单独一个标点的片段与别的字横向重叠不算冲突：扫描件 OCR 的标点字框偏大，"（" 压在后面的 "S" 上、"：" 压在
      // 下一个词 "frame" 的开头上。算作冲突的话同一行被拆成两行，在 Word 里只能一上一下，后面的内容整块下移。
      // 同一个标点叠在自己的副本上（重复绘制的文字层）仍算冲突
      const lonePunct = (x: Span) => !x.img && LONE_PUNCT.test(x.text.trim());
      const punctOverlap = (o: Span) => (lonePunct(o) || lonePunct(s)) && o.text.trim() !== s.text.trim();
      // 识别文字层的字框偏大：后一个片段的开头压在前一个片段的末尾（"護が可肯" 的"肯"与后面的"巨"重叠 3pt），后一个片段
      // 伸出前一个的右端、重叠不到它自身宽度的一半、字号相同：是同一行接着写，不是叠印。算作冲突的话这一行从"巨"起另成一行，
      // 在流式排版里另起一段（2026-11-27 WO2017038541A1 首页 (84)）
      const tailOverlap = (o: Span) => {
        const ov = Math.min(o.x1, s.x1) - Math.max(o.x0, s.x0);
        return Math.abs(o.size - s.size) < 0.6 && s.x0 >= o.x0 + 0.6 * (o.x1 - o.x0) && s.x1 > o.x1 + 0.3 * (s.x1 - s.x0) && ov <= 0.45 * (s.x1 - s.x0);
      };
      const clash = g.spans.some((o) => Math.min(o.x1, s.x1) - Math.max(o.x0, s.x0) > 0.3 * Math.min(o.x1 - o.x0, s.x1 - s.x0) && !punctOverlap(o) && !tailOverlap(o) && !(accentLike(o) !== accentLike(s) && Math.abs(o.baseline - s.baseline) <= 0.45 * Math.max(o.size, s.size)));
      if (clash) continue;
      // 上下标优先并入左右紧挨着它的那一行：另一栏恰好同基线的行不能把它抢走（左栏的 M_θ* 并进右栏那一行）
      const small = s.size < 0.85 * gSize;
      const adjacent = !small || g.spans.some((o) => Math.max(o.x0 - s.x1, s.x0 - o.x1) < 1.5 * gSize);
      // 不挨着、基线也不同的小字不是这一行的上下标：扫描件首页的大号公开号（14 pt）纵跨左边上下两行小字
      // （"(43) 国際公開日" / "2017 年 3 月 9 日"），按上下标并进来会把这两行搅成一行
      if (small && !adjacent && d0 > 0.2 * s.size) continue;
      const d = Math.abs(g.baseline - s.baseline) + (adjacent ? 0 : 0.6 * gSize);
      if (d < bestD) { bestD = d; best = g; }
    }
    if (best) {
      const prevMax = Math.max(...best.spans.map((x) => x.size));
      best.spans.push(s);
      // 以较大字号的片段为准更新行的垂直范围与基线（上下标不扩大行，也不决定基线）
      if (s.size > prevMax + 0.5) {
        best.top = s.top;
        best.bottom = s.bottom;
        best.baseline = s.baseline;
      } else if (s.size >= prevMax - 0.5) {
        best.top = Math.min(best.top, s.top);
        best.bottom = Math.max(best.bottom, s.bottom);
      }
    } else groups.push({ spans: [s], top: s.top, bottom: s.bottom, baseline: s.baseline });
  }
  for (const g of groups) g.spans = foldAccents(g.spans);
  attachMarks(groups);
  return groups.map((g) => finishLine(g.spans)).sort((a, b) => a.baseline - b.baseline || a.x0 - b.x0);
}

// 单独一个标点符号（Unicode 标点类，不含重音、数学符号）
const LONE_PUNCT = /^\p{P}$/u;
// 重音符号：独立的修饰字符，或组合用重音（BLEX 等大型定界符字体里的 ̂ ̃，U+0300–U+036F）
const ACCENT_ONLY = /^[ˆ^˜~¯˙¨´`ˇ→⃗\u0300-\u036f\s]+$/;
/** 根号（BLEX 的 √，字号与正文相同、垂直位置略高）：与重音一样要并回它所在的正文行 */
const RADICAL = /^[√∛∜]$/;

/** 同一行里叠在字母上方的重音符号（单独的文字项）并入它下面的字母：ȳ、F̂ */
function foldAccents(spans: Span[]): Span[] {
  if (spans.length < 2) return spans;
  const accents = spans.filter((x) => ACCENT_ONLY.test(x.text) && !x.img && x.text.trim());
  if (!accents.length || accents.length === spans.length) return spans;
  const out = [...spans];
  for (const ac of accents) {
    const cx = (ac.x0 + ac.x1) / 2;
    const k = out.findIndex((o) => o !== ac && !ACCENT_ONLY.test(o.text) && !o.img && o.text.trim() && o.x0 - 0.5 <= cx && o.x1 + 0.5 >= cx);
    const first = ac.text.trim()[0];
    const ch = /[\u0300-\u036f]/.test(first) ? first : COMBINING[first];
    if (k < 0 || !ch) continue;
    const o = out[k], n = o.text.length;
    const idx = Math.min(n - 1, Math.max(0, Math.floor(((cx - o.x0) / Math.max(0.1, o.x1 - o.x0)) * n)));
    out[k] = { ...o, text: o.text.slice(0, idx + 1) + ch + o.text.slice(idx + 1) };
    out.splice(out.indexOf(ac), 1);
  }
  return out;
}

/** 重音符号 → 组合字符（F + ˆ → F̂） */
const COMBINING: Record<string, string> = { "ˆ": "\u0302", "^": "\u0302", "˜": "\u0303", "~": "\u0303", "¯": "\u0304", "˙": "\u0307", "¨": "\u0308", "´": "\u0301", "`": "\u0300", "ˇ": "\u030C", "→": "\u20D7", "⃗": "\u20D7" };

/**
 * 行内公式的上下标、重音符号与正文字母上下叠放（W 的上标 Q 与下标 e 在同一横坐标），
 * 成行时会因"横向重叠"被分到单独的一行，转换后变成正文上方多出的一行碎片、行距被撑大。
 * 这里把这类"碎片行"并回它所属的正文行：重音变成组合字符，上下标作为上标 / 下标片段。
 */
function attachMarks(groups: Array<{ spans: Span[]; top: number; bottom: number; baseline: number }>) {
  const sizeOf = (g: { spans: Span[] }) => Math.max(...g.spans.map((x) => x.size));
  const isAccent = (t: string) => ACCENT_ONLY.test(t);
  const isRadical = (t: string) => RADICAL.test(t.trim());
  for (let i = groups.length - 1; i >= 0; i--) {
    const g = groups[i];
    const text = g.spans.map((x) => x.text).join("").trim();
    if (!text || text.replace(/\s/g, "").length > 30) continue;
    // 重音符号的字号与正文相同，不参与判断
    const plain = g.spans.filter((x) => !isAccent(x.text));
    const gs = plain.length ? Math.max(...plain.map((x) => x.size)) : sizeOf(g);
    // 找竖直方向紧挨着、字号更大、横向覆盖它的正文行
    let host: (typeof groups)[number] | null = null, best = Infinity;
    for (const h of groups) {
      if (h === g) continue;
      const hs = sizeOf(h);
      const allAccent = g.spans.every((x) => isAccent(x.text) || isRadical(x.text));
      if (!allAccent && gs > 0.85 * hs) continue;
      const hx0 = Math.min(...h.spans.map((x) => x.x0)), hx1 = Math.max(...h.spans.map((x) => x.x1));
      const gx0 = Math.min(...g.spans.map((x) => x.x0)), gx1 = Math.max(...g.spans.map((x) => x.x1));
      // 行末的上标（i 的 th）可能略超出正文行
      if (gx0 < hx0 - 2 || gx1 > hx1 + 2.5 * hs) continue;
      let d = Math.abs(h.baseline - g.baseline);
      // 根号的基线比所在行高，可能离上一行更近：与该行的文字横向重叠（压在字上）、而另一行紧接着就是被开方的式子时，
      // 属于后者（"squared error √‖x − x̂‖²" 的根号被并进上一行，上一行中间出现大段空白、根号与式子分离）
      let radicand = false;
      if (allAccent && g.spans.some((x) => isRadical(x.text))) {
        const clash = g.spans.some((x) => h.spans.some((o) => Math.min(o.x1, x.x1) - Math.max(o.x0, x.x0) > 0.3 * Math.min(o.x1 - o.x0, x.x1 - x.x0)));
        radicand = g.spans.some((x) => isRadical(x.text) && h.spans.some((o) => o.x0 >= x.x1 - 1.5 && o.x0 <= x.x1 + 2 && o.bottom > x.bottom));
        if (clash && !radicand) d += hs;
      }
      if (d > (radicand ? 1.0 : 0.75) * hs) continue;
      if (d < best) { best = d; host = h; }
    }
    if (!host) continue;
    for (const sp of g.spans) {
      if (isAccent(sp.text)) {
        const first0 = sp.text.trim()[0];
        const ch = /[\u0300-\u036f]/.test(first0) ? first0 : COMBINING[first0];
        const cx = (sp.x0 + sp.x1) / 2;
        const k = host.spans.findIndex((o) => o.x0 - 0.5 <= cx && o.x1 + 0.5 >= cx && o.text.trim());
        if (ch && k >= 0) {
          const o = host.spans[k];
          const n = o.text.length;
          const idx = Math.min(n - 1, Math.max(0, Math.floor(((cx - o.x0) / Math.max(0.1, o.x1 - o.x0)) * n)));
          host.spans[k] = { ...o, text: o.text.slice(0, idx + 1) + ch + o.text.slice(idx + 1) };
          continue;
        }
      }
      host.spans.push(sp);
    }
    groups.splice(i, 1);
  }
}

// ---------------------------------------------------------------------------
// 表格检测
// ---------------------------------------------------------------------------

interface HSeg { y: number; x0: number; x1: number; w: number; color: string; src: Seg[] }
interface VSeg { x: number; y0: number; y1: number; w: number; color: string; src: Seg[] }

interface TableDraft {
  x0: number; x1: number; y0: number; y1: number;
  xs: number[]; ys: number[];
  hs: HSeg[]; vs: VSeg[];
  spans: Span[];
  /** 没有框线、由清单改写的表（释义表、“标签：值”清单）：左右界是文字的边界加上单元格边距 */
  borderless?: boolean;
}

function cluster(values: number[], tol: number): number[] {
  const s = [...values].sort((a, b) => a - b);
  const out: number[][] = [];
  for (const v of s) {
    const last = out[out.length - 1];
    if (last && v - last[last.length - 1] <= tol) last.push(v);
    else out.push([v]);
  }
  return out.map((g) => g.reduce((a, b) => a + b, 0) / g.length);
}

function mergeH(segs: Seg[]): HSeg[] {
  const hs = segs.filter((s) => s.horizontal && s.x1 - s.x0 >= 2).map((s) => ({ y: (s.y0 + s.y1) / 2, x0: s.x0, x1: s.x1, w: s.width, color: s.color, src: [s] }));
  hs.sort((a, b) => a.y - b.y || a.x0 - b.x0);
  const out: HSeg[] = [];
  for (const h of hs) {
    const m = out.find((o) => Math.abs(o.y - h.y) <= 1 && h.x0 <= o.x1 + 1.5 && h.x1 >= o.x0 - 1.5);
    if (m) { m.x0 = Math.min(m.x0, h.x0); m.x1 = Math.max(m.x1, h.x1); m.src.push(...h.src); m.w = Math.max(m.w, h.w); }
    else out.push(h);
  }
  return out;
}

function mergeV(segs: Seg[]): VSeg[] {
  const vs = segs.filter((s) => !s.horizontal && s.y1 - s.y0 >= 2).map((s) => ({ x: (s.x0 + s.x1) / 2, y0: s.y0, y1: s.y1, w: s.width, color: s.color, src: [s] }));
  vs.sort((a, b) => a.x - b.x || a.y0 - b.y0);
  const out: VSeg[] = [];
  for (const v of vs) {
    const m = out.find((o) => Math.abs(o.x - v.x) <= 1 && v.y0 <= o.y1 + 1.5 && v.y1 >= o.y0 - 1.5);
    if (m) { m.y0 = Math.min(m.y0, v.y0); m.y1 = Math.max(m.y1, v.y1); m.src.push(...v.src); m.w = Math.max(m.w, v.w); }
    else out.push(v);
  }
  return out;
}

/**
 * 曲线图 / 柱状图的网格线也是横竖线构成的网格，但不是表格：网格内有曲线、斜线（折线）或多块彩色填充，
 * 而几乎没有文字（刻度标签在网格外）。这类区域留给矢量图识别，整体渲染成图片。
 */
function isChartGrid(page: PageModel, x0: number, y0: number, x1: number, y1: number, cells: number): boolean {
  const inside = (b: { x0: number; y0: number; x1: number; y1: number }) => b.x0 >= x0 - 4 && b.x1 <= x1 + 4 && b.y0 >= y0 - 4 && b.y1 <= y1 + 4;
  // 折线 / 曲线：大部分落在网格内即可（线宽、超出坐标轴的少许部分不影响）
  const mostlyIn = (p: { x0: number; y0: number; x1: number; y1: number }) => {
    const w = Math.max(0, Math.min(p.x1, x1) - Math.max(p.x0, x0)), h = Math.max(0, Math.min(p.y1, y1) - Math.max(p.y0, y0));
    return w >= 0.8 * (p.x1 - p.x0) && h >= 0.8 * (p.y1 - p.y0);
  };
  const curves = page.paths.filter((p) => (p.curved || p.diagonal) && (inside(p) || mostlyIn(p)) && Math.max(p.x1 - p.x0, p.y1 - p.y0) > 0.15 * Math.min(x1 - x0, y1 - y0)).length;
  const gray = (c: string) => { const n = parseInt(c, 16); const r = n >> 16, g = (n >> 8) & 255, b = n & 255; return Math.max(r, g, b) - Math.min(r, g, b) < 24; };
  const colored = page.fills.filter((f) => inside(f) && /^[0-9a-f]{6}$/i.test(f.color) && !gray(f.color)).length;
  if (!curves && colored < 3) return false;
  const textChars = page.spans.filter((sp) => { const cx = (sp.x0 + sp.x1) / 2, cy = (sp.top + sp.bottom) / 2; return cx > x0 && cx < x1 && cy > y0 && cy < y1; })
    .reduce((n, sp) => n + sp.text.replace(/\s/g, "").length, 0);
  return textChars <= Math.max(6, cells * 2);
}

function detectTables(page: PageModel): { tables: TableDraft[]; used: Set<Seg> } {
  const hs = mergeH(page.segs);
  const vs = mergeV(page.segs);
  const n = hs.length + vs.length;
  const parent = Array.from({ length: n }, (_, i) => i);
  const find = (i: number): number => (parent[i] === i ? i : (parent[i] = find(parent[i])));
  for (let i = 0; i < hs.length; i++) {
    for (let j = 0; j < vs.length; j++) {
      const h = hs[i], v = vs[j];
      if (v.x >= h.x0 - 2.5 && v.x <= h.x1 + 2.5 && h.y >= v.y0 - 2.5 && h.y <= v.y1 + 2.5) parent[find(i)] = find(hs.length + j);
    }
  }
  const comps = new Map<number, { hs: HSeg[]; vs: VSeg[] }>();
  hs.forEach((h, i) => { const r = find(i); if (!comps.has(r)) comps.set(r, { hs: [], vs: [] }); comps.get(r)!.hs.push(h); });
  vs.forEach((v, j) => { const r = find(hs.length + j); if (!comps.has(r)) comps.set(r, { hs: [], vs: [] }); comps.get(r)!.vs.push(v); });

  const tables: TableDraft[] = [];
  const used = new Set<Seg>();
  for (const c of comps.values()) {
    if (c.hs.length < 2 || c.vs.length < 2) continue;
    const xs = cluster(c.vs.map((v) => v.x), 2);
    const ys = cluster(c.hs.map((h) => h.y), 2);
    if (xs.length < 2 || ys.length < 2) continue;
    const x0 = xs[0], x1 = xs[xs.length - 1], y0 = ys[0], y1 = ys[ys.length - 1];
    if (x1 - x0 < 20 || y1 - y0 < 8) continue;
    if (isChartGrid(page, x0, y0, x1, y1, (xs.length - 1) * (ys.length - 1))) continue;
    const t: TableDraft = { x0, x1, y0, y1, xs, ys, hs: c.hs, vs: c.vs, spans: [] };
    tables.push(t);
    for (const h of c.hs) h.src.forEach((s) => used.add(s));
    for (const v of c.vs) v.src.forEach((s) => used.add(s));
  }
  // 文字归属：中心点落在表格内
  for (const s of page.spans) {
    const cx = (s.x0 + s.x1) / 2, cy = (s.top + s.bottom) / 2;
    const t = tables.find((t) => cx > t.x0 && cx < t.x1 && cy > t.y0 && cy < t.y1);
    if (t) t.spans.push(s);
  }
  return { tables, used };
}

/**
 * 三线表（只有横线、没有竖线，学术论文常见）：同宽的横线 ≥2 条夹住的区域，
 * 列由纵向空白分隔，行以"第一列有文字"开始（没有第一列文字的行是上一行单元格的续行）。
 * 只有真实画出的横线成为边框，其余边框为空（用 color = "none" 的虚拟线段表示）。
 */
function detectRuledTables(page: PageModel, used: Set<Seg>, taken: Set<Span>): TableDraft[] {
  const hs = mergeH(page.segs.filter((s) => !used.has(s))).filter((h) => h.x1 - h.x0 >= 60).sort((a, b) => a.y - b.y);
  const groups: HSeg[][] = [];
  for (const h of hs) {
    const g = groups.find((g) => Math.abs(g[0].x0 - h.x0) <= 3 && Math.abs(g[0].x1 - h.x1) <= 3);
    if (g) g.push(h);
    else groups.push([h]);
  }
  // 同一栏里上下相邻的两张三线表，横线的左右端点几乎相同，会被并成一组；
  // 两条横线之间若夹着成行的正文或表题（"Table 2 …"），说明这是两张表的分界，从这里切开
  const split: HSeg[][] = [];
  for (const g of groups) {
    let cur: HSeg[] = [g[0]];
    for (let k = 1; k < g.length; k++) {
      const a = g[k - 1], b = g[k];
      const gx0 = Math.min(a.x0, b.x0), gx1 = Math.max(a.x1, b.x1);
      const between = page.spans.filter((sp) => !taken.has(sp) && sp.text.trim() && (sp.top + sp.bottom) / 2 > a.y && (sp.top + sp.bottom) / 2 < b.y && sp.x1 > gx0 - 2 && sp.x0 < gx1 + 2);
      const boundary = buildLines(between).some((l) => {
        const t = l.spans.map((sp) => sp.text).join(" ").trim();
        if (/^(table|tab\.)\s*[\dIVXLC]+\b|^表\s*\d/i.test(t)) return true;
        let maxGap = 0;
        for (let i = 1; i < l.spans.length; i++) maxGap = Math.max(maxGap, l.spans[i].x0 - l.spans[i - 1].x1);
        return l.x1 - l.x0 > 0.6 * (gx1 - gx0) && maxGap < Math.max(4, 0.6 * l.size) && l.spans.length >= 6;
      });
      if (boundary) { split.push(cur); cur = [b]; } else cur.push(b);
    }
    split.push(cur);
  }
  const out: TableDraft[] = [];
  for (const g of split) {
    if (g.length < 2) continue;
    const x0 = Math.min(...g.map((h) => h.x0)), x1 = Math.max(...g.map((h) => h.x1));
    const y0 = g[0].y, y1 = g[g.length - 1].y;
    if (y1 - y0 > 0.5 * page.height || y1 - y0 < 10) continue;
    const spans = page.spans.filter((s) => {
      const cx = (s.x0 + s.x1) / 2, cy = (s.top + s.bottom) / 2;
      return !taken.has(s) && cx > x0 - 2 && cx < x1 + 2 && cy > y0 && cy < y1;
    });
    if (spans.length < 4) continue;
    // 列：文字在横向上的投影之间的空白
    const iv = spans.map((s) => [s.x0, s.x1]).sort((a, b) => a[0] - b[0]);
    const merged: number[][] = [];
    for (const [a, b] of iv) {
      const last = merged[merged.length - 1];
      if (last && a <= last[1] + 4) last[1] = Math.max(last[1], b);
      else merged.push([a, b]);
    }
    if (merged.length < 2 || merged.length > 12) continue;
    const xs = [x0, ...merged.slice(1).map((m, i) => (merged[i][1] + m[0]) / 2), x1];
    const colOf = (sp: Span) => { const c = (sp.x0 + sp.x1) / 2; let k = 0; while (k < xs.length - 2 && c >= xs[k + 1]) k++; return k; };
    // 行
    const lines = buildLines(spans);
    const rows: Line[][] = [];
    // 第一列没有字的行一般是上一行某一格的续行；但上一行那一格是数字、这一行是文字时，是新的一行（股权表“Subtotal
    // 9,101,036”下面居中的分组表头“No. of Series A Preferred Shares”，2026-12-01 认购协议附表 I-C：并进去以后小计的
    // 数量与下一组的表头挤在一格）。数字下面的“(3.2)”这类标准误仍是续行
    const NUMERIC = /^[(（]?[-–+]?[\d.,%‰$€£¥]+[)）]?$/;
    const cellText = (row: Line[], c: number) => row.flatMap((l) => l.spans.filter((sp) => colOf(sp) === c)).map((sp) => sp.text.trim()).join(" ").trim();
    const newRowUnderNumber = (row: Line[], l: Line) => {
      const cols = [...new Set(l.spans.map(colOf))];
      const text = l.spans.map((sp) => sp.text).join(" ").trim();
      return /[A-Za-z\u4e00-\u9fff]{2,}/.test(text) && !NUMERIC.test(text) &&
        cols.some((c) => NUMERIC.test(cellText(row, c).split(/\s+/).pop() ?? ""));
    };
    for (const l of lines) {
      if (!rows.length || l.spans.some((sp) => colOf(sp) === 0) || newRowUnderNumber(rows[rows.length - 1], l)) rows.push([l]);
      else rows[rows.length - 1].push(l);
    }
    if (rows.length < 2) continue;
    const filled = rows.filter((r) => new Set(r.flatMap((l) => l.spans.map(colOf))).size >= 2).length;
    if (filled < 2) continue;
    const ys = [y0];
    const hsDraft: HSeg[] = [...g];
    for (let i = 1; i < rows.length; i++) {
      const aBottom = Math.max(...rows[i - 1].map((l) => l.bottom)), bTop = Math.min(...rows[i].map((l) => l.top));
      const rule = g.find((h) => h.y >= aBottom - 2 && h.y <= bTop + 2);
      const y = rule ? rule.y : (aBottom + bTop) / 2;
      ys.push(y);
      if (!rule) hsDraft.push({ y, x0, x1, w: 0, color: "none", src: [] });
    }
    ys.push(y1);
    // 中间若还有未落在行边界上的横线（例如表头下的横线恰在行内），忽略即可
    const vs: VSeg[] = xs.map((x) => ({ x, y0, y1, w: 0, color: "none", src: [] }));
    out.push({ x0, x1, y0, y1, xs, ys, hs: hsDraft, vs, spans });
    for (const h of g) h.src.forEach((sg) => used.add(sg));
    for (const sp of spans) taken.add(sp);
  }
  return out;
}

interface ScanPlan {
  /** 线框铺满页面、文字大半在框里的表单页：格线留作垫底图片，文字按原位置放进文本框 */
  form: boolean;
  /** 从位图层裁下来、要保留的块（含每页都一样、写进页眉页脚的块） */
  images: ImageBox[];
  /** 没保留的页眉页脚块 */
  furniture: number;
  /** 每页都不同的窄条：印成图的页码，换成这一页的页码文字（由页眉页脚的处理写成页码域） */
  pageNumber?: { box: Box; text: string };
  /** images 里每页都一样、留给页眉页脚的块 */
  header: Set<ImageBox>;
  /**
   * images 里页顶窄条（公开号、条码）的块：只有一两页有、不是每页重复的页眉，留在这一页的正文里（落在页眉区域里也一样：
   * 页眉按多数页取一套，写进去时这一页多半用不上，2026-12-04）。这一页从新的一页开始：可编辑排版不保留原文的分页，上一页
   * 排满（没有提前换页）时这一页的内容接着排，页顶的窄条就跑到了上一页正文的末尾（WO2017038541A1 节选第 2 页的
   * "WO 2017/038541 A1"和条码排在了第 1 页的底部，2026-11-27）
   */
  topStrip?: Set<ImageBox>;
}

/**
 * 可编辑排版下，哪些扫描页把位图层拆开处理（见 scanLayer.ts）：整页的黑白位图上面画着文字的页。
 * 没有文字的页（附图）不在其中，仍按整页图片保留。
 *   - 表单页（一个线框占了大半页、文字大半在框里：国际检索报告）：框线和字合起来才看得懂，重排文字会把字从格子里挪走。
 *     能渲染时整页成图；不能渲染时不动（整页位图垫在文字下面）。
 *   - 其余的页：整页位图不要，裁下来的块当图片。每页顶上、底下重复出现的块（印成图的公开号、页码）是页眉页脚，不进正文。
 */
function planScanPages(pages: PageModel[]): Map<PageModel, ScanPlan> {
  const plans = new Map<PageModel, ScanPlan>();
  // 文字层与图里的字各是各的页（scan.separateText）不在其中：它是没读出来的扫描页，正文在图里（见 scanLayer.splitScan）
  const cand = pages.filter((pg) => pg.scan && !pg.scan.separateText && pg.images.includes(pg.scan.image) && pg.spans.some((sp) => sp.text.trim() && !sp.img));
  // 页眉页脚位置上的块：整块在第一行文字之上（且在页面顶部 10% 内），或在最后一行文字之下（且在底部 8% 内）
  const strips = new Map<PageModel, Set<ScanPiece>>();
  for (const pg of cand) {
    const real = pg.spans.filter((sp) => sp.text.trim());
    const top = Math.min(...real.map((sp) => sp.top)), bottom = Math.max(...real.map((sp) => sp.bottom));
    const set = new Set(pg.scan!.pieces.filter((p) => p.y1 <= Math.min(0.1 * pg.height, top - 1) || p.y0 >= Math.max(0.92 * pg.height, bottom + 1)));
    if (set.size) strips.set(pg, set);
  }
  // 三页以上都有：是每页重复的页眉页脚。只有一两页有的（首页顶上的徽标）留在正文里。
  // 按位置分组：每页一模一样的（公开号、申请号）保留，写进 Word 页眉页脚；每页都不一样的窄条是页码
  const keep = new Set<ScanPiece>();
  const numbers = new Map<ScanPiece, string>();
  // 在三页以上同一位置出现的块（重复的页眉页脚，内容相同或是页码）。不在其中的（只有一两页有：扉页续页顶上的
  // "WO 2017/038541 A1"和条码）不是页眉页脚，留在这一页（2026-12-04 会话 631b913a，WO2017038541A1 100 页版：说明书每页
  // 都有页眉，第 2 页这一条被当成没保留的页眉块删掉，译文第 2 页没有页眉）
  const recurring = new Set<ScanPiece>();
  if (strips.size >= 3) {
    const groups = new Map<string, Array<{ pg: PageModel; p: ScanPiece }>>();
    for (const [pg, set] of strips) for (const p of set) {
      const key = `${(p.y0 + p.y1) / 2 < pg.height / 2 ? "t" : "b"}${Math.round((p.x0 + p.x1) / 2 / 20)}`;
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key)!.push({ pg, p });
    }
    for (const list of groups.values()) {
      if (list.length < 3) continue;
      for (const { p } of list) recurring.add(p);
      const counts = new Map<string, number>();
      const sig = (p: ScanPiece) => p.png.toString("base64");
      for (const { p } of list) counts.set(sig(p), (counts.get(sig(p)) ?? 0) + 1);
      const [topSig, topCount] = [...counts.entries()].sort((a, b) => b[1] - a[1])[0];
      if (topCount >= Math.max(3, 0.6 * list.length)) {
        for (const { p } of list) if (sig(p) === topSig) keep.add(p);
        continue;
      }
      if (counts.size === list.length) for (const [p, text] of pageNumberTexts(list)) numbers.set(p, text);
    }
  }
  for (const pg of cand) {
    const sc = pg.scan!;
    const real = pg.spans.filter((sp) => sp.text.trim());
    const chars = (list: Span[]) => list.reduce((n, sp) => n + sp.text.replace(/\s/g, "").length, 0);
    const within = (p: Box) => real.filter((sp) => { const cx = (sp.x0 + sp.x1) / 2, cy = (sp.top + sp.bottom) / 2; return cx >= p.x0 && cx <= p.x1 && cy >= p.y0 && cy <= p.y1; });
    const form = sc.pieces.some((p) => p.kind === "graphic" && p.x1 - p.x0 >= 0.6 * pg.width && p.y1 - p.y0 >= 0.45 * pg.height && chars(within(p)) >= 0.5 * chars(real));
    if (form) {
      plans.set(pg, { form: true, images: [], furniture: 0, header: new Set() });
      continue;
    }
    const drop = strips.size >= 3 ? new Set([...(strips.get(pg) ?? [])].filter((p) => recurring.has(p))) : undefined;
    const header = new Set<ImageBox>(), top = new Set<ImageBox>();
    const images: ImageBox[] = sc.pieces.filter((p) => !drop?.has(p) || keep.has(p)).map((p) => {
      const im: ImageBox = { x0: p.x0, y0: p.y0, x1: p.x1, y1: p.y1, png: p.png, pxW: p.pxW, pxH: p.pxH, scan: p.kind, ...(p.line ? { line: p.line } : {}) };
      if (keep.has(p)) header.add(im);
      // 页顶的窄条留在了这一页（不足三页有，不进页眉）
      else if (!drop?.has(p) && strips.get(pg)?.has(p) && (p.y0 + p.y1) / 2 < pg.height / 2) top.add(im);
      return im;
    });
    const num = [...(drop ?? [])].find((p) => numbers.has(p));
    plans.set(pg, {
      form: false, images, header, furniture: [...(drop ?? [])].filter((p) => !keep.has(p) && !numbers.has(p)).length,
      ...(num ? { pageNumber: { box: { x0: num.x0, y0: num.y0, x1: num.x1, y1: num.y1 }, text: numbers.get(num)! } } : {}),
      ...(top.size ? { topStrip: top } : {}),
    });
  }
  return plans;
}

/**
 * 每页都不同的一组窄条是不是页码、各是几：页码逐页加一，图里的数字个数（连通块数）只在 9→10、99→100 处变。
 * 由位数变化的位置推出起始页码，所有页的位数都对得上才算；推不出来（不是页码、或页码不连续）返回空
 */
function pageNumberTexts(list: Array<{ pg: PageModel; p: ScanPiece }>): Map<ScanPiece, string> {
  const out = new Map<ScanPiece, string>();
  const sorted = [...list].sort((a, b) => a.pg.index - b.pg.index);
  if (sorted.some(({ p, pg }) => p.x1 - p.x0 > 0.12 * pg.width || p.glyphs < 1 || p.glyphs > 4)) return out;
  // 位数：连通块数；两个数字粘在一起时只算一块，再按宽度核对（一位数的宽度取单块中较窄的一半的中位数）
  const widths = sorted.filter(({ p }) => p.glyphs === 1).map(({ p }) => p.x1 - p.x0).sort((a, b) => a - b);
  const one = widths.length ? widths[Math.floor((widths.length - 1) / 4)] : 0;
  const digits = sorted.map(({ p }) => Math.max(p.glyphs, one ? (p.x1 - p.x0 > 2.4 * one ? 3 : p.x1 - p.x0 > 1.45 * one ? 2 : 1) : 1));
  // 候选起点：第一页的页码 n0，使得每一页 n0 + (页序差) 的位数与图里的数字个数一致
  for (let n0 = 0; n0 <= 9999; n0++) {
    const ok = sorted.every(({ pg }, k) => String(n0 + pg.index - sorted[0].pg.index).length === digits[k]);
    if (!ok) continue;
    // 起点不唯一（全是一位数、没有位数变化）时推不出来
    const next = sorted.every(({ pg }, k) => String(n0 + 1 + pg.index - sorted[0].pg.index).length === digits[k]);
    if (next) return out;
    sorted.forEach(({ pg, p }) => out.set(p, String(n0 + pg.index - sorted[0].pg.index)));
    return out;
  }
  return out;
}

/**
 * 整页大小的图片（扫描件的每一页、整页的底图）：一张或几张拼在一起（扫描仪常把一页切成几条）覆盖页面宽、高的 85% 以上。
 * 它们是页面背景，按页面坐标绝对定位、不进入文字流。当成独占一段的行内图片时，图比版心高：
 * 逐页保留模式下页首的分页锚点段落之后放不下，整图被挤到下一页（4 页的扫描信变成 8 页、空白页与图片页交替）；
 * 可编辑排版下图片从上边距处开始排，下半截被页面裁掉
 */
function pageBackgrounds(pg: PageModel): ImageBox[] {
  const W = pg.width, H = pg.height;
  const clip = (im: ImageBox) => ({ x0: Math.max(0, im.x0), y0: Math.max(0, im.y0), x1: Math.min(W, im.x1), y1: Math.min(H, im.y1) });
  const ims = pg.images.filter((im) => { const c = clip(im); return !im.render && (c.x1 - c.x0) * (c.y1 - c.y0) > 0.02 * W * H; });
  if (!ims.length) return [];
  const cs = ims.map(clip);
  const u = { x0: Math.min(...cs.map((c) => c.x0)), y0: Math.min(...cs.map((c) => c.y0)), x1: Math.max(...cs.map((c) => c.x1)), y1: Math.max(...cs.map((c) => c.y1)) };
  const covered = cs.reduce((a, c) => a + (c.x1 - c.x0) * (c.y1 - c.y0), 0);
  return u.x1 - u.x0 >= 0.85 * W && u.y1 - u.y0 >= 0.85 * H && covered >= 0.7 * W * H ? ims : [];
}

/**
 * 夹在文字行中的小图标（作者名后的 ORCID 图标、行内的小符号图片）：改成该行里的行内图片。
 * 否则它们被当成独立的图片，各占一段，把下面的行整体推下去，图标本身也和名字脱开
 */
function inlineIcons(pg: PageModel): number {
  const keep: ImageBox[] = [];
  for (const im of pg.images) {
    const h = im.y1 - im.y0, w = im.x1 - im.x0;
    const row = pg.spans.filter((sp) => sp.text.trim() && !sp.img && Math.abs(sp.baseline - im.y1) <= 0.35 * sp.size + 1 && h <= 1.6 * sp.size && w <= 3 * sp.size);
    const near = row.filter((sp) => Math.min(Math.abs(sp.x1 - im.x0), Math.abs(sp.x0 - im.x1)) < 1.5 * sp.size);
    const over = row.some((sp) => Math.min(sp.x1, im.x1) - Math.max(sp.x0, im.x0) > 0.5 * Math.min(w, sp.x1 - sp.x0));
    if (im.behind || !near.length || over) { keep.push(im); continue; }
    const ref = near.reduce((a, b) => (b.size > a.size ? b : a));
    const size = Math.max(...row.map((sp) => sp.size));
    pg.spans.push({
      text: "\uFFFC", x0: im.x0, x1: im.x1, top: ref.baseline - 0.75 * size, bottom: ref.baseline + 0.22 * size, baseline: ref.baseline, size,
      font: ref.font, bold: false, italic: false, color: "000000", natural: w, wordW: w, spaceW: ref.spaceW, wordSpaceW: ref.wordSpaceW, img: im,
    });
  }
  const n = pg.images.length - keep.length;
  pg.images = keep;
  return n;
}

/**
 * 左右并排的两个文字块（Elsevier 等期刊首页的"文章信息 / 关键词"与"摘要"）：
 * 一段连续的行里有一条所有行都不跨越的竖向空白，且这条空白不在页面中部（不是正文的双栏），
 * 两侧各有至少 3 行实在的文字 → 写成一张无边框的两格表格，两侧各自成段。
 * 否则两侧的行会按纵坐标交错排在一起：左侧的短行把右侧段落切碎，行距也被打乱。
 * 两侧标题下各自的横线（"ARTICLE INFO" / "ABSTRACT" 下的线）作为表头行的下边框。
 */
function detectSideBySide(page: PageModel, used: Set<Seg>, taken: Set<Span>): TableDraft[] {
  const free = page.spans.filter((sp) => !taken.has(sp) && sp.text.trim() && !sp.img);
  if (free.length < 12) return [];
  const lines = buildLines(free).sort((a, b) => a.top - b.top);
  const X0 = Math.min(...lines.map((l) => l.x0)), X1 = Math.max(...lines.map((l) => l.x1)), W = X1 - X0;
  if (W < 200) return [];
  const lo = X0 + 0.12 * W, hi = X0 + 0.88 * W;
  type Iv = [number, number];
  const cut = (ivs: Iv[], a: number, b: number): Iv[] => ivs.flatMap(([p, q]): Iv[] => (b <= p || a >= q ? [[p, q]] : [...(a > p ? [[p, a] as Iv] : []), ...(b < q ? [[b, q] as Iv] : [])]));
  const offCenter = (iv: Iv) => { const c = (iv[0] + iv[1]) / 2; return c < X0 + 0.4 * W || c > X0 + 0.6 * W; };
  // 本页正文的双栏：分界落在栏边界上（左栏几行短句 + 右栏正文）只是普通的分栏，不是并排的文字块
  const pageGutter = detectGutter(lines, { x0: X0, x1: X1 });
  const out: TableDraft[] = [];
  let i = 0;
  while (i < lines.length) {
    let corridor: Iv[] = [[lo, hi]];
    for (const sp of lines[i].spans) corridor = cut(corridor, sp.x0 - 3, sp.x1 + 3);
    corridor = corridor.filter((iv) => iv[1] - iv[0] >= 8 && offCenter(iv));
    let j = i + 1;
    while (corridor.length && j < lines.length && lines[j].top - lines[j - 1].bottom < 2.5 * Math.max(lines[j].size, lines[j - 1].size)) {
      let next = corridor;
      for (const sp of lines[j].spans) next = cut(next, sp.x0 - 3, sp.x1 + 3);
      next = next.filter((iv) => iv[1] - iv[0] >= 8 && offCenter(iv));
      if (!next.length) break;
      corridor = next;
      j++;
    }
    const run = lines.slice(i, j);
    // 取最宽的空白作为分界
    const gap = corridor.sort((a, b) => (b[1] - b[0]) - (a[1] - a[0]))[0];
    if (gap && run.length >= 6) {
      const mid = (gap[0] + gap[1]) / 2;
      // 分界取两侧文字之间空白的正中（空白带受扫描范围限制，不一定居中）
      const lEdge = Math.max(...run.flatMap((l) => l.spans.filter((sp) => sp.x1 <= mid).map((sp) => sp.x1)), -Infinity);
      const rEdge = Math.min(...run.flatMap((l) => l.spans.filter((sp) => sp.x0 >= mid).map((sp) => sp.x0)), Infinity);
      const gx = Number.isFinite(lEdge) && Number.isFinite(rEdge) ? (lEdge + rEdge) / 2 : mid;
      const side = (l: Line, left: boolean) => l.spans.filter((sp) => (left ? sp.x1 <= gx : sp.x0 >= gx));
      const chars = (left: boolean) => run.reduce((n, l) => n + side(l, left).reduce((m, sp) => m + sp.text.trim().length, 0), 0);
      const nL = run.filter((l) => side(l, true).length).length, nR = run.filter((l) => side(l, false).length).length;
      const onColumns = !!pageGutter && (Math.abs(rEdge - pageGutter.g1) <= 4 || Math.abs(lEdge - pageGutter.g0) <= 4);
      // 整块都落在本页双栏的某一栏里（没有一行跨过栏间距）：这条空白是栏内的（著录项目"标签 · 值"之间的空隙），
      // 不是两个并排的文字块。拆成两格表格会把左右两栏的文字搅在一起
      const withinColumns = !!pageGutter && run.every((l) => classify(l, pageGutter.x) !== "cross");
      if (nL >= 3 && nR >= 3 && chars(true) >= 40 && chars(false) >= 40 && !onColumns && !withinColumns) {
        const spans = run.flatMap((l) => l.spans);
        const x0 = Math.min(...spans.map((sp) => sp.x0)) - CELL_MARGIN, x1 = Math.max(...spans.map((sp) => sp.x1)) + CELL_MARGIN;
        const y0 = Math.min(...spans.map((sp) => sp.top)) - 1, y1 = Math.max(...spans.map((sp) => sp.bottom)) + 1;
        // 两侧各自的标题横线：落在块内、只在一侧、两侧同一高度 → 表头行的下边框
        const isL = (h: HSeg) => (h.x0 + h.x1) / 2 < gx && h.x1 < rEdge - 1, isR = (h: HSeg) => (h.x0 + h.x1) / 2 > gx && h.x0 > lEdge + 1;
        const rules = mergeH(page.segs.filter((sg) => !used.has(sg))).filter((h) => h.y > y0 && h.y < y1 && h.x1 - h.x0 > 30 && (isL(h) || isR(h)));
        const ys = [y0];
        const hs: HSeg[] = [];
        // 必要条件：两侧标题下各有一条同高的横线（"ARTICLE INFO / ABSTRACT"）。没有它，文字间的竖向空白多半只是
        // 公式内部的空隙、居中的图题、两栏正文本身——把这些并排的行拆成两格表格会打乱整页版式
        const ry = rules.length >= 1 ? rules[0].y : null;
        const bothRules = rules.length >= 2 && rules.some(isL) && rules.some(isR) && rules.every((h) => Math.abs(h.y - rules[0].y) <= 1.5);
        // 首页上半部的前置信息块（≥ 8 行，各自成段）：标题下的横线可只有一侧有（左侧的 ARTICLE INFO 有、右侧的 ABSTRACT 没有）
        const frontMatter = page.index === 0 && y0 < 0.5 * page.height && run.length >= 8 && nL >= 4 && nR >= 4;
        if (!(bothRules || frontMatter) || (ry !== null && spans.some((sp) => sp.top < ry && sp.bottom > ry))) { i = j; continue; }
        if (ry !== null && (bothRules || rules.every((h) => Math.abs(h.y - ry) <= 1.5))) {
          ys.push(ry);
          for (const h of rules) {
            hs.push({ ...h, y: ry, x0: isL(h) ? x0 : gx, x1: isL(h) ? gx : x1 });
            h.src.forEach((sg) => used.add(sg));
          }
        }
        ys.push(y1);
        const xs = [x0, gx, x1];
        out.push({ x0, x1, y0, y1, xs, ys, hs, vs: xs.map((x) => ({ x, y0, y1, w: 0, color: "none", src: [] })), spans });
        for (const sp of spans) taken.add(sp);
      }
    }
    i = j;
  }
  return out;
}

/**
 * 两栏释义表（招股书、合同的"释义 / DEFINITIONS"：左栏词条，右栏释义，每条词条与它的释义第一行同高）：
 * 写成一张无边框的两列表格，一条一行。不能当成正文的双栏：分栏后词条连续排在左栏、释义连续排在右栏，
 * 读者对不上哪条释义属于哪个词条，相邻的释义还会并成一段（2026-11-27 LTB-07：48 条释义与词条错位）。
 * 条件：一段连续的行都只从两个固定位置起排（左栏起点 / 右栏起点），没有行跨过两栏之间的空白；左栏比右栏窄；
 * 左栏每段（词条）的第一行，都有右栏一段（释义）的第一行与它同高，这样的条目至少 4 条。
 * 正文的双栏不满足"段首同高"：两栏的段落各排各的。
 * 写成表格的只有两种清单，其余照旧按制表位写成段落：
 *   - 会被当成双栏切开的：本页测出的栏间距，或全文共识的栏间距（docGutterX，本页自己测不出时分栏按它切，
 *     LTB-07 第 7 页），正好落在词条与释义之间；
 *   - 词条栏宽（释义从版心宽度 25% 以外起排）、有条目折行、又不是条款编号的：不分栏时每个折行各成一段，
 *     两行的词条与释义的第二行拼进同一段，一句话被切成几段分别翻译。
 *   释义起点靠左的邮件抬头（From / To / Subject，LTB-14）、条款编号（悬挂缩进另有处理）不改成表格；
 *   文字压在整页底图上的页（扫描的表单，scan-text.pdf 第 6 页）也不改：精确排版按原位置把每行放在底图的格子上，
 *   换成表格会和底图错开。
 * 同一份文件里词条、释义起点相同的清单（listCols，跨页的释义）一并写成表格：前一页的释义改成表格后，
 * 全文共识的栏间距随之消失，后一页就不再被切开，同一份释义一页是表格、一页是段落。
 */
type DefinitionCols = { A: number; B: number };
/** 定义术语索引的出处一栏："Section 9.5(A)""Paragraph 15.2 of Schedule III""Preamble""Recitals""Clause 4""第 5.1 条""Section No."（表头） */
const REFERENCE = /^(?:(?:Section|Clause|Article|Paragraph|Schedule|Annex|Exhibit|Appendix|Part|Sub-?section|Rule)s?\b|Preamble\b|Recitals?\b|§|\d+(?:\.\d+)*(?:\([A-Za-z0-9]+\))*$|第\s*[\d一二三四五六七八九十百]+)/i;
function detectDefinitionList(page: PageModel, taken: Set<Span>, docGutterX?: number, listCols: DefinitionCols[] = [], found?: DefinitionCols[]): TableDraft[] {
  const free = page.spans.filter((sp) => !taken.has(sp) && sp.text.trim() && !sp.img);
  if (free.length < 12) return [];
  const lines = buildLines(free).sort((a, b) => a.top - b.top);
  const X0 = Math.min(...lines.map((l) => l.x0)), X1 = Math.max(...lines.map((l) => l.x1)), W = X1 - X0;
  if (W < 200) return [];
  const pageGutter = detectGutter(lines, { x0: X0, x1: X1 });
  const cuts = [pageGutter?.x, docGutterX].filter((x): x is number => x !== undefined);
  // 一行里按明显的空白切成几块（左栏词条、右栏释义各一块）。
  // 招股书封面的"项目 : 内容"列表里，单独的冒号紧贴右栏：块的起点按冒号之后的文字算，冒号另记
  type Piece = { spans: Span[]; x0: number; x1: number; top: number; bottom: number; colon?: Span };
  const isColon = (sp: Span) => /^[:：]$/.test(sp.text.trim());
  const pieces = (l: Line): Piece[] => {
    const out: Piece[] = [];
    for (const sp of [...l.spans].sort((a, b) => a.x0 - b.x0)) {
      const last = out[out.length - 1];
      // 单独的冒号与它后面的值隔得稍远（附表 I-C：冒号 229–232 pt，值 250.5 pt 起排）也连成一块，块从值起算
      if (last && (sp.x0 - last.x1 < Math.max(8, 1.5 * sp.size) || (last.colon && last.spans.length === 1 && sp.x0 - last.x1 < 3 * sp.size))) {
        last.spans.push(sp); last.x1 = Math.max(last.x1, sp.x1); last.top = Math.min(last.top, sp.top); last.bottom = Math.max(last.bottom, sp.bottom);
        if (last.colon && last.spans.length === 2) last.x0 = sp.x0;
      } else out.push({ spans: [sp], x0: sp.x0, x1: sp.x1, top: sp.top, bottom: sp.bottom, ...(isColon(sp) ? { colon: sp } : {}) });
    }
    // 只有一个冒号、后面没有文字的块不算冒号块
    for (const p of out) if (p.colon && p.spans.length === 1) delete p.colon;
    return out;
  };
  const split = lines.map((l) => ({ l, ps: pieces(l) }));
  // 右栏起点：版心 15%–60% 处最常见的块起点。没有的话再看 60%–92%：定义术语索引（"Term … Location"）的右栏是一列
  // 短的出处（"Section 7.1(d)"），从版心 80% 处起排（2026-11-27 APA：索引排满三页，被当成正文双栏，术语与条款号对不上）
  const rankStarts = (lo: number, hi: number) => {
    const starts = new Map<number, number>();
    for (const { ps } of split) for (const p of ps) if (p.x0 > X0 + lo * W && p.x0 < X0 + hi * W) starts.set(Math.round(p.x0), (starts.get(Math.round(p.x0)) ?? 0) + 1);
    return [...starts.entries()].sort((a, b) => b[1] - a[1]);
  };
  const mid = rankStarts(0.15, 0.6);
  const index = !mid.length || mid[0][1] < 6;
  const ranked = index ? rankStarts(0.6, 0.92) : mid;
  if (!ranked.length || ranked[0][1] < 6) return [];
  // 一页上可能有两份清单，各有各的栏（2026-12-02 认购协议第 12 页：上半页是释义，词条 105 pt、释义 240 pt 起排；
  // 下半页是定义术语索引，术语 110 pt、条款号 329 pt 起排，后者的块起点多出三个）。只按最常见的右栏起点找，
  // 释义那一份就从没被看过：整页按双栏切开，左栏排六个词条、右栏排七段释义（第一段是上一页“Taxes”的续行），
  // 译文一换行两栏就各自移动，“Warranties”右边排着别的释义。所以右栏起点依次试最常见的几个（各至少 6 处、彼此相距
  // 2 pt 以上），已写成表格的行不再参与
  const tried: number[] = [];
  const out: TableDraft[] = [];
  for (const [B, count] of ranked) {
    if (count < 6 || tried.length >= 3) break;
    if (tried.some((x) => Math.abs(x - B) <= 2)) continue;
    tried.push(B);
    out.push(...listAt(B, index, false));
  }
  // 出处栏在版心 60% 以外的术语索引，同页又有起点在 15%–60% 处的正文行（条款编号后的正文从 144 pt 起排）：原来只试后者，
  // 出处栏从没被看过。索引最后七条在页首、下面接着第 1.3 款正文，七条的术语和条款号各连成一段，按行查不到出处（Project Panther
  // APA 第 26 页，2026-12-03）。这时再试 60% 以外的起点，右栏九成以上是出处才算索引
  if (!index) {
    const far: number[] = [];
    for (const [B, count] of rankStarts(0.6, 0.92)) {
      if (count < 6 || far.length >= 3) break;
      if (far.some((x) => Math.abs(x - B) <= 2)) continue;
      far.push(B);
      out.push(...listAt(B, true, true));
    }
  }
  return out;

  function listAt(B: number, index: boolean, needRefs: boolean): TableDraft[] {
    const atB = (x: number) => Math.abs(x - B) <= 2;
    // 右栏起点定下来之后重新切块（2026-11-30 认购协议释义表，两条释义被拆出表格、一句话断成两段翻译）：
    //   - 词条长、与释义只隔不到 1.5 个字宽（“Golden Apple Project” 止于 224 pt，释义 240 pt 起排）时两块连成了一块：
    //     在右栏起点处切开；
    //   - 两端对齐的释义行字距被拉大（“inventions,    discoveries,    improvements,”）时一行释义断成几块：
    //     右栏起点之后的各块并成一块。
    const regroup = (ps: Piece[]): Piece[] => {
      const cut: Piece[] = [];
      for (const p of ps) {
        const k = p.colon ? -1 : p.spans.findIndex((sp, n) => n > 0 && atB(sp.x0) && sp.x0 - p.spans[n - 1].x1 >= 0.5 * sp.size);
        if (k < 0) { cut.push(p); continue; }
        for (const part of [p.spans.slice(0, k), p.spans.slice(k)]) {
          cut.push({ spans: part, x0: part[0].x0, x1: Math.max(...part.map((sp) => sp.x1)), top: Math.min(...part.map((sp) => sp.top)), bottom: Math.max(...part.map((sp) => sp.bottom)) });
        }
      }
      const out: Piece[] = [];
      for (const p of cut) {
        const last = out[out.length - 1];
        if (last && atB(last.x0) && !p.colon && p.x0 > last.x1 && p.x0 - last.x1 <= Math.max(4 * p.spans[0].size, 0.12 * W)) {
          last.spans.push(...p.spans); last.x1 = Math.max(last.x1, p.x1); last.top = Math.min(last.top, p.top); last.bottom = Math.max(last.bottom, p.bottom);
        } else out.push(p);
      }
      return out;
    };
    const rowsOf = split.map(({ l, ps }) => ({ l, ps: regroup(ps) }));
    // 词条前另有一列编号（附表 I-C 公司详情：“1.  Name  :  NIT Education Group Limited”，2026-11-30 认购协议）：编号不算词条，
    // 另成一列；不认的话这样的行有三块，整张清单写不成表，标签一栏、值一栏分成两栏排，值都堆在最后一项下面
    const numText = (p: Piece) => p.spans.map((sp) => sp.text).join("").trim();
    const isNum = (p: Piece) => /^\(?(?:\d{1,3}|[a-z]{1,2}|[ivxlc]{1,5})[.)]$/i.test(numText(p));
    // 左栏起点：右栏起点左侧最常见的块起点（编号块不算）
    // 只数在右栏起点有一块的行（这一份清单的行；同页另一份清单的左栏起点不算）
    const lstarts = new Map<number, number>();
    for (const { ps } of rowsOf) if (ps.some((p) => atB(p.x0))) for (const p of ps) if (p.x1 < B - 6 && !isNum(p)) lstarts.set(Math.round(p.x0), (lstarts.get(Math.round(p.x0)) ?? 0) + 1);
    const lranked = [...lstarts.entries()].sort((a, b) => b[1] - a[1]);
    if (!lranked.length) return [];
    const A = lranked[0][0];
    const atA = (x: number) => Math.abs(x - A) <= 3;
    // 编号与词条只隔一个多字宽、连成了一块（“10.Registered Agent”）：在词条起点处切开
    for (const r of rowsOf) {
      r.ps = r.ps.flatMap((p) => {
        const k = p.spans.findIndex((sp, n) => n > 0 && atA(sp.x0) && sp.x0 - p.spans[n - 1].x1 >= 0.3 * sp.size);
        if (k < 0 || !/^\(?(?:\d{1,3}|[a-z]{1,2}|[ivxlc]{1,5})[.)]$/i.test(p.spans.slice(0, k).map((sp) => sp.text).join("").trim())) return [p];
        return [p.spans.slice(0, k), p.spans.slice(k)].map((part) => ({ spans: part, x0: part[0].x0, x1: Math.max(...part.map((sp) => sp.x1)),
          top: Math.min(...part.map((sp) => sp.top)), bottom: Math.max(...part.map((sp) => sp.bottom)) }));
      });
    }
    // 冒号与值在文字层里是一段（“:P.O. Box, Walker House …”）时，右栏起点是冒号，值的续行从冒号后的值起排（再往右一二十 pt）：
    // 续行的起点也算右栏
    const colonLed = rowsOf.flatMap(({ ps }) => ps.filter((p) => atB(p.x0) && /^[:：]/.test(p.spans[0].text.trim())));
    let B2: number | undefined;
    if (colonLed.length >= 4) {
      const next = new Map<number, number>();
      for (const { ps } of rowsOf) if (ps.length === 1 && ps[0].x0 > B + 2 && ps[0].x0 < B + 40) next.set(Math.round(ps[0].x0), (next.get(Math.round(ps[0].x0)) ?? 0) + 1);
      const top = [...next.entries()].sort((a, b) => b[1] - a[1])[0];
      if (top && top[1] >= 2) B2 = top[0];
    }
    const atRight = (x: number) => atB(x) || (B2 !== undefined && Math.abs(x - B2) <= 2);
    // 每行：左块（起于 A、止于右栏之前）、右块（起于 B），二者至少有一个，别无他块
    type Row = { l: Line; L?: Piece; R?: Piece; N?: Piece };
    const rowOf = ({ l, ps }: { l: Line; ps: Piece[] }): Row | null => {
      if (!ps.length || ps.length > 3 || l.spans.some((sp) => taken.has(sp))) return null;
      const L = ps.find((p) => atA(p.x0) && p.x1 < B - 6), R = ps.find((p) => atRight(p.x0));
      const N = ps.find((p) => p !== L && isNum(p) && p.x1 < A - 4);
      if ((L ? 1 : 0) + (R ? 1 : 0) + (N ? 1 : 0) !== ps.length || (N && !L)) return null;
      return { l, L, R, ...(N ? { N } : {}) };
    };
    const tables: TableDraft[] = [];
    let i = 0;
    while (i < rowsOf.length) {
      const run: Row[] = [];
      let j = i;
      for (; j < rowsOf.length; j++) {
        const r = rowOf(rowsOf[j]);
        if (!r) break;
        // 行距过大（另起一块内容）也结束
        if (run.length && r.l.top - run[run.length - 1].l.bottom > 3 * r.l.size) break;
        run.push(r);
      }
      i = Math.max(j, i + 1);
      if (run.length < 8) continue;
      const left = run.filter((r) => r.L).map((r) => r.L!), right = run.filter((r) => r.R).map((r) => r.R!);
      if (left.length < 4 || right.length < 4) continue;
      // 冒号列：有词条的行，右块都以同一位置的冒号开头
      const withL = run.filter((r) => r.L && r.R);
      const colons = withL.map((r) => r.R!.colon).filter((c): c is Span => !!c);
      const colonCol = colons.length >= 4 && colons.length >= 0.8 * withL.length && Math.max(...colons.map((c) => c.x0)) - Math.min(...colons.map((c) => c.x0)) <= 2;
      const leftW = Math.max(...left.map((p) => p.x1)) - A, rightW = Math.max(...right.map((p) => p.x1)) - B;
      const text = (p: Piece) => p.spans.map((sp) => sp.text).join("").trim();
      // 索引：右栏每一块都是与左栏某一行同高的短出处（不折行），这时右栏比左栏窄。
      // 出处栏不一定在版心 60% 以外：认购协议第 12–13 页的定义术语索引，条款号从版心 57% 处起排（329 pt），
      // 按释义的门槛（左栏比右栏窄）不成表，整页按双栏切开，术语排一栏、条款号排一栏，相邻几条还并成一段
      // （2026-12-02）。右栏九成以上是出处（Section / Paragraph … / Preamble、条款号）时也按索引认
      const shortRefs = right.every((q) => text(q).length <= 40 && left.some((p) => Math.abs(p.top - q.top) <= 1.5));
      const refLike = right.filter((q) => REFERENCE.test(text(q))).length >= 0.9 * right.length;
      // 正文的双栏：两栏共用一套基线、右栏窄（每行不过 40 个字），右栏的每一行都有左栏的一行与它同高，看上去和"术语 … 出处"
      // 的索引一样。可两栏都是接着上一行写的正文，有三成以上的行以小写字母开头；索引的术语、出处一条一行，以大写字母、
      // 引号、数字或 § 开头。原来当成索引写成两列表格，一行左栏配一行右栏，两栏的句子一行一行交错（2026-12-10 会话
      // 8949e9fb，Bank Leumi 销户指令：第 2–7 页六处，翻译时一句话被拆进十几格；右栏是填写项"Type of Deposit Account: /
      // ____ Model"的那一处，右栏多是大写开头，左栏是正文）。右栏九成是出处的照旧算索引（小写的书后索引词条）
      const runOn = (ps: Piece[]) => ps.filter((q) => /^[a-z]/.test(text(q))).length >= 0.3 * ps.length;
      const isIndex = shortRefs && (index || refLike) && (refLike || !(runOn(right) || runOn(left)));
      if (index && !isIndex) continue;
      // （索引的表头 “Location” 不是出处，七条的索引里它就占了一成以上）
      if (needRefs && right.filter((q) => REFERENCE.test(text(q))).length < Math.max(4, 0.9 * (right.length - 1))) continue;
      if (!isIndex && leftW >= (colonCol ? 1 : 0.75) * rightW) continue;
      // 词条：左栏的段首。词条的续行正好在上一行下方一个行距处；新的词条更低（释义多行，或条目之间有段距），
      // 或者是紧接上一个词条的右引号另起的引号（条目之间没有段距时）。行距取这一段里相邻两行的最小间距。
      // 右栏不按行距分段：多行释义之后往往没有额外的段距（LTB-07）
      const steps = run.slice(1).map((r, k) => r.l.top - run[k].l.top).filter((d, k) => d > 0.5 * run[k + 1].l.size);
      const lineH = steps.length ? Math.min(...steps) : 0;
      const quoted = (p: Piece, prev: Piece) => /^[“"「『]/.test(text(p)) && /[”"」』]$/.test(text(prev));
      // 有冒号列时，带冒号的行就是一个条目的第一行（项目名称折行时续行没有冒号，行距也一样）
      // 索引：右栏有出处的每一行就是一条（一行一条，行距都相同）
      // 有编号列时，带编号的行就是一个条目的第一行（单倍行距的清单，条目之间没有段距）
      const numbered1 = run.filter((r) => r.N && r.L);
      const ls = isIndex
        ? left.filter((p) => right.some((q) => Math.abs(q.top - p.top) <= 1.5))
        : numbered1.length >= 4
        ? numbered1.map((r) => r.L!)
        : colonCol
        ? withL.filter((r) => r.R!.colon).map((r) => r.L!)
        : left.filter((p, k) => k === 0 || p.top - left[k - 1].top > 1.12 * lineH + 0.5 || quoted(p, left[k - 1]));
      // 左栏大多是一行的词条（正文双栏的左栏大多是续行）；每个词条都有右栏的一行与它同高
      if (ls.length < 0.6 * left.length) continue;
      const aligned = ls.filter((p) => right.some((q) => Math.abs(q.top - p.top) <= 1.5));
      if (aligned.length < 4 || aligned.length < 0.8 * ls.length) continue;
      // 表格从第一条开始：之前只在一栏的行留在正文
      const first = aligned[0].top;
      // 索引最后一条之后只在左栏的行：紧接着一行一行排下来的是这一条折行的术语（“Beijing NIT Kindergarten” 下面的
      // “(PRC)”）；隔开一段的不是（索引之后的“Section 1.3.  Other Definitional …”标题行，原来被并进了最后一条
      // “Union Contracts” 那一格，Project Panther APA 第 26 页，2026-12-03）
      const lastTop = aligned[aligned.length - 1].top;
      let end = run.length;
      if (isIndex && lineH > 0) {
        const at = run.findIndex((r) => Math.abs(r.l.top - lastTop) <= 1.5);
        for (let k = at + 1; at >= 0 && k < run.length; k++) if (run[k].l.top - run[k - 1].l.top > 1.5 * lineH + 0.5) { end = k; break; }
      }
      const rows = run.slice(0, end).filter((r) => r.l.top >= first - 1.5);
      const spans = rows.flatMap((r) => r.l.spans);
      const x0 = Math.min(...spans.map((sp) => sp.x0)) - CELL_MARGIN, x1 = Math.max(...spans.map((sp) => sp.x1)) + CELL_MARGIN;
      const cx0 = colonCol ? Math.min(...colons.map((c) => c.x0)) : B, cx1 = colonCol ? Math.max(...colons.map((c) => c.x1)) : B;
      // 词条栏的右界不算挤到词条后面的冒号（“Registered Shareholders :”）：否则冒号栏的左界被推到冒号上，别的行的冒号落进词条栏
      const leftX1 = Math.max(...left.map((p) => Math.max(...p.spans.filter((sp) => !isColon(sp)).map((sp) => sp.x1), p.x0)));
      const sameCols = listCols.some((c) => Math.abs(c.A - A) <= 3 && Math.abs(c.B - B) <= 2);
      const cut = cuts.some((x) => x >= leftX1 - 1 && x <= cx0 + 1);
      const wraps = rows.length > aligned.length;
      const numbered = aligned.filter((p) => CLAUSE_LABEL.test(text(p))).length >= 0.5 * aligned.length;
      // 出处栏按内容认出的索引不看会不会被切开：一条一行的术语、条款号，写成段落时同样对不上
      if (!sameCols && !cut && !(wraps && !numbered && cx0 > X0 + 0.25 * W) && !(isIndex && (!index || needRefs))) continue;
      found?.push({ A, B });
      const gx = (leftX1 + cx0) / 2;
      const y0 = Math.min(...spans.map((sp) => sp.top)) - 1, y1 = Math.max(...spans.map((sp) => sp.bottom)) + 1;
      // 行界：下一条的第一行之上、上一条最后一行之下的正中
      const ys = [y0];
      for (const p of aligned.slice(1)) {
        const above = rows.filter((r) => r.l.top < p.top - 1.5);
        const lastBottom = Math.max(...above.map((r) => r.l.bottom));
        ys.push((lastBottom + Math.min(p.top, ...rows.filter((r) => Math.abs(r.l.top - p.top) <= 1.5).map((r) => r.l.top))) / 2);
      }
      ys.push(y1);
      // 编号列：编号与词条之间
      const nums = rows.map((r) => r.N).filter((p): p is Piece => !!p);
      const nx = nums.length >= 4 ? (Math.max(...nums.map((p) => p.x1)) + A) / 2 : undefined;
      const xs = [x0, ...(nx !== undefined ? [nx] : []), gx, ...(colonCol ? [(cx1 + B) / 2] : []), x1];
      // 行界写成不可见的横线（无横线时上下格会被纵向合并成一格）
      const hs: HSeg[] = ys.map((y) => ({ y, x0, x1, w: 0, color: "none", src: [] }));
      tables.push({ x0, x1, y0, y1, xs, ys, hs, vs: xs.map((x) => ({ x, y0, y1, w: 0, color: "none", src: [] })), spans, borderless: true });
      for (const sp of spans) taken.add(sp);
    }
    return tables;
  }
}

function coverageH(hs: HSeg[], y: number, xa: number, xb: number): HSeg | null {
  const cand = hs.filter((h) => Math.abs(h.y - y) <= 2 && h.x1 > xa && h.x0 < xb);
  const cov = cand.reduce((a, h) => a + Math.min(h.x1, xb) - Math.max(h.x0, xa), 0);
  return cov >= 0.6 * (xb - xa) ? cand.sort((a, b) => b.w - a.w)[0] : null;
}
function coverageV(vs: VSeg[], x: number, ya: number, yb: number): VSeg | null {
  const cand = vs.filter((v) => Math.abs(v.x - x) <= 2 && v.y1 > ya && v.y0 < yb);
  const cov = cand.reduce((a, v) => a + Math.min(v.y1, yb) - Math.max(v.y0, ya), 0);
  return cov >= 0.6 * (yb - ya) ? cand.sort((a, b) => b.w - a.w)[0] : null;
}

// ---------------------------------------------------------------------------
// 段落
// ---------------------------------------------------------------------------

interface Region {
  x0: number;
  x1: number;
  /** 逐行一致模式下，左对齐段落允许向右越界的余量（页边距 / 栏间距），用于防止意外折行 */
  overhang?: number;
  /** 表格单元格：文字可以伸入单元格左右边距（窄列中的"Mean"等不致折行） */
  cell?: boolean;
}

const isCentered = (l: Line, r: Region) => {
  const lg = l.x0 - r.x0, rg = r.x1 - l.x1, w = r.x1 - r.x0;
  return lg > Math.max(4, 0.04 * w) && Math.abs(lg - rg) <= Math.max(3, 0.025 * w);
};
const isRight = (l: Line, r: Region) => r.x1 - l.x1 <= 3 && l.x0 - r.x0 > 0.2 * (r.x1 - r.x0);

/**
 * 正文栏：正文满行（宽度不小于版心六成）的右边界取占多数的那一条（两端对齐的正文都排到这里），左边界沿用版心。
 * 版心按全部内容的边界算，个别页超宽的表格会把它撑宽（2026-11-30 认购协议：第 41 页的表格伸到 542 pt，正文满行
 * 到 525.7 pt）：封面上按正文栏居中的“SUBSCRIPTION AGREEMENT”“DATED AS OF …”、右上角靠右的“Execution Copy”
 * 按撑宽的版心判断既不居中也不靠右，写成左对齐加左缩进，译文长短一变就偏到一边。和版心没有差别时返回 undefined
 */
function textColumn(lines: Line[], left: number, right: number): Region | undefined {
  const width = right - left;
  const long = lines.filter((l) => l.x1 - l.x0 >= 0.6 * width && l.x0 >= left - 1 && l.x1 <= right + 1);
  if (long.length < 8) return undefined;
  const ends = long.map((l) => l.x1).sort((a, b) => a - b);
  let best = 0, at = 0;
  for (let i = 0, j = 0; i < ends.length; i++) {
    while (ends[i] - ends[j] > 2) j++;
    if (i - j + 1 > best) { best = i - j + 1; at = median(ends.slice(j, i + 1)); }
  }
  if (best < Math.max(8, 0.25 * long.length) || right - at <= 3 || at - left < 0.5 * width) return undefined;
  return { x0: left, x1: at };
}

/**
 * 自成一段的单行，与紧挨着的上一段或下一段（上下两行行距以内）的相邻一行起点相同（相差 1 pt 以内）：一栏文字里
 * 自成一段的末行（定义条款缩进一栏的“and the Restated M&A;”）、地址行。它们碰巧两侧留白相近也不是居中
 */
function flushLines(groups: Array<{ lines: Line[] }>): Set<Line> {
  const out = new Set<Line>();
  groups.forEach((g, i) => {
    if (g.lines.length !== 1) return;
    const l = g.lines[0];
    const near = [groups[i - 1]?.lines.at(-1), groups[i + 1]?.lines[0]].filter((n): n is Line => !!n);
    if (near.some((n) => Math.abs(n.x0 - l.x0) <= 1 && Math.abs(n.baseline - l.baseline) <= 2.5 * Math.max(n.size, l.size))) out.add(l);
  });
  return out;
}

/**
 * 一页上共用一条中轴的单行：三行以上各自成段、中心相差不超过 1.5 pt、起点各不相同（相差 6 pt 以上），都不贴着左右边界，
 * 中轴离版心中线不远——封面的标题、当事人、“– and –”、日期。逐行看可能因为版心不对称而不算居中（封面另设了页边距、
 * 正文栏判断不出来时），一组共用中轴的行就是居中排的。起点相同的一列（签署栏、缩进的条目）不算
 */
function centeredStacks(groups: Array<{ lines: Line[] }>, r: Region, flush: Set<Line>): Map<Line, number> | undefined {
  const W = r.x1 - r.x0, rc = (r.x0 + r.x1) / 2;
  const cand = groups.filter((g) => g.lines.length === 1).map((g) => g.lines[0]).filter((l) =>
    !flush.has(l) && !hasBigGap(l) && !contentsLine(l) && l.x0 - r.x0 > Math.max(4, 0.04 * W) && r.x1 - l.x1 > Math.max(4, 0.04 * W))
    .map((l) => ({ l, c: (l.x0 + l.x1) / 2 })).sort((a, b) => a.c - b.c);
  const out = new Map<Line, number>();
  for (let i = 0; i < cand.length;) {
    let j = i;
    while (j + 1 < cand.length && cand[j + 1].c - cand[i].c <= 1.5) j++;
    const run = cand.slice(i, j + 1);
    const axis = run.reduce((a, x) => a + x.c, 0) / run.length;
    const x0s = run.map((x) => x.l.x0);
    if (run.length >= 3 && Math.max(...x0s) - Math.min(...x0s) > 6 && Math.abs(axis - rc) <= 0.15 * W) for (const x of run) out.set(x.l, axis);
    i = j + 1;
  }
  return out.size ? out : undefined;
}

/** 行尾是引导点和页码的行（目录的一条）："Section 1.1. Definitions……1""第一章 总则 · · · · · ii" */
const CONTENTS_END = /\s*(?:[.·…]\s?){4,}\s*(\d{1,4}|[ivxlcdm]{1,7})\s*$/i;
const contentsLine = (l: Line) => CONTENTS_END.test(l.spans.map((sp) => sp.text).join(""));

/**
 * 目录的一条（流式模式）：引导点是文字，译文长短一变，页码就不在行尾了。末尾的引导点和页码前的空白改成右对齐、
 * 带点状前导符的制表位（位置是原来页码的右端），页码跟在后面。返回去掉的引导点（计入完整性校验）；没有改时为 null
 */
function contentsTab(runs: Run[], tabs: TabStop[], pos: number): string | null {
  // 制表符算空白（页码前已有一个大间距写成的制表符时，它连同引导点一起换掉）
  const all = runs.map((x) => (x.tab ? "\t" : x.br || x.img ? "\u0001" : x.text)).join("");
  const m = all.match(CONTENTS_END);
  if (!m || m.index === undefined || m.index === 0) return null;
  let drop = all.length - m.index;
  let numFmt: Run | undefined;
  while (drop > 0 && runs.length) {
    const last = runs[runs.length - 1];
    const len = last.tab || last.br || last.img ? 1 : last.text.length;
    if (!numFmt && !last.tab && !last.br && !last.img && last.text.trim()) numFmt = last;
    if (len <= drop) { runs.pop(); drop -= len; }
    else { last.text = last.text.slice(0, last.text.length - drop); drop = 0; }
  }
  const tail = runs[runs.length - 1];
  if (!tail || !numFmt) return null;
  if (!tail.tab && !tail.br) tail.text = tail.text.replace(/\s+$/, "");
  runs.push({ ...plainFmt(numFmt), text: "", tab: true, underline: undefined, strike: undefined }, { ...plainFmt(numFmt), text: m[1], underline: undefined });
  const keep = tabs.filter((t) => t.pos < pos - 2);
  tabs.splice(0, tabs.length, ...keep, { pos, align: "right", leader: "dot" });
  return m[0].replace(/[^.·…]/g, "");
}

/** 行内有制表间距（并排的标签、签字栏）；skipLabel：行首编号后的制表间距不算（悬挂缩进的条款） */
function hasBigGap(l: Line, skipLabel = false): boolean {
  if (proseLines.has(l)) return false;
  const from = skipLabel ? 1 + leadLabels(l) : 1;
  for (let i = from; i < l.spans.length; i++) if (l.spans[i].x0 - l.spans[i - 1].x1 > Math.max(1.2 * l.size, 12)) return true;
  return false;
}

/** 行首第一个"词"的宽度（中文按单字） */
function firstWordWidth(l: Line): number {
  const s = l.spans[0];
  // 行首是一串填写线、上面写着填好的值（spliceFilledValues 把值写进了下划线串中间）：原文里折行时放不下的是整串下划线，
  // 值是事后叠印的。按值算第一个词（"BANK"、"012-875-2-103333-3"），"Bank:" 后面的一串线看起来放得进上一行，
  // 标签与它的线分成两段
  if (s.overlay || s.text.startsWith("_")) {
    let end = s.x0;
    for (let k = 0; k < l.spans.length; k++) {
      const p = l.spans[k];
      if (k && p.x0 - l.spans[k - 1].x1 > 0.5) break;
      if (p.overlay) { end = p.x1; continue; }
      if (k && /^\s/.test(p.text)) break;
      // 连着下划线的字（"____Ltd"）与它们是一个词，到空白为止
      const n = /^\S*/.exec(p.text)![0].length;
      if (!n) break;
      end = p.x0 + ((p.x1 - p.x0) * n) / Math.max(1, p.text.length);
      if (n < p.text.length) break;
    }
    if (end > s.x0) return end - s.x0;
  }
  const t = s.text.trimStart();
  const m = CJK.test(t[0] ?? "") ? t[0] : (/^\S+/.exec(t)?.[0] ?? t);
  return ((s.x1 - s.x0) * m.length) / Math.max(1, s.text.length);
}

/**
 * 每一行所在文字块的右边界：附近若有 ≥3 行落在同一右边界（两端对齐的正文、缩进的摘要），用这条边界；
 * 否则用区域右边界。用于判断"上一行是自动折行还是手动换行/段落结束"。
 */
/**
 * 行的正文从哪里起：编号伸在左边距里的行（专利的"[0006]"、条款号），按编号后正文的起点算，
 * 才能和它下面从正文左边界起排的续行比较
 */
const textStart = (l: Line) => (labelLead(l) ? Math.min(l.spans[1].x0, l.x0 + 0.5 * (l.x1 - l.x0)) : l.x0);
/**
 * 条款号与正文只隔一个普通空格、在同一个文字片段里（"2.1 We hereby request you to close our"、"14.6 Credit/Delayed"）：
 * 编号后正文的起点。续行从这里起排（悬挂缩进），按片段的起点比，续行看起来缩进了一个编号宽，被当成另一段
 * （2026-12-10 Bank Leumi 销户指令：每一款的首行都单独成段，"2.2.1 清偿就" / "客户账户内已发行借记卡项下的全部债务"分开翻译）
 */
/** 编号后正文起点的容差（字宽）：按目标字体的字宽估算编号的宽度，与 PDF 原字体（数字窄、字母宽）差出半个字左右 */
const HANG_TOL = 0.8;
function hangStart(l: Line): number | null {
  const s = l.spans[0];
  const m = /^(\S+)\s+(?=\S)/.exec(s.text);
  if (!m || !(CLAUSE_LABEL.test(m[1]) || BULLET.test(m[1]))) return null;
  const all = measureWord(s.text, s.font, s.bold, s.italic, s.size), head = measureWord(m[0], s.font, s.bold, s.italic, s.size);
  const f = all && head ? head / all : m[0].length / s.text.length;
  // 两端对齐拉开的片段（"14.1.2 Whereas we are transferring the" 撑满一行）按自然宽度算：续行对齐的是没拉开时编号后的位置
  return s.x0 + f * Math.min(s.x1 - s.x0, s.natural ?? Infinity);
}

function localEdges(lines: Line[], r: Region): number[] {
  return lines.map((l, i) => {
    // 识别文字层（扫描件）：行的左右端按识别框算，满行的右端参差五六磅，字号也按字种忽大忽小：右端在一个字宽以内、
    // 字号按行里最大的字号比，才找得到这条边界。否则每行都退回区域右边界（WO2017038541A1 说明书页 554.5，正文止于
    // 520–527），末行排满的段落被当成没排满，跨页的句子在页首断开
    const em = lineEm(l);
    const near = lines.slice(Math.max(0, i - 4), i + 5).filter((o) => Math.abs(o.x0 - l.x0) <= 20 &&
      (ocrLayer ? Math.abs(lineEm(o) - em) <= 0.2 * em : Math.abs(o.size - l.size) <= 0.15 * l.size));
    const edge = Math.max(...near.map((o) => o.x1));
    return near.filter((o) => edge - o.x1 <= (ocrLayer ? Math.max(1.5, em) : 1.5)).length >= 3 ? edge : r.x1;
  });
}

/** 行内的上标片段（比本行字号小、基线抬高）：脚注引用号 */
function superscripts(l: Line): string[] {
  return l.spans.filter((s) => s.size <= 0.85 * l.size && s.baseline < l.baseline - 0.12 * l.size).map((s) => s.text.trim()).filter((t) => /^(\d{1,3}|[*†‡§])$/.test(t));
}

/** 注释行开头的编号（"12 See clause…"、"¹²…"、"* …"）；没有则为 "" */
function noteLabel(l: Line): string {
  const m = /^\s*(\d{1,3}|[*†‡§])(?=[\s.)]|[A-Za-z\u4e00-\u9fff])/.exec(l.spans[0]?.text ?? "");
  return m ? m[1] : "";
}

/** 行的文字（片段之间按间距补空格） */
const lineString = (l: Line) => l.spans.map((s) => s.text).join(" ").replace(/\s+/g, " ").trim();

/**
 * 西文行停在句子中间：至少占到行宽（到 edge）的 60%，以字母、数字或逗号结尾，含小写字母（不是全大写的标题）。
 * 中文按字折行，行尾留白就是段落结束或手动换行，不在此列
 */
function openEnded(a: Line, edge: number): boolean {
  const ta = lineString(a);
  if (!ta || CJK.test(ta.slice(-1)) || a.x1 - a.x0 < 0.6 * (edge - a.x0)) return false;
  return /[A-Za-z0-9,]$/.test(ta) && /[a-z]/.test(ta);
}

/** 上一行 a 没写完一句话、下一行 b 接着写：b 以字母、数字、左括号或引号开头，a 的末尾与 b 的开头粗体一致 */
function continuesSentence(a: Line, b: Line, edge: number): boolean {
  const tb = lineString(b);
  if (!tb || CJK.test(tb[0]) || !/^[A-Za-z0-9("'\u2018\u201c]/.test(tb) || !openEnded(a, edge)) return false;
  // 带下划线的标题（"5. Credit Balances in Shekel Current Accounts"、"12. Direct Debit Authorizations"）下面接着不带下划线的
  // 正文：不是同一句话。原来标题与正文第一行连成一段，正文的第一句断在两段里（2026-12-10 Bank Leumi 销户指令）。
  // 一串下划线、写在线上的填写值不算
  const word = (s: Span) => !s.overlay && !/^[_\s]*$/.test(s.text);
  const ea = [...a.spans].reverse().find(word), sb = b.spans.find(word);
  if (ea && sb && !!ea.underline !== !!sb.underline) return false;
  return a.spans[a.spans.length - 1].bold === b.spans[0].bold;
}

/**
 * 判断自动折行用的右边界：左对齐（右边参差）的正文没有 3 行以上落在同一右边界，localEdges 退回区域右边界；
 * 区域常被页眉页脚、页码或更宽的表格撑得比实际折行处更靠右，句末恰好在行尾的那一行会被当成段落结束。
 * 附近有 ≥3 行同起点、同字号，最长的一行离区域右边界不远（≤3 个字号或版心宽的 8%）时，以最长那一行为准
 */
function wrapEdges(lines: Line[], r: Region, edges: number[]): number[] {
  return lines.map((l, i) => {
    if (edges[i] < r.x1) return edges[i];
    const near = lines.slice(Math.max(0, i - 4), i + 5).filter((o) => Math.abs(textStart(o) - textStart(l)) <= 20 && Math.abs(o.size - l.size) <= 0.15 * l.size);
    if (near.length < 3) return edges[i];
    const longest = Math.max(...near.map((o) => o.x1));
    const slack = r.x1 - longest;
    return slack > 1.5 && slack <= Math.max(3 * l.size, 0.08 * (r.x1 - r.x0)) ? longest : edges[i];
  });
}

/** 行里最大的字号（不算行内图片）：识别文字层里中日文字和西文混排时两种字号，行的字号按字数取，同一段的各行忽大忽小 */
const lineEm = (l: Line) => Math.max(l.size, ...l.spans.filter((s) => !s.img && s.text.trim()).map((s) => s.size));

/**
 * 被拉开的正文行（流式模式）。两端对齐的窄栏、扫描件的识别文字层（词宽按替代字体算，比扫描图上的字窄）里，
 * 行内常有一两处词距超过制表间距的门槛 max(1.2×字号, 12pt)：按制表位处理，这一行单独成段、在原位置设制表位，
 * 上下行也不并进来，译文变短后行中、行尾留下大片空白，一句话被拆到几段里分别翻
 * （2026-11-27 WO2017038541A1 首页：英文摘要 19 行里 7 行各有一处 12.1–13.6pt 的词距，只是同一行普通词距的
 * 1.1–1.9 倍，19 行成了 12 段；英文发明名称一行、(72)(74)(84) 著录项目同样）。下面这些行里不超过 3.5 个字宽的空隙
 * 按词距算，不设制表位、不断段：
 *   - 两端对齐的非末行：行尾到本栏右边界（容差 2 个字宽），下一行从本行起点或正文起点接着排（字号相近、
 *     行距不超过 1.75 个字宽、不以编号开头）；至少 3 处空隙；
 *   - 紧跟这样一行的下一行（段落末行等）：从上一行起点或正文起点起排，至少 2 处空隙，最宽不超过 2.5 个字宽；
 *   - 词距均匀的一行（发明名称）：至少 4 处空隙，最宽的不超过中位数的 1.6 倍、不超过 3 个字宽，多数片段是词。
 * 宽空隙在前后 3 行内又有两行与它对齐（空隙后的字从同一处起排，或空隙前的字在同一处结束：没认出的分栏、
 * 表单里对齐的填写栏），仍是制表间距
 */
const proseLines = new WeakSet<Line>();
/** 表单页文本框里的行（lineBoxes）：框里只有普通空格，开头的编号、符号也不加制表符 */
const formBoxLines = new WeakSet<Line>();

/**
 * 识别文字层（扫描件）里被拆成单个字母的英文短词：OCR 把字母间距稍大的 "to""of""is""be" 认成两个词，片段里写成 "t o""o f"
 * （2026-12-16 WO2017038541A1 首页摘要 18 处）。两端对齐以后每个空格都被撑开，"t   o   a   video" 比原文还散。
 * 只拼小写单字母、拼成的是常用的两字母英文词的（"a" 本身是词，"t o a" 拼成 "to a"）；数字、大写、三个字母以上的词不动
 */
const OCR_PAIRS = new Set(["to", "of", "is", "it", "in", "on", "at", "by", "be", "as", "or", "an", "if", "no", "so", "do", "up", "we", "us"]);
export function joinOcrLetters(text: string): string {
  if (!/(?:^|[^A-Za-z]) ?[a-z] [a-z](?![A-Za-z])/.test(text)) return text;
  return text.replace(/(^|[^A-Za-z])([a-z]) ([a-z])(?![A-Za-z])/g, (m, pre: string, a: string, b: string) => (OCR_PAIRS.has(a + b) ? pre + a + b : m));
}

function markProseLines(lines: Line[], r: Region, edges: number[], ctx?: Ctx): void {
  // 两种排版都要分清词距与制表间距：原来只在可编辑排版下判断，逐页保留排版把两端对齐撑开的词距、识别文字层参差的词距
  // 全写成制表符；Word 不把制表符前面的字撑开，一行的空余全落在制表符上，行中间空出一大截（2026-12-16 WO2017038541A1
  // 首页 (84)(57)，LTB-v1 测试集）。逐页保留排版每行以换行结束、两端对齐，写成空格同样撑满到原来的右边界
  // 逐页保留排版下的扫描表单页（检索报告）：整页格线图垫在文字下面，左右并排的两栏说明之间只隔着与词距差不多宽的空白，
  // 认不出哪处是栏间距；按原样每处宽空隙一个制表位，各栏的字留在格线图上原来的位置（可编辑排版按格切成文本框，见 lineBoxes）
  if (!lines.length || formScanPage) return;
  const limit = (l: Line) => Math.max(1.2 * l.size, 12);
  const gapsOf = (l: Line) => {
    const out: Array<{ x0: number; x1: number }> = [];
    for (let k = labelLead(l) ? 2 : 1; k < l.spans.length; k++) out.push({ x0: l.spans[k - 1].x1, x1: l.spans[k].x0 });
    return out;
  };
  const wide = lines.map((l) => gapsOf(l).filter((g) => g.x1 - g.x0 > limit(l)));
  // 空隙里放着按页面坐标定位的图片（扫描件里没认出、只留在图里的字 "number ▣ of the series"，逐页保留排版不把它插回行内）：
  // 这处空隙给图片占位，仍是制表间距，后面的字留在原位，不往前挪去压住图片
  const holdsPicture = (l: Line, g: { x0: number; x1: number }) => pageImages.some((im) => im.y1 - im.y0 <= 3 * lineEm(l) &&
    Math.min(im.y1, l.bottom) - Math.max(im.y0, l.top) > 0 && Math.min(im.x1, g.x1) - Math.max(im.x0, g.x0) > 0.5 * Math.min(im.x1 - im.x0, g.x1 - g.x0));
  const blocked = lines.map((l, i) => wide[i].some((g) => holdsPicture(l, g)));
  const alignedGap = (i: number, g: { x0: number; x1: number }) => {
    let n = 0;
    for (let j = Math.max(0, i - 3); j <= Math.min(lines.length - 1, i + 3); j++) {
      // 对齐：空隙后的字从同一处起排（制表位、右栏的左边界），或空隙前的字在同一处结束（左栏的右边界）
      if (j !== i && wide[j].some((h) => Math.min(g.x1, h.x1) > Math.max(g.x0, h.x0) && (Math.abs(g.x1 - h.x1) <= 2 || Math.abs(g.x0 - h.x0) <= 2))) n++;
    }
    return n >= 2;
  };
  // 识别文字层：一行里有五六处宽空隙（符号说明 "1 ， 1 A ,1 B …" 每项之间 15–18pt），邻行的空隙难免有一处碰巧对上。
  // 表格的一行，宽空隙大都是栏间距、都对得上；所以要一半以上的宽空隙与邻行对齐才算
  const aligned = (i: number) => {
    const k = wide[i].filter((g) => alignedGap(i, g)).length;
    return ocrLayer ? k > 0 && 2 * k >= wide[i].length : k > 0;
  };
  const continues = (l: Line, n: Line | undefined): boolean => !!n && !labelHead(n) &&
    Math.abs(lineEm(n) - lineEm(l)) <= 0.15 * lineEm(l) && n.baseline > l.baseline && n.baseline - l.baseline <= 1.75 * lineEm(l) &&
    (Math.abs(n.x0 - l.x0) <= 3 || Math.abs(n.x0 - textStart(l)) <= 3);
  const body = lines.map((l, i) => l.x1 >= Math.min(edges[i], r.x1) - Math.max(2 * lineEm(l), 0.04 * (edges[i] - textStart(l))) && continues(l, lines[i + 1]));
  // 两端对齐的一行被撑开：一行只剩两三个词，词距被平均拉到二三十甚至五六十 pt，远超 3.5 个字宽，原来按制表间距处理——
  // 这一行单独成段、每个词前一个制表符，几行的 "No." 恰好都在行尾、又被当成对齐的制表栏；译文"分行⇥之⇥名称："按制表位
  // 散开，标签与它的填写线分在两段翻译（2026-12-10 会话 8949e9fb，Bank Leumi 销户指令）。撑开的原因有两种：
  //   - 下一行行首的长串放不进这一行（填写线的一串下划线："Name of Branch:" / "______ No. of Branch: ____"，
  //     "Type of Deposit Account:" / "______ Model"）；
  //   - 行尾是手动换行（Word 两端对齐的段落里，Shift+Enter 之前的一行也被拉满："transferee account:" / "If by the date …"，
  //     段末的 "be returned."）。
  // 判据：行尾到本栏右边界，各处词距相同（两端对齐平均分配；连打两个空格的地方正好是两倍）；并且下一行的第一个词按自然
  // 宽度放不进本行，或者这一行接着上一行写完一句话（上一行是排满的正文、停在句子中间，这一行与它同起点、隔一行距）。
  // 制表栏、并排的标签不满足：下一行的第一个词放得进去，上一行也不是停在句子中间的正文（价目表、签署栏的上一行同样隔着
  // 宽空隙）
  const leadW = (n: Line): number => {
    const s0 = n.spans[0];
    if (s0.overlay || s0.text.startsWith("_")) return firstWordWidth(n);
    // 下一行的第一个词：连着的几个片段算一个词（左引号单独成片的 "“termination"）；按字宽在片段里的占比算
    let w = 0;
    for (let k = 0; k < n.spans.length; k++) {
      const s = n.spans[k], p = n.spans[k - 1];
      if (p && (s.x0 - p.x1 > 0.3 || /\s$/.test(p.text) || /^\s/.test(s.text))) break;
      const tok = /^\S*/.exec(s.text)![0];
      if (!tok) break;
      if (tok.length === s.text.length) { w += s.x1 - s.x0; continue; }
      const all = measureWord(s.text, s.font, s.bold, s.italic, s.size), part = measureWord(tok, s.font, s.bold, s.italic, s.size);
      w += (s.x1 - s.x0) * (all && part ? part / all : tok.length / s.text.length);
      break;
    }
    return w || firstWordWidth(n);
  };
  const atEdge = (k: number) => Math.abs(lines[k].x1 - Math.min(edges[k], r.x1)) <= Math.max(1.5, 0.2 * lineEm(lines[k]));
  const sameLeft = (l: Line, p: Line) => {
    const h = hangStart(p);
    return Math.abs(l.x0 - p.x0) <= 3 || Math.abs(l.x0 - textStart(p)) <= 3 || (h !== null && Math.abs(l.x0 - h) <= Math.max(3, HANG_TOL * lineEm(l)));
  };
  const midSentence = (l: Line) => {
    const t = lineString(l);
    return !/[.;:!?。；：！？]["”’)]?$/.test(t) || /\b(?:No|no|NO|Nos|nos|e\.g|i\.e|etc|cf|vs|Art|art|Sec|sec|para|Para|Inc|Ltd|Co)\.$/.test(t);
  };
  const stretchedWrap = (i: number): boolean => {
    const l = lines[i], n = lines[i + 1], p = lines[i - 1];
    const em = lineEm(l);
    const edge = Math.min(edges[i], r.x1);
    if (!atEdge(i)) return false;
    // 行首的编号（"(d)⇥(i)⇥The Purchase Price …" 的两个编号）后面是制表间距，不算词距
    const words = l.spans.slice(leadLabels(l)).filter((s) => !s.img && s.text.trim());
    if (words.length < 2) return false;
    // 撑开的一行在一栏正文里：栏宽不到 15 个字宽的是表格的一格（招股书财务摘要表头 "RMB’000⇥RMB’000"，下一行 "(unaudited)"）
    if (edge - words[0].x0 < 15 * em) return false;
    const gs = words.slice(1).map((s, k) => s.x0 - words[k].x1);
    const lo = Math.min(...gs);
    if (lo <= 0) return false;
    // 各处词距是同一个值的一倍或两三倍（连打两个空格）
    const mult = gs.map((g) => Math.round(g / lo));
    if (gs.some((g, k) => mult[k] > 3 || Math.abs(g - mult[k] * lo) > Math.max(1, 0.08 * g))) return false;
    // 片段里自带的词距也该一样被撑开：一个片段里几个词按自然字距排着，片段之间却隔着一大截，是并排的两栏
    // （招股书时间表 "… allocations to be⇥11:00 p.m. on Wednesday, 9 December"，左边事项、右边时间），不是撑开的一行
    const sp = Math.min(...words.map((s) => s.spaceW ?? 0.25 * s.size));
    if (lo > 3 * sp && words.some((s) => {
      const k = s.text.trim().split(/\s+/).length - 1;
      return k > 0 && s.natural !== undefined && (s.x1 - s.x0) - s.natural < 0.5 * k * (lo - sp);
    })) return false;
    // 下一行的第一个词放不进来
    const hang = hangStart(l);
    if (n && !labelHead(n) && Math.abs(lineEm(n) - em) <= 0.15 * em && n.baseline > l.baseline && n.baseline - l.baseline <= 1.75 * em &&
      (n.x0 <= textStart(l) + 3 || (hang !== null && Math.abs(n.x0 - hang) <= Math.max(3, HANG_TOL * em)))) {
      const space = Math.min(...words.map((s) => s.spaceW ?? 0.25 * s.size));
      const natural = words.reduce((w, s) => w + (s.natural ?? s.x1 - s.x0), 0) + mult.reduce((a, b) => a + b, 0) * space;
      if (words[0].x0 + natural + space + leadW(n) > edge - 0.5) return true;
    }
    // 接着上一行写：上一行是排满的正文（没有宽空隙，或者自己也是撑开的正文）、至少三个词、停在句子中间
    return !!p && i > 0 && (!wide[i - 1].length || proseLines.has(p)) && atEdge(i - 1) && lineString(p).split(" ").length >= 3 && midSentence(p) &&
      Math.abs(lineEm(p) - em) <= 0.15 * em && l.baseline > p.baseline && l.baseline - p.baseline <= 1.75 * em && sameLeft(l, p);
  };
  lines.forEach((l, i) => {
    if (blocked[i]) return;
    if (wide[i].length && stretchedWrap(i)) { proseLines.add(l); return; }
    if (!wide[i].length || aligned(i)) return;
    const gaps = gapsOf(l).map((g) => g.x1 - g.x0);
    const max = Math.max(...gaps), em = lineEm(l);
    // 识别文字层（扫描件）：词距按识别框算，没认出的字（"Bu[ll]et"、"Se i tz"）留下空隙，宽的有三四个字宽；
    // 不与邻行对齐的空隙都是行内的字距、词距，不是制表位（2026-12-04 WO2017038541A1：引用文献、符号说明一行一段）
    // 冒号后只有一处宽空隙的是填写栏（"International Application Number:⇥PCT/…"，值靠右排），仍是制表位
    const field = wide[i].length === 1 && l.spans.some((sp, k) => k > 0 && sp.x0 - l.spans[k - 1].x1 > limit(l) && /[:：]\s*$/.test(l.spans[k - 1].text));
    if (ocrLayer && max <= 4 * em && !field) { proseLines.add(l); return; }
    // 两端对齐把一行的每处词距拉得一样宽（连打两个空格的地方宽一倍）；宽窄差两倍以上的是表格一行里的栏间距
    // （"Registration⇥Classes Registration Renewal"、"Customer⇥28/04/2025 4,640 No⇥Rolling"，2026-12-16 LTB-01 附表）。
    // 识别文字层的词距按识别框算，本来就参差，不看这一条
    const lo = Math.min(...gaps.filter((g) => g > 0));
    const even = ocrLayer || max <= 2.2 * lo;
    if (even && body[i] && gaps.length >= 3 && max <= 3.5 * em) { proseLines.add(l); return; }
    if (even && i > 0 && body[i - 1] && continues(lines[i - 1], l) && gaps.length >= 2 && max <= 2.5 * em) { proseLines.add(l); return; }
    const pos = gaps.filter((g) => g > 0).sort((a, b) => a - b);
    const med = pos.length ? pos[Math.floor(pos.length / 2)] : 0;
    const words = l.spans.slice(labelLead(l) ? 1 : 0).filter((s) => !s.img && s.text.trim());
    if (pos.length >= 4 && max <= 1.6 * med && max <= 3 * em && words.filter((s) => /\p{L}.*\p{L}/u.test(s.text)).length >= 0.6 * words.length) proseLines.add(l);
  });
}

function groupParagraphs(lines: Line[], r: Region, ctx?: Ctx): Array<{ lines: Line[]; edge: number }> {
  const paras: Line[][] = [];
  const paraEdge: number[] = [];
  // 每段续行的左边界：第一条按折行（或居中）接进来的行的起点。原来直接取第二行；按"句子没写完"接进来的分项行
  // （权利要求的各要素，比正文缩进一两个字）不算，否则它后面的折行回到正文左边界时对不上
  const contLeft: Array<number | null> = [];
  if (ocrLayer) for (const l of lines) joinSplitLabel(l);
  if (ctx?.mode === "flow") for (const l of lines) joinStyledLabel(l);
  const edges = localEdges(lines, r);
  markProseLines(lines, r, edges, ctx);
  const wraps = wrapEdges(lines, r, edges);
  // 这组行里占多数的字号（按字数）：只有正文字号的行才按"句子没写完"接到上一行（标题、题注另行判断）
  const bySize = new Map<number, number>();
  for (const l of lines) bySize.set(pitchKey(l.size), (bySize.get(pitchKey(l.size)) ?? 0) + lineChars(l));
  const bodySize = [...bySize.entries()].sort((x, y) => y[1] - x[1])[0]?.[0] ?? 0;
  lines.forEach((l, idx) => {
    const P = paras[paras.length - 1];
    if (P) {
      const a = P[P.length - 1];
      const gap = l.baseline - a.baseline;
      const pitch = P.length >= 2 ? P[P.length - 1].baseline - P[P.length - 2].baseline : 0;
      // 识别文字层里中日文字和西文混排的行（著录项目），行的字号按字数取、同一段各行忽大忽小：按行里最大的字号也算同一字号
      const sizeOk = Math.abs(l.size - a.size) <= 0.15 * a.size ||
        (ctx?.mode === "flow" && Math.abs(lineEm(l) - lineEm(a)) <= 0.15 * lineEm(a) && Math.abs(l.size - a.size) <= 0.35 * lineEm(a));
      // 行距上限：西文正文的行距约为字号的 1.2 倍，1.75 倍足以区分"段内换行"与"段间空行"；
      // 中文合同常用 1.5 倍 / 2 倍行距（基线间距是字号的 2.1–2.6 倍），按 1.75 倍判断会把每一行都切成一段。
      // 同字号的正文在全文中有一个占绝对多数的行距：不超过它（容差 6%）的都是段内换行
      const docPitch = ctx?.pitch?.get(pitchKey(a.size));
      const maxGap = Math.max(1.75 * Math.max(a.size, l.size), docPitch ? 1.06 * docPitch + 0.6 : 0);
      const gapOk = gap > 0.5 * a.size && gap <= maxGap && (!pitch || Math.abs(gap - pitch) <= 0.2 * pitch + 0.6);
      const firstText = l.spans[0].text.trim().split(/\s+/)[0] ?? "";
      // 新的条款 / 列表项（"1.2⇥…""(b)⇥…"）另起一段
      // 识别文字层：行首的 "G." "V." 和后面的姓连在同一个识别框里，或只隔一个普通空格（引用文献的作者名
      // "G. Vogiatzis"、"V. Ramesh"），不是列表编号；列表编号后面隔着制表间距
      const inBox = ocrLayer && /^[A-Za-z]\.$/.test(firstText) &&
        (l.spans[0].text.trim() !== firstText || (l.spans.length > 1 && l.spans[1].x0 - l.spans[0].x1 <= 0.6 * l.size) ||
          (/,$/.test(lineString(a)) && /^[A-Z]\.\s*[A-Z]/.test(lineString(l))));
      const startsBullet = ((BULLET.test(firstText) && l.spans.length > 1) || labelHead(l)) && !inBox && !longVowel(lineString(a), firstText);
      // 自动折行的判据：下一行的第一个词放不进上一行剩余的空间
      const edge = Math.max(wraps[idx - 1] ?? r.x1, a.x1);
      // 识别文字层（扫描件）：行的左右端按识别框算，同一段的满行右端参差近一个字宽（[0018]"…雲台3 0 _ 1乃至3" 止于 517.4，
      // 版心右界 526.2），下一行若以窄字（"0 _ N"、"2 の"）开头，按字宽看放得进上一行，一句话在行尾断成两段分别翻译
      // （2026-12-04 WO2017038541A1 100 页版：说明书里 100 多处）。到右界不足 1.2 个字宽、末尾不是句末标点或冒号的行是折行
      // （行尾带一个识别出的小图块的行会把右界撑出去一个字宽，所以按 1.5 个字宽）
      const ta = lineString(a), tl = lineString(l);
      const nearEdge = ocrLayer && a.x1 >= edge - 1.5 * lineEm(a);
      const ocrWrap = nearEdge && !/[。．.！!？?：:]$/.test(ta);
      // 行尾是画出来的填写线、一直画到右边的（"Name: ______"）：是一栏，不是折行，下一栏另起一段（填写线原来是段落边框，
      // 这样的几行本来就各是一段）
      const endsFill = (!!a.spans[a.spans.length - 1].fill && a.x1 >= edge - lineEm(a)) ||
        // 行尾是一串下划线（可能写着填好的值），下一行是另一个填写项的标签（"Foreign Currency Account No."、"Amount:"、
        // "Serial No.: ____"）：两项按两段排。两端对齐时标签行被撑满一行，原来按制表间距单独成段，现在按正文接排，
        // "Shekel Account No. ____" 与下一项 "Foreign Currency Account No." 连成一段、下一项的线又落到另一段（2026-12-10）
        (/_{3,}$/.test(ta) && /^[A-Z]/.test(tl) && (/(?::|\bNo\.?)$/.test(tl) || /(?::|\bNo\.?:?)\s*_{3,}/.test(tl)));
      const wrapped = (a.x1 + firstWordWidth(l) + 0.25 * a.size > edge - 0.5 || ocrWrap) && !endsFill;
      // 左边界的容差：识别框的左端也参差（续行从 113.8–117.6 起排，"N-D Image" 从 120 起排），以左括号开头的行，括号的
      // 笔画落在字框右半边，识别框还要再靠右半个字宽；上一行排到右界、句子没写完时，下一行只可能是续行，
      // 再放宽到 1.5 个字宽（符号说明的续行从 114–130 起排）。按 3pt 判断，续行被当成另一段的开头
      const leftTol = ocrLayer
        ? Math.max(3, (ocrWrap ? 1.5 : 0.7) * lineEm(l)) + (/^[(（「『【〔［[]/.test(tl) ? 0.5 * lineEm(l) : 0)
        : 3;
      const bodyLeft = contLeft[paras.length - 1] ?? null;
      // 首行以编号开头（悬挂缩进）：续行与编号后的正文对齐
      const aIsBullet = (BULLET.test(P[0].spans[0].text.trim()) && P[0].spans.length > 1) || labelLead(P[0], 0.1 * P[0].size);
      const leftOk = bodyLeft !== null
        ? Math.abs(l.x0 - bodyLeft) <= leftTol
        : l.x0 <= P[0].x0 + leftTol || (aIsBullet && Math.abs(l.x0 - P[0].spans[1].x0) <= leftTol) ||
          // 编号比悬挂缩进还宽（"10.12""72.152"）：首行正文被推到下一个制表位，续行仍从悬挂缩进处起排、落在编号下方
          (aIsBullet && l.x0 > P[0].x0 + 3 && l.x0 < P[0].spans[1].x0 - 3 && P[0].spans[0].x1 > l.x0 - 1) ||
          // 编号伸在左边距里、首行正文空一两个字起排（日文专利"[0006]本技術…"，2026-11-26 WO2017038541A1）：续行从正文
          // 左边界起排，落在编号和首行正文之间。原来每段的首行单独成段，余下的行另成一段
          (aIsBullet && l.x0 > P[0].spans[0].x1 + 3 && l.x0 < P[0].spans[1].x0 - 3 && P[0].spans[1].x0 - l.x0 <= 2.2 * P[0].size);
      // 条款号与首行正文只隔一个空格、在同一个片段里：续行与编号后的正文对齐（hangStart）。只认排满折行的首行——
      // 没排满的是标题（"8.2 Foreign Currency Deposit Accounts" 下面从同一处起排的正文另起一段）
      const hangOk = P.length === 1 && wrapped && (() => { const h = hangStart(P[0]); return h !== null && Math.abs(l.x0 - h) <= Math.max(leftTol, HANG_TOL * lineEm(l)); })();
      const centered = isCentered(a, r) && isCentered(l, r) && !hasBigGap(a) && !hasBigGap(l) && a.x1 + firstWordWidth(l) + 0.25 * a.size > r.x1 - (a.x0 - r.x0);
      // 折行后恰好以"[30]""(b)"开头的续行（高亮的占位符、行文中的列举自成一个文字片段）：后面只隔一个普通空格、
      // 行首与段落正文对齐，是上一行的延续，不是新的列表项（列表项的编号后是制表间距，或者编号伸出正文左边界）
      const inlineToken = startsBullet && l.spans.length > 1 && l.spans[1].x0 - l.spans[0].x1 <= 0.3 * l.size && (P.length >= 2 || aIsBullet) && wrapped && leftOk;
      // 左对齐（右边参差）的西文正文：区域右边界常比实际折行处更靠右（页眉页脚、页码伸到页边，文本框留有内边距），
      // 下一行的短词（and、of、the）看起来放得进上一行，按上面的判据会在句子中间断段。上一行占了大半行宽、
      // 停在词或逗号上（没有句末标点）、下一行接着是字母或数字、字体粗细不变，就是同一句话的折行
      // （标题等非正文字号的行、两行都居中的行另按原来的判据，不在此列）
      const runOn = !wrapped && leftOk && !hasBigGap(a, true) && pitchKey(a.size) === bodySize && !(isCentered(a, r) && isCentered(l, r)) &&
        continuesSentence(a, l, edge);
      // 目录（流式模式）：每条自成一段——上一行以引导点和页码结束就另起一段；条目的标题折成两行时（只有最后一行带引导点），
      // 前面的行接到这一条里
      const contents = ctx?.mode === "flow";
      if (contents && contentsLine(a)) { paras.push([l]); paraEdge.push(edges[idx]); contLeft.push(null); return; }
      if (contents && contentsLine(l) && !P.some(contentsLine) && sizeOk && gapOk && leftOk && !hasBigGap(a, true) && !isCentered(a, r)) {
        if (contLeft[paras.length - 1] === null) contLeft[paras.length - 1] = l.x0;
        P.push(l);
        paraEdge[paraEdge.length - 1] = Math.max(paraEdge[paraEdge.length - 1], edges[idx]);
        return;
      }
      // 单元格里引号还没闭合的词条（释义表的“Transaction / Documents”折成两行，词条格窄、下一个词看起来放得进上一行）：
      // 下一行是同一个词条，不另起一段（2026-12-02 释义表夹具；另起一段时词条被拆成两段分别翻译）
      const quoteOpen = !!r.cell && leftOk && !hasBigGap(a, true) && (() => {
        const t = P.map(lineString).join(" ");
        return (t.match(/[“「『]/g) ?? []).length > (t.match(/[”」』]/g) ?? []).length;
      })();
      // 一句话按要素分行排（日文专利的权利要求、"構成"：每个要素另起一行、缩进一两个字，"…取得部と、" / "前記時間情報が…"，
      // "…を備える" / "請求項1に記載の映像処理装置。"）：每行单独成段，译文按日文语序逐行译出，"还具备……" 在前、
      // "(1)至(9)中任一项所述的视频处理装置。" 在后（2026-12-04 WO2017038541A1 会话 10e5bfd1）。上一行以逗号结束，
      // 或以平假名结束（谓语、助词：句子没写完）而下一行写完这句（以句号结束），下一行从正文左边界到缩进三个字之间起排，
      // 就是同一句话，接进这一段；下一行以格助词（を、に、が、で、へ）开头的也是（"…処理部と" / "を備える" / "映像処理システム。"）。
      // 标题以名词结束、后面一行不会在同一行写完一句，不在此列
      const base = bodyLeft ?? (aIsBullet ? P[0].spans[1].x0 : P[0].x0);
      // 行首的 "(2)" 后面紧接 "に記載の""又は（5)""乃至（9)"：是引用前面的项（"(2)に記載の映像処理装置。"），不是新的一项
      const citesItem = startsBullet && /^[(（]\s*\d{1,3}\s*[)）]\s*(?:[\u3041-\u3096]|又\s*は|乃\s*至|及\s*び|若\s*し\s*く\s*は|並\s*び\s*に)/.test(tl);
      const element = ctx?.mode === "flow" && (!startsBullet || citesItem) && !hasBigGap(a, true) && CJK.test(ta.slice(-1)) &&
        (/[、，,]$/.test(ta) || (/[\u3041-\u3096]$/.test(ta) && (/[。．]$/.test(tl) || /^[をにがでへ]/.test(tl)))) &&
        l.x0 >= base - leftTol && l.x0 <= base + 3 * lineEm(l);
      // 识别文字层的日文段落中间，句号恰好落在行尾：日文的新段落缩进一字或带段落号，不缩进、排到右界的下一行是同一段
      // （"…順次取得される。" / "他のカメラ装置20についても同様"）
      const sentenceWrap = nearEdge && /[。．]$/.test(ta) && /[\u3041-\u30ff]/.test(ta) && !startsBullet && bodyLeft !== null &&
        Math.abs(l.x0 - bodyLeft) <= Math.max(3, 0.7 * lineEm(l));
      // 整行带下划线的标题（"5. Credit Balances in Current Accounts"，编号除外）下面接着不带下划线的正文：标题排得够长时，
      // 正文的第一个词放不进标题那一行，看起来像折行，标题与正文连成一段（2026-12-10 Bank Leumi 销户指令）
      const words = (x: Line) => x.spans.slice(leadLabels(x)).filter((sp) => !sp.overlay && !/^[_\s]*$/.test(sp.text) && !sp.img);
      const aw = words(a), lw = words(l);
      const underTitle = aw.length > 0 && aw.every((sp) => sp.underline) && lw.length > 0 && !lw[0].underline;
      // 加大行距的一段（流式模式）：协议开头带填写线的一段按两倍行距排（基线相距 27.5 pt，字号 10.5），每一行都超过行距上限，
      // 一句话断成五段，各自翻译（"本协议（"本协议"）于" / "____日，____，____（"生效日期"）由" / …，2026-12-07 保密协议）。
      // 行距不过三个字号、与本段已有的行距相同，上一行排满了没写完一句话、下一行接着写（也可以以填写线起头），是同一段
      // 本段只有一行时，它比下一行靠右的只能是首行缩进（不过栏宽的 15%）：缩进一栏里释义的末行（"…; and any entity"）下面
      // 空一行接着的正文不是它的续行
      const spaced = ctx?.mode === "flow" && !gapOk && sizeOk && wrapped && leftOk && !startsBullet && !hasBigGap(a, true) && !hasBigGap(l) && !underTitle &&
        gap > 0.5 * a.size && gap <= 3 * Math.max(a.size, l.size) && (!pitch || Math.abs(gap - pitch) <= 0.2 * pitch + 0.6) &&
        (P.length >= 2 || a.x0 - l.x0 <= 0.15 * (r.x1 - r.x0)) &&
        (continuesSentence(a, l, edge) || (/^_/.test(tl) && openEnded(a, edge) && a.spans[a.spans.length - 1].bold === l.spans[0].bold));
      // 填写项的标签单独占一行、下一行起头就是它的填写线（"Bank:" / "____ BANK OF CHINA …"，"Shekel Account No." /
      // "012-875-2-103333-3 ____"）：标签与线各成一段，照原样排两行。连成一段时，写在线上的值（账号、名称）里有空格和
      // 连字符，Word 在值中间折行，标签所在的第一行被两端对齐拉开（译文"谢 克 尔 账 户 编 号 ："排满一栏，2026-12-10）。
      // 只认段落的第一行、不长于 40 个字、以冒号或 "No." 结束、本身不带填写线的标签，下一行的线上写着值（没填的线是一串
      // 下划线，Word 不在中间折行，连成一段照原样排）
      const s0 = l.spans[0];
      const fieldLabel = P.length === 1 && ta.length <= 40 && !ta.includes("__") && /(?::|\bNo\.?:?)$/.test(ta) &&
        (!!s0.overlay || (/^_+$/.test(s0.text) && !!l.spans[1]?.overlay));
      if (fieldLabel) { paras.push([l]); paraEdge.push(edges[idx]); contLeft.push(null); return; }
      if (spaced) {
        if (contLeft[paras.length - 1] === null) contLeft[paras.length - 1] = l.x0;
        P.push(l);
        paraEdge[paraEdge.length - 1] = Math.max(paraEdge[paraEdge.length - 1], edges[idx]);
        return;
      }
      if (sizeOk && gapOk && (!startsBullet || inlineToken || element) && !hasBigGap(l) && !underTitle &&
        (((wrapped || runOn || quoteOpen || sentenceWrap) && leftOk && !hasBigGap(a, true)) || centered || element || (hangOk && !hasBigGap(a, true)))) {
        if (contLeft[paras.length - 1] === null && !(element && !((wrapped || runOn || quoteOpen) && leftOk) && !centered)) contLeft[paras.length - 1] = l.x0;
        P.push(l);
        paraEdge[paraEdge.length - 1] = Math.max(paraEdge[paraEdge.length - 1], edges[idx]);
        return;
      }
    }
    paras.push([l]);
    paraEdge.push(edges[idx]);
    contLeft.push(null);
  });
  return paras.map((lines, i) => ({ lines, edge: paraEdge[i] }));
}

/**
 * 行内公式图片放进固定行距的一行：Word 的固定行距中基线以上约"行距 − 下沉"、以下约下沉（≈0.21 字号），
 * 超出的部分会被裁掉，改"最小值"又会撑高行、把栏挤出页面。
 *   - 总高度不超过行距：只调整升降（偏移通常不到 1pt），整图落进行框；
 *   - 略高于行距（≤1.6 倍，如带上下限的求和号）：等比缩小到正好放下；
 *   - 更高的：可编辑排版保持原尺寸（段落改用"最小值"行距）；逐行一致模式也缩放（不能撑高行）。
 */
function fitInline(img: ImageBox, l: Line, lineHeight: number, mode: LayoutMode): { imgLower: number; imgScale?: number } {
  const h = img.y1 - img.y0, lower = img.y1 - l.baseline;
  const d = 0.21 * l.size, L = lineHeight;
  const place = (hh: number, low: number) => Math.min(Math.max(low, hh - (L - d) + 0.15), d - 0.15);
  if (h <= L - 0.3) return { imgLower: place(h, lower) };
  // 逐行一致模式：行、栏、页与原文一一对应，任何一行被撑高都会把栏底的行挤到下一栏 / 下一页，一律缩放
  if (h <= 1.6 * L || mode === "exact") {
    const k = (L - 0.3) / h;
    return { imgLower: place(h * k, lower * k), imgScale: k };
  }
  return { imgLower: lower };
}

/** 换行、制表符等控制 run 的格式：不带行内图片 */
const plainFmt = (f: Omit<Run, "text" | "tab">): Omit<Run, "text" | "tab"> => { const { img: _i, imgLower: _l, imgScale: _s, ...rest } = f; return rest; };

/**
 * 当前排的这一页的文字层是不是扫描件的识别结果（字画在扫描图上：WIPO 公开文本、带识别层的扫描件）。识别文字的字号按字种给
 * （日文 8.4 pt、西文 6.5 pt），基线随字框上下抖动 0.5–1 pt：按原来的条件（比本行小、基线低 0.08 个字号），首页著录项目里
 * 28 处被写成下标——INID 代码 "(51)""(22)"、日期 "2016年8月23日" 的数字、门牌号（2026-11-28 WO2017038541A1）
 */
let ocrLayer = false;
/**
 * 当前排的这一页按页面坐标定位的图片，以及逐页保留排版下垫在文字下面的扫描图上剩下的墨迹块（没认出的字）：
 * markProseLines 里放着它们的空隙不是词距
 */
/** 当前排的这一页是逐页保留排版下的扫描表单页（见 markProseLines） */
let formScanPage = false;
let pageImages: Array<{ x0: number; y0: number; x1: number; y1: number }> = [];

function spanFormat(s: Span, lineSize: number, lineBaseline: number): Omit<Run, "text" | "tab"> {
  let vertAlign: Run["vertAlign"];
  let size = s.size;
  if (s.size < 0.85 * lineSize) {
    // 识别文字层：只有很短（不超过 3 个字）、比本行小得多（不到 0.75）、基线偏开四分之一个字号以上的才是上下标（脚注号、"10³"）
    const shift = ocrLayer ? 0.25 : 0;
    const ok = !ocrLayer || (s.text.replace(/\s/g, "").length <= 3 && s.size < 0.75 * lineSize);
    if (ok && s.baseline < lineBaseline - Math.max(0.12, shift) * lineSize) vertAlign = "superscript";
    else if (ok && s.baseline > lineBaseline + Math.max(0.08, shift) * lineSize) vertAlign = "subscript";
    if (vertAlign) size = Math.max(s.size / 0.66, s.size);
  }
  if (s.img) return { font: s.font, size: lineSize, bold: false, italic: false, color: s.color, img: s.img, imgLower: s.img.y1 - lineBaseline };
  return { font: s.font, size, bold: s.bold, italic: s.italic, color: s.color, underline: s.underline, strike: s.strike, vertAlign, smallCaps: s.smallCaps, tracking: s.tracking, shade: s.bg };
}

const sameFmt = (a: Run, b: Omit<Run, "text" | "tab">) =>
  !a.tab && !a.br && !a.img && !b.img && a.font === b.font && a.size === b.size && a.bold === b.bold && a.italic === b.italic && a.color === b.color && !!a.underline === !!b.underline && !!a.strike === !!b.strike && a.vertAlign === b.vertAlign && !!a.smallCaps === !!b.smallCaps && a.tracking === b.tracking && a.shade === b.shade;

function pushText(runs: Run[], text: string, fmt: Omit<Run, "text" | "tab">) {
  if (fmt.img) {
    // 行内图片：前面的空格单独成一段文字，图片自成一个 run
    const lead = /^\s+/.exec(text)?.[0];
    if (lead) pushText(runs, lead, plainFmt(fmt));
    runs.push({ text: "\uFFFC", ...fmt });
    return;
  }
  const last = runs[runs.length - 1];
  if (last && sameFmt(last, fmt)) last.text += text;
  else runs.push({ text, ...fmt });
}

/**
 * 行的实测：实际宽度、自然宽度（PDF 原字体的字宽 + 词间空格），以及在 Word 目标字体中的宽度
 * （字体被替换时两者不同，例如 Computer Modern → Times New Roman）。跳过行首带制表间距的列表符号。
 */
function lineMeasure(l: Line): { actual: number; natural: number; word: number; chars: number } | null {
  let spans = l.spans;
  if (spans.length > 1 && (BULLET.test(spans[0].text.trim()) || labelHead(l)) && spans[1].x0 - spans[0].x1 > 0.45 * l.size) spans = spans.slice(1);
  if (spans.some((s) => !s.natural)) return null;
  let natural = 0, word = 0, chars = 0, tabGaps = 0, reach = -Infinity;
  spans.forEach((s, i) => {
    natural += s.natural!;
    word += s.wordW ?? s.natural!;
    chars += s.text.length;
    const before = reach;
    reach = Math.max(reach, s.x1);
    if (i > 0) {
      const gap = s.x0 - spans[i - 1].x1;
      // 制表间距（并排的几位作者的邮箱、"公式 … 编号"）不是字距：不计入实际宽度，否则整行被算成"加宽"，
      // 每个字都被加上字符间距、在 Word 里变宽后互相挤到下一行。
      // 以此前所有文字的最右端为准：与前文重叠的符号（伸进上一行的根号）后面不算空隙
      const open = s.x0 - before;
      if (open > Math.max(1.2 * l.size, 12) && !proseLines.has(l)) { tabGaps += open; return; }
      if (gap > 0.1 * s.size && !/\s$/.test(spans[i - 1].text) && !/^\s/.test(s.text)) {
        natural += Math.min(s.spaceW ?? 0.25 * s.size, spans[i - 1].spaceW ?? 0.25 * s.size);
        word += Math.min(s.wordSpaceW ?? s.spaceW ?? 0.25 * s.size, spans[i - 1].wordSpaceW ?? spans[i - 1].spaceW ?? 0.25 * s.size);
        chars++;
      }
    }
  });
  return { actual: spans[spans.length - 1].x1 - spans[0].x0 - tabGaps, natural, word, chars };
}

/** 行被拉伸的程度：实际宽度 / 自然宽度（无法测量时为 null） */
function stretch(l: Line): number | null {
  const m = lineMeasure(l);
  return m && m.natural > 0 ? m.actual / m.natural : null;
}

/**
 * 两端对齐判断：只在有正面证据时判定——非末行被明显拉宽（实测字宽），
 * 或者（无法测量时）至少 3 行非末行落在同一右边界上。避免把两行标题误判成两端对齐而被拉散。
 */
function isJustified(lines: Line[], paraRight: number): boolean {
  const body = lines.slice(0, -1);
  // 被拉开的识别文字行：行尾按替代字体的字宽算，参差一两个字宽
  const tol = lines.some((l) => proseLines.has(l)) ? Math.max(1.5, 2 * lineEm(lines[0])) : 1.5;
  const atEdge = body.filter((l) => Math.abs(paraRight - l.x1) <= tol);
  if (atEdge.length < Math.max(1, body.length * 0.8)) return false;
  // 非两端对齐的行，实测宽度与自然宽度一致（±0.1%）；两端对齐的行会被拉宽，或被压缩词间距（Word 2013+ / LibreOffice 的智能两端对齐）
  const ratios = atEdge.map(stretch).filter((r): r is number => r !== null);
  if (ratios.length) return median(ratios.map((r) => Math.abs(r - 1))) >= 0.006;
  return atEdge.length >= 3;
}

export type LayoutMode = "exact" | "flow";

interface Ctx {
  mode: LayoutMode;
  /** 字符间距样本：字体键 → 每字符的宽度差（pt） */
  spacing: Map<string, number[]>;
  /** 全文的单词表 / 带连字符的写法：流式模式下判断行尾连字符是否为排版断词 */
  words: Set<string>;
  hyphenated: Set<string>;
  counts: Map<string, number>;
  /** 去掉的排版断词连字符（计入完整性校验） */
  softHyphens: number;
  /** 改成制表位前导符的目录引导点（计入完整性校验） */
  leaders?: string;
  /** 全文各字号正文的主流行距（基线间距，pt）：判断段内换行的上限 */
  pitch?: Map<number, number>;
  /** 逐行一致模式：本页页首锚点段落上的文本框（排不进文字流原位置的行放在这里） */
  boxes?: NonNullable<Para["textBoxes"]>;
  /** 版心（全部内容的边界）与正文栏（正文满行的主流左右边界）：版心被个别超宽的表格、页码撑宽时，
   *  居中、右对齐按正文栏判断（见 textColumn） */
  body?: Region;
  col?: Region;
  /** 本页一组共用一条中轴的单行（封面的标题、当事人、日期）：行 → 中轴横坐标（见 centeredStacks） */
  axes?: Map<Line, number>;
  /** 与上一段或下一段相邻的行同一起点的单行（一栏文字里自成一段的末行、地址行）：不按正文栏判断居中 */
  flush?: Set<Line>;
}

const pitchKey = (size: number) => Math.round(size * 2) / 2;

/**
 * 全文各字号正文的主流行距：每一行与它正下方（横向重叠、同字号）最近一行的基线间距，取占多数的值。
 * 多栏文档左右栏的行横向不重叠，不会互相配对；段间距、标题前后的空白是少数，不影响众数
 */
function dominantPitch(pages: Line[][]): Map<number, number> {
  const samples = new Map<number, number[]>();
  for (const ls of pages) {
    const sorted = [...ls].sort((a, b) => a.baseline - b.baseline);
    sorted.forEach((a, i) => {
      if (a.x1 - a.x0 < 6 * a.size) return;
      for (let j = i + 1; j < sorted.length; j++) {
        const b = sorted[j];
        const d = b.baseline - a.baseline;
        if (d > 3.5 * a.size) break;
        if (Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0) < 0.5 * Math.min(a.x1 - a.x0, b.x1 - b.x0)) continue;
        if (Math.abs(a.size - b.size) <= 0.15 * a.size && d >= 0.9 * a.size) {
          const k = pitchKey(a.size);
          if (!samples.has(k)) samples.set(k, []);
          samples.get(k)!.push(d);
        }
        break;
      }
    });
  }
  const out = new Map<number, number>();
  for (const [k, ds] of samples) {
    if (ds.length < 8) continue;
    const bins = new Map<number, number>();
    for (const d of ds) { const b = Math.round(d * 2) / 2; bins.set(b, (bins.get(b) ?? 0) + 1); }
    const score = (b: number) => (bins.get(b) ?? 0) + (bins.get(b - 0.5) ?? 0) + (bins.get(b + 0.5) ?? 0);
    const best = [...bins.keys()].sort((x, y) => score(y) - score(x) || x - y)[0];
    if (score(best) < 0.4 * ds.length) continue;
    out.set(k, median(ds.filter((d) => Math.abs(d - best) <= 0.75)));
  }
  return out;
}

const fontKey = (f: { font: string; size: number; bold: boolean; italic: boolean }) => `${f.font}|${f.size}|${f.bold ? 1 : 0}|${f.italic ? 1 : 0}`;

/** 行 → 段落属性（对齐、缩进、行距、制表位、文字 run） */
function buildPara(lines: Line[], r: Region, blockEdge: number, ctx: Ctx): Para {
  const W = r.x1 - r.x0;
  const first = lines[0];
  const size = median(lines.map((l) => l.size));
  const pitch = lines.length >= 2 ? median(lines.slice(1).map((l, i) => l.baseline - lines[i].baseline)) : 0;
  // 多行段落：行距就是 PDF 实测的基线间距；单行：按字号的常规单倍行距。
  // 单行按本行最大的字号算（著录项目里编号 8.5 pt、内容 6.5 pt 混排）：按中位字号算的行高放不下大字，
  // 只能写成"最小值"行距，排版时行高按字体实际高度撑开（CJK 回退字体更高），一行行累积下移，压到底图里的横线
  const big = lines.length === 1 ? Math.max(size, ...first.spans.filter((s) => s.text.trim() && !s.img).map((s) => s.size)) : size;
  const lineHeight = pitch || big * 1.17;

  let align: Para["align"] = "left";
  // 段落自身的右边界（缩进的段落如摘要，右边界在版心之内）
  const paraRight = lines.length >= 2 ? edgeOf(lines.slice(0, -1).map((l) => l.x1), "max") : first.x1;
  // 顺序：居中 → 两端对齐 → 右对齐。图片旁边的两端对齐文字左边齐、右边也齐，不能误判成右对齐；
  // 真正的右对齐多行文字左边参差不齐
  const leftSpread = Math.max(...lines.map((l) => l.x0)) - Math.min(...lines.map((l) => l.x0));
  // 多行居中（论文标题等）：各行中心重合、起点各不相同。不依赖版心——版心可能被页码等撑宽，标题是相对正文居中的；
  // 两端对齐的段落各行起点相同（首行缩进的那一行中心偏开），左对齐的参差段落起点也相同
  const centers = lines.map((l) => (l.x0 + l.x1) / 2);
  const cMean = centers.reduce((a, b) => a + b, 0) / Math.max(1, centers.length);
  const centeredBlock = lines.length >= 2 && centers.every((c) => Math.abs(c - cMean) <= 2) &&
    Math.max(...lines.map((l) => l.x0)) - Math.min(...lines.map((l) => l.x0)) > 3;
  // 各行起点相同的多行文字是一栏正文，不是居中：版心常被首页著录项目、表格撑得比正文宽，正文满行恰好左右留白相近时
  // 会被当成居中（2026-11-26 WO2017038541A1：全书 57 段正文居中，译文换行后整段居中排）。单独一行满到所在文字块
  // 右边界（附近 3 行以上同起点、同右界）的，也是正文
  const columnText = lines.length >= 2 ? leftSpread <= 3 : blockEdge < r.x1 - 1 && Math.abs(first.x1 - blockEdge) <= 1.5 && first.x1 - first.x0 > 0.6 * W;
  // 版心被撑宽时也按正文栏判断居中、靠右（见 textColumn）；一页上共用中轴的一组单行是居中的（见 centeredStacks）。
  // 正文栏的边界就是正文满行的边界，真正居中的行两侧留白相差不到 2 pt；容差放宽到版心那样，缩进一栏里碰巧两侧
  // 留白相近的末行（定义条款“and the Restated M&A;”，相差 3.7 pt）、地址行（“Central, Hong Kong”，相差 10 pt）
  // 会被当成居中。靠右只认短行（“Execution Copy”、日期），缩进一栏里排满到右界的一行不是靠右
  const col = ctx.col && ctx.body && Math.abs(r.x0 - ctx.body.x0) < 0.5 && Math.abs(r.x1 - ctx.body.x1) < 0.5 ? ctx.col : undefined;
  const colW = col ? col.x1 - col.x0 : 0;
  // 与相邻一段同起点的单行（见 flushLines）不算居中；按正文栏判断时，以分号、逗号、冒号结尾的行是一句话的中间
  // （跨页接排的末行“and the Restated M&A;”），也不算
  const centredIn = (l: Line) => !ctx.flush?.has(l) && (isCentered(l, r) ||
    (!!col && !/[;,:；，：]\s*$/.test(l.spans.map((sp) => sp.text).join("")) && l.x0 - col.x0 > Math.max(4, 0.04 * colW) &&
      Math.abs((l.x0 - col.x0) - (col.x1 - l.x1)) <= 2));
  const rightIn = (l: Line) => isRight(l, r) || (!!col && isRight(l, col) && l.x1 - l.x0 < 0.5 * colW);
  const stacked = !!ctx.axes && lines.every((l) => ctx.axes!.has(l));
  if (((lines.every(centredIn) && !columnText) || centeredBlock || stacked) && !lines.some((l) => hasBigGap(l))) align = "center";
  else if (lines.length >= 2 && isJustified(lines, paraRight)) align = "both";
  else if (lines.every(rightIn) && !lines.some((l) => hasBigGap(l)) && (lines.length === 1 || leftSpread > 3)) align = "right";

  let indLeft = 0, firstLine = 0, indRight = 0;
  const tabs: TabStop[] = [];
  const runs: Run[] = [];

  if (align === "left" || align === "both") {
    const bulletHang = (BULLET.test(first.spans[0].text.trim()) || labelHead(first)) && first.spans.length > 1 && first.spans[1].x0 - first.spans[0].x1 > Math.max(0.45 * size, 2 * (first.spans[0].spaceW ?? 0.25 * size));
    const bodyX = lines.length >= 2 ? lines[1].x0 : bulletHang ? first.spans[1].x0 : first.x0;
    indLeft = Math.max(0, bodyX - r.x0);
    firstLine = first.x0 - r.x0 - indLeft;
    // 右缩进：段落所在文字块有自己的右边界（缩进的摘要等）时，用这条边界；普通段落以区域右边界为准
    // 逐行一致模式下，非两端对齐的段落行尾已固定，不需要右缩进（留出余量防止意外折行）
    const edge = align === "both" ? Math.max(paraRight, blockEdge) : blockEdge;
    if (lines.length >= 2 && edge < r.x1 - Math.max(3 * size, 0.08 * W) && (ctx.mode === "flow" || align === "both")) indRight = Math.max(0, r.x1 - edge - 0.3);
  } else if (align === "right") {
    indRight = Math.max(r.cell ? -(r.overhang ?? 0) : 0, r.x1 - Math.max(...lines.map((l) => l.x1)));
  } else if (r.cell && r.overhang && ctx.mode === "exact") {
    // 居中：两侧对称地伸入边距，居中位置不变
    indLeft = indRight = -r.overhang;
  } else if (align === "center" && !r.cell) {
    // 居中的中轴落在原文各行的中心：中轴偏离区域中线时（版心被撑宽、封面另设页边距），一侧加缩进把中线移过去，
    // 译文变长变短都绕原来的中轴居中。缩进后放不下原文最宽的一行时不移
    const shift = cMean - (r.x0 + r.x1) / 2;
    const widest = Math.max(...lines.map((l) => l.x1 - l.x0));
    if (Math.abs(shift) > 1 && W - 2 * Math.abs(shift) >= widest + 2) {
      if (shift > 0) indLeft = 2 * shift;
      else indRight = -2 * shift;
    }
  }
  // 逐行一致模式：行尾已由换行符固定，左对齐段落向右留出越界余量不会改变排版，只会防止因字宽差异导致的意外折行
  if (ctx.mode === "exact" && align === "left" && r.overhang && indRight === 0) indRight = -r.overhang;
  // 悬挂缩进的条款（"1.2⇥正文…"，续行与正文对齐）：编号后写制表符，由悬挂缩进的位置对齐，
  // 不另设制表位（另设制表位的段落跨页时不能与下一页的续段合并）；改写编号、正文后对齐也不会乱
  // 表单页的文本框没有缩进和制表位（lineBoxes 清掉）：框里开头的 "[0011]"、"*" 不按悬挂编号加制表符，否则制表符跳到 Word
  // 默认制表位（"[0011]⇥to [0025]"、"*⇥引用文献"，2026-11-29 WO2017038541A1 检索报告）
  const hangTab = !formBoxLines.has(first) && (align === "left" || align === "both") && labelLead(first, 0.1 * size) && firstLine < -0.5 &&
    (Math.abs(first.spans[1].x0 - (r.x0 + indLeft)) <= 2 || (lines.length >= 2 && first.spans[0].x1 > r.x0 + indLeft - 1 && first.spans[1].x0 > r.x0 + indLeft));

  let labelTab = false;
  const lineRanges: Array<{ line: Line; start: number; end: number }> = [];
  lines.forEach((l, li) => {
    if (li > 0) {
      const prev = runs[runs.length - 1];
      if (ctx.mode === "exact") {
        if (prev && !prev.tab) prev.text = prev.text.replace(/\s+$/, "");
        runs.push({ text: "", br: true, ...plainFmt(spanFormat(lines[li - 1].spans[lines[li - 1].spans.length - 1], lines[li - 1].size, lines[li - 1].baseline)) });
      } else {
        if (prev && !prev.tab) prev.text = prev.text.replace(/\s+$/, "");
        const prevCh = prev?.text.slice(-1) ?? "";
        const nextText = l.spans[0].text.trimStart();
        const nextCh = nextText[0] ?? "";
        if (prev && !prev.tab && /[A-Za-z]-$/.test(prev.text) && /^[A-Za-z]/.test(nextText) && isSoftHyphen(prev.text.slice(0, -1), nextText, ctx.words, ctx.hyphenated, ctx.counts)) {
          // 排版断词（"sharp-" + "ness"）：去掉连字符直接相连，重新排版后不会在行中出现多余的连字符
          prev.text = prev.text.slice(0, -1);
          ctx.softHyphens++;
        } else if (prev && !prev.tab && prevCh !== "-" && prevCh !== "‐" && !CJK.test(prevCh) && !CJK.test(nextCh)) prev.text += " ";
      }
    }
    // 字符间距采样：未被两端对齐拉伸的行（左对齐段落的每行、两端对齐段落的末行）
    if (align !== "both" || li === lines.length - 1) {
      for (const sp of l.spans) {
        if (!sp.natural || sp.text.length < 6) continue;
        const ratio = (sp.x1 - sp.x0) / sp.natural;
        if (ratio < 0.85 || ratio > 1.15) continue;
        const k = fontKey(sp);
        if (!ctx.spacing.has(k)) ctx.spacing.set(k, []);
        ctx.spacing.get(k)!.push(((sp.x1 - sp.x0) - sp.natural) / sp.text.length);
      }
    }
    const lineStart = runs.length;
    l.spans.forEach((s, si) => {
      const fmt = spanFormat(s, l.size, l.baseline);
      if (s.img) Object.assign(fmt, fitInline(s.img, l, lineHeight, ctx.mode));
      let text = li === 0 && si === 0 ? s.text.replace(/^\s+/, "") : s.text;
      if (li === 0 && si === 1 && hangTab) {
        const last = runs[runs.length - 1];
        if (last && !last.tab) last.text = last.text.replace(/\s+$/, "");
        // 编号比悬挂缩进宽：原文正文被推到了后面的制表位，按原位置设一个制表位（Word 默认制表位的间隔与原文不一定相同）
        if (Math.abs(s.x0 - (r.x0 + indLeft)) > 2) {
          const pos = Math.round((s.x0 - r.x0) * 20) / 20;
          if (!tabs.some((t) => Math.abs(t.pos - pos) < 1)) tabs.push({ pos, align: "left" });
          labelTab = true;
        }
        runs.push({ text: "", tab: true, ...plainFmt(fmt), underline: undefined, strike: undefined, shade: undefined });
        text = text.replace(/^\s+/, "");
      } else if (si > 0) {
        const p = l.spans[si - 1];
        const gap = s.x0 - p.x1;
        const leftAligned = align === "left" || align === "both";
        if (leftAligned && gap > Math.max(1.2 * l.size, 12) && !proseLines.has(l)) {
          // 大间距 → 制表符，制表位就是原文字的横坐标；
          // 最后一段顶到右边界（公式编号"(1)"、页码等）→ 右对齐制表位，放在段尾的位置，
          // 不受字宽差异影响，永远不会被挤到下一行
          // 多行段落首行的末一段是正文的开头，两端对齐把它撑到了右边界，不是顶到右边的编号：条款编号后的正文（"1.⇥The Parties
          // shall …"）设成右对齐制表位，Word 把制表符一直推到行尾，编号与正文之间时而一大截、时而没有（2026-12-07 保密协议）
          const isLastSeg = !l.spans.slice(si + 1).some((o, k) => o.x0 - l.spans[si + k].x1 > Math.max(1.2 * l.size, 12));
          const bodyStart = lines.length > 1 && li === 0;
          // 画到右边的填写线（"Title:⇥______"）照样从线的起点排，与上一行"Name: ______"的线一样
          // 最后一段是一句正文（扫描件 "(57)⇥Abstract:⇥[Th]e present technology pertains to a video"，"Th" 只在图里）：从原位置
          // 左对齐排起。设成右对齐制表位时，Word 里正文比原文窄一点，整段就被推到右边，"Th" 与 "e present" 之间空出一大截
          // （2026-12-16 WO2017038541A1 首页）
          // 只看占了大半行、四个词以上的末段；靠右的时间、金额、编号（"11:00 p.m. on Wednesday, 9 December"）仍右对齐，不会被挤到下一行
          const tailWords = l.spans.slice(si).map((o) => o.text).join(" ").trim().split(/\s+/).length;
          const prose = tailWords >= 4 && l.x1 - s.x0 > 0.5 * (r.x1 - r.x0);
          const tab: TabStop = isLastSeg && !bodyStart && !s.fill && r.x1 - l.x1 <= 3 && !r.cell && !prose
            ? { pos: Math.round((Math.min(l.x1, r.x1) - r.x0) * 20) / 20, align: "right" }
            : { pos: Math.round((s.x0 - r.x0) * 20) / 20, align: "left" };
          if (!tabs.some((t) => Math.abs(t.pos - tab.pos) < 1)) tabs.push(tab);
          const last = runs[runs.length - 1];
          if (last) last.text = last.text.replace(/\s+$/, "");
          // 制表符只在前后文字都带下划线 / 删除线时才带（同一条线从前一段文字延续到后一段），否则空白处会多出一条线
          runs.push({ text: "", tab: true, ...plainFmt(fmt), underline: fmt.underline && p.underline, strike: fmt.strike && p.strike, shade: fmt.shade && fmt.shade === p.bg ? fmt.shade : undefined });
          text = text.replace(/^\s+/, "");
        } else if (gap > 0.18 * l.size && !/\s$/.test(runs[runs.length - 1]?.text ?? "") && !/^\s/.test(text)) {
          const pc = p.text.slice(-1), nc = text[0] ?? "";
          // 两端对齐撑开的中日文行（markProseLines 认作正文的）：字与字之间的空白是对齐摊上的，不加空格（"转入 账户："）
          if (!(CJK.test(pc) && CJK.test(nc)) || (gap > 0.6 * l.size && !proseLines.has(l))) {
            const prevRun = runs[runs.length - 1];
            if (prevRun && !prevRun.tab && !prevRun.br && !prevRun.img && (prevRun.shade ?? "") !== (fmt.shade ?? "") && fmt.shade) prevRun.text += " ";
            else text = " " + text;
          }
        } else if (gap < 0.05 * l.size && /\s$/.test(runs[runs.length - 1]?.text ?? "") && /^\s/.test(text)) {
          text = text.replace(/^\s+/, "");
        }
      }
      if (text) pushText(runs, text, fmt);
    });
    if (ctx.mode === "exact") lineRanges.push({ line: l, start: lineStart, end: runs.length });
    if (ctx.mode === "exact") {
      const m = lineMeasure(l);
      if (m && m.natural > 0 && m.actual / m.natural < 0.998) {
        const delta = (m.actual - m.natural) / Math.max(1, m.chars);
        const d = Math.floor(delta * 20) / 20;
        for (const r of runs.slice(lineStart)) if (!r.tab && !r.br) r.lineSpacing = d;
      }
    }
  });
  if (runs.length) {
    const last = runs[runs.length - 1];
    if (!last.tab) last.text = last.text.replace(/\s+$/, "");
  }
  // 本段的字符间距：取未被两端对齐拉伸的行（左对齐段落的全部行、两端对齐段落的末行）实测
  const plain = align === "both" ? lines.slice(-1) : lines;
  let dw = 0, dc = 0;
  for (const l of plain) {
    const m = lineMeasure(l);
    if (!m || m.natural <= 0) continue;
    const ratio = m.actual / m.natural;
    if (ratio < 0.85 || ratio > 1.15) continue;
    dw += m.actual - m.natural;
    dc += m.chars;
  }
  if (dc >= 12) {
    const d = Math.round((dw / dc) * 20) / 20;
    for (const r of runs) if (!r.tab && !r.br) r.paraSpacing = d;
  }

  // 每行的可用宽度（区域宽度减去缩进；首行另计首行缩进/悬挂）
  const lineFits: NonNullable<Para["lineFits"]> = [];
  if (ctx.mode === "exact" && (!tabs.length || labelTab) && align !== "center") {
    lineRanges.forEach(({ line, start, end }, i) => {
      const m = lineMeasure(line);
      if (!m) return;
      const bulletSkipped = line.spans.length > 1 && (BULLET.test(line.spans[0].text.trim()) || labelHead(line)) && (line.spans[1].x0 - line.spans[0].x1 > 0.45 * line.size || (i === 0 && hangTab));
      const startX = i === 0 && labelTab ? r.x0 + tabs[0].pos : r.x0 + indLeft + (i === 0 && !bulletSkipped ? firstLine : 0);
      // 不折行校验按 Word 目标字体的字宽计算
      lineFits.push({ start, end, natural: m.word, chars: m.chars, avail: r.x1 - indRight - startX });
    });
  }
  // 单行且带制表位的段落（如"居中的公式 + 右端编号"）：起始缩进也改成制表位、缩进归零。
  // Word 的制表位从版心左边算起，而部分预览器从缩进处算起，统一成"无缩进 + 制表位"后各处一致
  if (lines.length === 1 && tabs.length && align === "left" && indLeft + firstLine > 0.5) {
    const lead = Math.round((indLeft + firstLine) * 20) / 20;
    if (!tabs.some((t) => Math.abs(t.pos - lead) < 1) && tabs.every((t) => t.pos > lead)) {
      tabs.push({ pos: lead, align: "left" });
      // 编号后的制表符原本停在悬挂缩进处（没有另设制表位）：缩进归零后这个位置要补成制表位，
      // 否则编号后的文字跳到行尾的右对齐制表位上，最后一段被挤到下一行
      const hang = Math.round(indLeft * 20) / 20;
      if (hangTab && !labelTab && !tabs.some((t) => Math.abs(t.pos - hang) < 1)) tabs.push({ pos: hang, align: "left" });
      runs.unshift({ text: "", tab: true, ...plainFmt(spanFormat(first.spans[0], first.size, first.baseline)), underline: undefined, strike: undefined });
      lineFits.forEach((f) => { f.start++; f.end++; });
      indLeft = 0; firstLine = 0;
    }
  }
  const lastLine = lines[lines.length - 1];
  // 目录的一条（2026-11-27 APA：每条都排满到右边界，整章的条目被当成一段正文的折行并成一段，译文里引导点丢掉、
  // 页码贴在标题后面）：groupParagraphs 已让每条自成一段，这里把引导点改成带前导符的右对齐制表位
  if (ctx.mode === "flow" && (align === "left" || align === "both") && contentsLine(lastLine)) {
    const dots = contentsTab(runs, tabs, Math.round((Math.min(lastLine.x1, r.x1) - r.x0) * 20) / 20);
    if (dots !== null) { align = "left"; ctx.leaders = (ctx.leaders ?? "") + dots; }
  }
  const kept = runs.map((x) => x.tab || x.br || !!x.text);
  // run 过滤后下标会变化：换算成过滤后的下标
  const remap = (k: number) => kept.slice(0, k).filter(Boolean).length;
  // 末行排满：版心被页码、签字栏等撑宽时（Series B 认购协议：版心右界 556 pt，正文满行都止于 525.5 pt），文字块的
  // 右边缘也随之偏右，末行停在正文右界的段落被当成没排满，跨页的条款在页首断成两段、分开翻译（2026-11-30
  // 案例 10：12 处）。所以末行到达正文栏右界（textColumn），或两端对齐的段落末行与本段其余各行同一右界，也算排满
  const fullEdge = Math.min(r.x1, blockEdge > r.x0 ? blockEdge : r.x1);
  const atColumnEdge = !!col && Math.abs(col.x1 - lastLine.x1) <= Math.max(3, 0.01 * colW);
  const atOwnEdge = align === "both" && lines.length >= 2 && Math.abs(paraRight - lastLine.x1) <= Math.max(1.5, 0.004 * W);
  return {
    // 末行排满到右边界：以文字块自己的右边缘为准（版心可能被页码等撑宽，比正文的右边缘更靠右）
    // 左对齐的西文段落末行停在句子中间（没有句末标点、占了大半行宽）：下一页 / 下一栏接着写，也算排满
    lastFull: fullEdge - lastLine.x1 <= Math.max(3, 0.04 * W) || atColumnEdge || atOwnEdge ||
      (align === "left" && openEnded(lastLine, fullEdge)) ||
      // 识别文字层：行尾参差、右边界找不准（行尾带识别出的小图块的行把边界撑出去），排到区域宽度的 85% 以上、
      // 末尾不是句末标点的末行也算排满（页末 "…説明するフロ" / 下页 "ーチャートである。"）
      (ocrLayer && lastLine.x1 - r.x0 >= 0.85 * (r.x1 - r.x0) && !/[。．.！!？?：:]$/.test(lineString(lastLine))),
    kind: "p", runs: runs.filter((_, k) => kept[k]), align, indLeft, indRight, firstLine, ...(labelTab && tabs.length === 1 ? { labelTab: true } : {}),
    ...(ocrLayer ? { ocr: true } : {}),
    spaceBefore: 0, lineHeight, tabs: tabs.sort((a, b) => a.pos - b.pos), size,
    lineFits: lineFits.map((f) => ({ ...f, start: remap(f.start), end: remap(f.end) })),
  };
}

/** Word 固定行距下，基线距行框顶部的距离（额外空间加在文字上方） */
const baselineOffset = (lineHeight: number, size: number) => lineHeight - 0.22 * size;

/** 把一组行在给定区域里排成段落，并按实测位置计算段前距。返回段落与结束位置 */
function layoutLines(lines: Line[], r: Region, cursor: number, ctx: Ctx, floats?: Map<Line, ImageBox[]>, boxes?: NonNullable<Para["textBoxes"]>, beside: ImageBox[] = []): { paras: Para[]; cursor: number } {
  const paras: Para[] = [];
  // 逐行一致模式：原文里处于同一高度、却没能成为同一行的两行（扫描件 OCR 识别出的徽标碎字、叠在正文行首的杂点
  // "："、并排的两个小块）。排进文字流只能一前一后，后一行连同下面的内容整块往下挤，压到底图里的横线、图上。
  // 字少的那一行改为按原位置的文本框（与页眉页脚一样不参与文字流），字多的留在文字流里
  if (boxes) {
    const byTop = [...lines].sort((a, b) => a.top - b.top);
    const minor = new Set<Line>();
    for (let i = 0; i < byTop.length; i++) {
      for (let j = i + 1; j < byTop.length && byTop[j].top < byTop[i].bottom; j++) {
        const a = byTop[i], b = byTop[j];
        if (minor.has(a) || minor.has(b) || !sameRow(a, b)) continue;
        const m = lineChars(a) <= lineChars(b) ? a : b;
        if (lineChars(m) <= 12 && !floats?.get(m)?.length) minor.add(m);
      }
    }
    if (minor.size) {
      for (const l of minor) boxes.push(...lineBoxes(l, ctx));
      lines = lines.filter((l) => !minor.has(l));
    }
  }
  const groups = groupParagraphs(lines, r, ctx);
  const outerAxes = ctx.axes, outerFlush = ctx.flush;
  ctx.flush = flushLines(groups);
  ctx.axes = centeredStacks(groups, r, ctx.flush);
  for (const { lines: group, edge } of groups) {
    const p = buildPara(group, r, edge, ctx);
    const top = group[0].baseline - baselineOffset(p.lineHeight, p.size);
    p.spaceBefore = Math.max(0, top - cursor);
    // 旁边的浮动图片挂在这一段上：相对栏左边界、段落顶部定位
    for (const l of group) for (const img of floats?.get(l) ?? []) (p.floats ??= []).push({ img, dx: img.x0 - r.x0, dy: img.y0 - top });
    // 原文里整段都在一张浮动图片的左边（右边）：右缩进（左缩进）到图片为止。四周型环绕只让文字避开图片，译文变长时
    // 左边排不下的字跑到图片右边（首页 (43) 的"月 9 日"被挤到 WIPO 徽标右侧，2026-11-28 WO2017038541A1）。
    // 旁边的行在 floatBeside 里已延长到栏边界（由环绕产生缩进），这里按原来的位置判断
    const orig = group.map((l) => besideOrig.get(l) ?? l);
    const gx0 = Math.min(...orig.map((l) => l.x0)), gx1 = Math.max(...orig.map((l) => l.x1));
    const gt = Math.min(...orig.map((l) => l.top)), gb = Math.max(...orig.map((l) => l.bottom));
    for (const f of new Set([...beside, ...group.flatMap((l) => floats?.get(l) ?? [])])) {
      if (f.y0 >= gb - 1 || f.y1 <= gt + 1) continue;
      // 只管整段都在图片旁边的段落（每一行都从图片下沿之上起排）；排到图片下面的段落照旧由环绕处理
      if (orig.some((l) => l.top >= f.y1 - 1)) continue;
      if (gx1 <= f.x0 + 1 && f.x0 < r.x1) p.indRight = Math.max(p.indRight, r.x1 - f.x0 + (f.wrap?.l ?? 2));
      else if (gx0 >= f.x1 - 1 && f.x1 > r.x0) {
        const start = p.indLeft + Math.min(0, p.firstLine);
        const want = f.x1 + (f.wrap?.r ?? 2) - r.x0;
        if (want > start) p.indLeft += want - start;
      }
    }
    paras.push(p);
    cursor = Math.max(cursor, top) + p.lineHeight * group.length;
  }
  ctx.axes = outerAxes;
  ctx.flush = outerFlush;
  return { paras, cursor };
}

/** floatBeside 改写过的行（延长到栏边界，由环绕产生缩进）→ 原来的行 */
const besideOrig = new WeakMap<Line, Line>();

/** 一行的可见字符数 */
const lineChars = (l: Line) => l.spans.reduce((n, sp) => n + (sp.img ? 1 : sp.text.replace(/\s/g, "").length), 0);
/** 两行在原文里处于同一高度（纵向重叠超过较矮一行的一半） */
const sameRow = (a: Line, b: Line) => Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) >= 0.5 * Math.min(a.bottom - a.top, b.bottom - b.top);

/**
 * 表单页（检索报告）一行文字切成几个文本框：只在格与格之间切——两段文字之间有线框的竖线、留在图里的字形，或者这道空隙是
 * 栏界（见 formCutMap）。其余的空隙是 OCR 文字层把同一句话排开了（"(Mit subi shi   Heavy   I ndus trie s"），整句放进一个框、
 * 词间写普通空格。原来按 3 个字宽切框、框里的空隙写成制表符：一句话被切成三四个框分别翻译（"（三菱重工" | "业株式会" | "社）"），
 * 框里没有制表位的制表符跳到 Word 默认制表位，译文中间留着大空白，显示编辑标记时满是箭头（2026-11-29 WO2017038541A1）
 */
export type FormGrid = {
  /** 线框里的竖线、横线（scanLayer 的 formRules / formHRules） */
  rules: FormRule[];
  hrules: FormRule[];
  /** 留在格线图里、没取出来的字形块（复选框、类别栏的 "A"）：文字不能并过它们 */
  marks: Array<{ x0: number; y0: number; x1: number; y1: number }>;
  /** 页面右边界（框最多伸到这里） */
  right: number;
};
type FormSplit = FormGrid & {
  /** 各行在哪些片段前切开（formCutMap 按整页算好） */
  cuts: Map<Line, Set<number>>;
};

/** 一行里第 k 个片段前的空隙 */
type FormGap = { k: number; x0: number; x1: number; w: number };
/** 表单页的一行：所有空隙、较宽的空隙（宽过 1.2 个字、至少 12 pt）、空隙宽度的中位数、切口 */
type FormRow = { l: Line; i: number; gaps: FormGap[]; wide: FormGap[]; med: number; cuts: Set<number> };
/** 栏界：一条竖着的空白 [x0, x1]，以及证实它的行（行 → 那道空隙） */
type Gutter = { x0: number; x1: number; rows: Map<FormRow, number> };

/**
 * 成列的数据：年份范围 "1922-1996"、日期 "04.10.2016"、号码 "2014-239384"（可带"年"等单位）——数字中间有分隔符、至少 5 个字。
 * 单独的数（"2009"、"2016"）不算：两端对齐的正文里两行恰好都以年份结尾，不是一列数据
 */
const FORM_DATA = /^\d+(?:[.,:/\-–—~]\d+)+[年月日号]?$/;
/** 数据的格式（数字都换成 9）；不是数据的为 null */
const formData = (sp: Span): string | null => {
  const t = sp.text.normalize("NFKC").trim();
  return t.length >= 5 && FORM_DATA.test(t) ? t.replace(/\d/g, "9") : null;
};

/**
 * 表单页各行在哪些片段前切开。先找栏界、再按栏界切：
 * 一、本行就能定的切口：留在图里的字形（空隙里有它，或者挨着它的字）、空隙里有线框的竖线（不论多窄），以及很宽的空隙——宽过
 *     15 个字，或者宽过 10 个字、又是本行一般词距的 4 倍以上（同一行左右两项）。
 * 二、找栏界。证据只在同一块里找：同一格（左右以竖线为界，上下之间没有横线），上下相邻两行之间的空白不超过 1.5 个字高；这一格里
 *     没有字的行（别的格的行）跳过。上下 3 行内两行的两道空隙（都宽过 0.8 个字）重合的部分（宽过 0.8 个字）是一条栏界，证据有：
 *     1. 一边对齐（强）：本行这道宽过 4 个字，并且是本行一般词距的 1.5 倍以上或宽过 6 个字；另一行的那一道右端与它对齐（±2 pt，
 *        下一列从同一处起），或者左端对齐而那一道也宽过 4 个字；那一道可以很窄（栏间距只有一两个字宽的两栏说明，栏界只在短行
 *        那里宽），但要是它那一行其余空隙中位数的 1.25 倍以上（大空隙与别的行的普通词距恰好对齐，不算），那一行要从这道大空隙的
 *        左边起（右栏悬挂的标号行不算），它在这道大空隙里的字要连着栏外的字（见 joined）；只有本行算证实的行；
 *     2. 两边都对齐：同起同止（±2 pt），各是本行其余空隙中位数的 1.5 倍以上（没有其余空隙的，宽过 6 个字）——两行排开的词距恰好
 *        同起同止，不算；两行都算证实的行。两道都宽过 4 个字的是强证据；窄的是弱证据（OCR 在两行同一处恰好都留了个大空隙），
 *        只能并进强证据定下的栏界、把它收窄（两端对齐的两栏，左栏排到同一处、右栏的条目从同一处起），自己不成栏界；
 *     3. 成列的数据（强）：上下相邻两行同一位置（左端或右端 ±1.5 pt）各有一个同样格式的数据（"1922-1996" / "1971-2016"），它们
 *        前面的空隙（宽过 1 个字）是栏界；在行中间的，后面的空隙也要宽过 4 个字、右端对齐（下一列同一处起），前后两道才都算——
 *        "JP 2009-115298 A" 这样的句中号码不算；两行都算证实的行。
 *     同一块里重合的栏界并成一条（取重合部分），强证据先并、窄的先定。
 * 三、按栏界切：证实它的行都切。至少两行证实的栏界，再往别的行推：从证实的行往上、往下（中间的行都看，往外遇到跨过栏界、又没有
 *     伸进栏界的空隙的行就停）：
 *     - 在栏界处空着、两边都有字的行：这道空隙的一端与栏界对齐（±2 pt：左栏的字排到栏边，或右栏的字从栏边起）、与证实的行的
 *       右栏同一处起，或者本身很宽的，也切——再窄的栏间距（11 pt）也切；但要是本行其余空隙中位数的 1.5 倍以上（本行没有别的
 *       空隙的不论；排开的标题行恰好有个词距落在这里，不切），或者左右两端都与别的行对齐（两端对齐的左栏排到栏边）；
 *     - 跨进栏界的行（右栏的条目从栏界中间起，或者左栏排进了栏界）：从栏界左边起、伸进栏界的空隙里，右端与证实的行的右栏
 *       同一处起，或者同一块里另有一行也从这里起（右栏的另一个起点：条目 "「T」" 从 308 起、续行从 331 起）的那一道，左边
 *       栏界里的字连着左栏的字（OCR 并进来的右栏标号后面的空隙不算），并且是本行其余空隙中位数的 1.5 倍以上（或者两端都与
 *       别的行同处），也切。
 * 原来（1.2.3）：两边对齐就切，排开的一句话按词距切开；栏间空白的规则只数行数、不看行距，隔开 200 多磅的另一句话也被切开；
 * 窄于 12 pt 的栏间距不算大空隙，已经确认的栏界在这一行切不开；只有短行那里宽的窄栏界（右栏条目只隔一个字宽）切不开；成列资料
 * 末列的年份没有独立成框（2026-11-29 审查意见）
 */
export function formCutMap(lines: Line[], form: FormGrid): Map<Line, Set<number>> {
  const rows: FormRow[] = [...lines].sort((a, b) => a.baseline - b.baseline).map((l, i) => {
    const gaps: FormGap[] = l.spans.slice(1).map((sp, k) => ({ k: k + 1, x0: l.spans[k].x1, x1: sp.x0, w: sp.x0 - l.spans[k].x1 }));
    const wideMin = Math.max(1.2 * l.size, 12);
    return { l, i, gaps, wide: gaps.filter((g) => g.w > wideMin), med: median(gaps.map((g) => g.w).filter((d) => d > 0)), cuts: new Set<number>() };
  });
  const mid = (l: Line) => (l.top + l.bottom) / 2;
  const ruleIn = (x0: number, x1: number, y: number) => form.rules.some((r) => {
    if (r.y0 > y || r.y1 < y) return false;
    const x = ruleXAt(r, y);
    return x > x0 - 1 && x < x1 + 1;
  });
  // 格的左右边界：y 处、x 两侧最近的竖线
  const cellX = (y: number, x: number): [number, number] => {
    let a = -Infinity, b = Infinity;
    for (const r of form.rules) {
      if (r.y0 > y || r.y1 < y) continue;
      const rx = ruleXAt(r, y);
      if (rx <= x) a = Math.max(a, rx); else b = Math.min(b, rx);
    }
    return [a, b];
  };
  const hruleBetween = (a: Line, b: Line, x: number) => {
    const y0 = Math.min(mid(a), mid(b)), y1 = Math.max(mid(a), mid(b));
    return form.hrules.some((r) => {
      if (r.x0 > x || r.x1 < x) return false;
      const y = ruleYAt(r, x);
      return y > y0 && y < y1;
    });
  };
  // 第 i 行在 x 处所在的块，按行序
  const blockAt = (i: number, x: number): FormRow[] => {
    const [cx0, cx1] = cellX(mid(rows[i].l), x);
    const inCell = (r: FormRow) => r.l.spans.some((s) => s.x1 > cx0 && s.x0 < cx1);
    const out = [rows[i]];
    for (const dir of [-1, 1]) {
      let prev = rows[i];
      for (let j = i + dir; j >= 0 && j < rows.length; j += dir) {
        const r = rows[j];
        if (!inCell(r)) continue;
        const [a, b] = dir < 0 ? [r, prev] : [prev, r];
        if (b.l.top - a.l.bottom > 1.5 * Math.max(a.l.size, b.l.size) || hruleBetween(a.l, b.l, x)) break;
        out.push(r);
        prev = r;
      }
    }
    return out.sort((p, q) => p.i - q.i);
  };
  const far = (r: FormRow, g: FormGap) => g.w >= 15 * r.l.size || (g.w >= 10 * r.l.size && g.w >= 4 * r.med);
  // 这道空隙是本行其余空隙中位数的 ratio 倍以上；本行没有其余空隙时按 lone 判。words：只拿本行像词距的空隙（窄于 4 个字）比，
  // 一格一个词的表格行里其余空隙也都是列间距
  const wider = (r: FormRow, g: FormGap, ratio: number, lone = true, words = false) => {
    const others = r.gaps.filter((o) => o !== g && o.w > 0 && (!words || o.w < 4 * r.l.size)).map((o) => o.w);
    return others.length ? g.w >= ratio * median(others) : lone;
  };

  // 一、本行就能定的切口
  for (const r of rows) {
    const { l, cuts } = r, ymid = mid(l);
    // 留在图里的字形（复选框 "[ ]" 的一半是识别出的 "["，一半留在图里）：挨着它的字独自成框、留在原处；否则
    // "See patent family annex." 并进前面的框往左移，图里的 "┐" 压在 "family" 上
    const rowMarks = form.marks.filter((m) => m.y0 < l.bottom && m.y1 > l.top);
    const touches = (sp: Span) => rowMarks.some((m) => m.x0 < sp.x1 + 2 && m.x1 > sp.x0 - 2);
    l.spans.forEach((sp, k) => {
      if (k === 0) return;
      const a = l.spans[k - 1];
      if (touches(a) || touches(sp) || rowMarks.some((m) => m.x0 < sp.x0 - 0.5 && m.x1 > a.x1 + 0.5)) cuts.add(k);
    });
    for (const g of r.gaps) if (g.w > 0 && ruleIn(g.x0, g.x1, ymid)) cuts.add(g.k);
    for (const g of r.wide) if (far(r, g)) cuts.add(g.k);
  }

  // 二、找栏界
  // 这一行在 [a, b] 里的字与栏外的字连成一片（中间没有断开的空隙：宽过 0.8 个字、又是栏外那一段一般词距的 1.5 倍以上；排开
  // 的一行里一般的词距不算断开）：side < 0，左栏的字从 a 的左边一直排到 b（两端
  // 对齐的左栏排到栏边）；side > 0，右栏的字从 a 起一直排到 b 的右边以外（条目从栏界中间起）。用在两处：一边对齐的另一行、
  // 弱证据，它们的空隙比本行的窄，把栏界收窄到它们的空隙——这一行在让出去的那段里的字要连着栏外的字。右栏悬挂的标号（"'T" later
  // document"：标号在栏界里，后面隔一道空隙才是与续行对齐的正文）、OCR 错位到栏界里的一个词，都不连着栏外的字，不能把栏界
  // 收到它们右边
  const joined = (r: FormRow, a: number, b: number, side: number) => {
    const sp = r.l.spans;
    if (side < 0 ? sp[0].x0 >= a : sp[sp.length - 1].x1 <= b) return false;
    // 一般的词距按栏外那一段自己的算（两端对齐的左栏词距宽、右栏词距窄，不能混在一起比）；那一段不到三道空隙（OCR 把几个词
    // 并成一段），按整行算
    const outside = r.gaps.filter((g) => g.w > 0 && (side < 0 ? g.x1 <= a + 0.5 : g.x0 >= b - 0.5)).map((g) => g.w);
    const usual = outside.length >= 3 ? median(outside) : 0;
    return !r.gaps.some((g) => g.x1 > a + 0.5 && g.x0 < b - 0.5 && g.w >= 0.8 * r.l.size && (usual ? g.w >= 1.5 * usual : wider(r, g, 1.5)));
  };
  const found: Array<Gutter & { strong: boolean }> = [];
  const pair = (a: FormRow, g: FormGap, b: FormRow, h: FormGap, both: boolean, strong = true) => {
    const x0 = Math.max(g.x0, h.x0), x1 = Math.min(g.x1, h.x1);
    if (x1 - x0 < 0.8 * Math.min(a.l.size, b.l.size)) return;
    if (!both && ((h.x0 > g.x0 + 2 && !joined(b, g.x0, h.x0, -1)) || (h.x1 < g.x1 - 2 && !joined(b, h.x1, g.x1, 1)))) return;
    const rows = new Map([[a, g.k]]);
    if (both) rows.set(b, h.k);
    found.push({ x0, x1, rows, strong });
  };
  for (const r of rows) {
    for (const g of r.gaps) {
      if (g.w < 0.8 * r.l.size || (r.cuts.has(g.k) && !far(r, g))) continue; // 竖线、字形处的切口不作栏界的证据
      const blk = blockAt(r.i, (g.x0 + g.x1) / 2), at = blk.indexOf(r);
      for (const o of blk.slice(Math.max(0, at - 3), at + 4)) {
        if (o === r) continue;
        // 那一道可以很窄（宽过 0.8 个字）：栏间距只有一两个字宽的两栏说明，栏界只在短行（左栏的末行）那里宽
        for (const h of o.gaps) {
          if (h.w < 0.8 * o.l.size || Math.min(g.x1, h.x1) <= Math.max(g.x0, h.x0)) continue;
          const e0 = Math.abs(g.x0 - h.x0) <= 2, e1 = Math.abs(g.x1 - h.x1) <= 2;
          // 两边都对齐的两道各是本行一般词距的 1.5 倍以上。窄的（窄于 4 个字，宽过 0.8 个字：两端对齐的两栏，栏间距只有一个多字宽）
          // 是弱证据：要与别的证据（宽的、一边对齐、成列的数据）证实的栏界重合才算——OCR 在两行同一处恰好都留了个大空隙，不算
          if (e0 && e1 && wider(r, g, 1.5, g.w >= 6 * r.l.size) && wider(o, h, 1.5, h.w >= 6 * o.l.size)) pair(r, g, o, h, true, g.w >= 4 * r.l.size && h.w >= 4 * o.l.size);
          // 一边对齐：右端对齐（下一列从同一处起）；左端对齐（左边一列排到同一处）时另一道也要宽过 4 个字——两行开头恰好是一样
          // 宽的词，"www | 第二个词" 的词距与另一行的大空隙左端对齐，不是栏界
          // 那一行要从这道大空隙的左边起（左栏有字）：右栏悬挂的标号行（"'T" later document"，标号后面隔一道空隙才是与续行对齐的
          // 正文）右端也对齐，但标号后面的空隙不是栏界
          else if ((e1 || (e0 && h.w >= 4 * o.l.size)) && g.w >= 4 * r.l.size && (g.w >= 1.5 * r.med || g.w >= 6 * r.l.size) && o.l.spans[0].x0 < g.x0 - 0.5 && wider(o, h, 1.25, true, true)) pair(r, g, o, h, false);
        }
      }
    }
  }
  for (const r of rows) {
    r.l.spans.forEach((sa, ka) => {
      const shape = ka ? formData(sa) : null;
      if (!shape) return;
      const blk = blockAt(r.i, (sa.x0 + sa.x1) / 2), o = blk[blk.indexOf(r) + 1];
      if (!o) return;
      o.l.spans.forEach((sb, kb) => {
        if (!kb || formData(sb) !== shape || (Math.abs(sa.x0 - sb.x0) > 1.5 && Math.abs(sa.x1 - sb.x1) > 1.5)) return;
        const ga = r.gaps[ka - 1], gb = o.gaps[kb - 1];
        const lastA = ka === r.l.spans.length - 1, lastB = kb === o.l.spans.length - 1;
        if (lastA !== lastB) return;
        if (!lastA) {
          const na = r.gaps[ka], nb = o.gaps[kb];
          if (na.w < 4 * r.l.size || nb.w < 4 * o.l.size || Math.abs(na.x1 - nb.x1) > 2) return;
          pair(r, na, o, nb, true);
        }
        if (ga.w >= r.l.size && gb.w >= o.l.size) pair(r, ga, o, gb, true);
      });
    });
  }
  // 同一块里重合的栏界并成一条：窄的先定
  const gutters: Gutter[] = [];
  // 强证据先并（窄的先定）；弱证据只并进强证据定下的栏界，自己不成栏界
  for (const c of found.sort((a, b) => Number(b.strong) - Number(a.strong) || a.x1 - a.x0 - (b.x1 - b.x0))) {
    const [first] = c.rows.keys();
    const g = gutters.find((u) => {
      const x0 = Math.max(u.x0, c.x0), x1 = Math.min(u.x1, c.x1);
      if (x1 - x0 < 0.8 * first.l.size) return false;
      const blk = blockAt(first.i, (x0 + x1) / 2);
      return [...u.rows.keys()].some((r) => blk.includes(r));
    });
    if (g && !c.strong && ![...c.rows.keys()].every((r) => (c.x0 <= g.x0 + 2 || joined(r, g.x0, c.x0, -1)) && (c.x1 >= g.x1 - 2 || joined(r, c.x1, g.x1, 1)))) continue;
    if (g) {
      g.x0 = Math.max(g.x0, c.x0); g.x1 = Math.min(g.x1, c.x1);
      for (const [r, k] of c.rows) g.rows.set(r, k);
    } else if (c.strong) gutters.push({ x0: c.x0, x1: c.x1, rows: new Map(c.rows) });
  }

  // 三、按栏界切
  const crosses = (r: FormRow, u: Gutter) => r.l.spans.some((s) => s.x1 > u.x0 + 0.5 && s.x0 < u.x1 - 0.5);
  const holding = (r: FormRow, u: Gutter) => r.gaps.find((g) => g.x0 <= u.x0 + 1.5 && g.x1 >= u.x1 - 1.5);
  for (const u of gutters) {
    const members = [...u.rows.keys()];
    for (const r of members) { const g = holding(r, u); if (g) r.cuts.add(g.k); }
    // 只有一行证实的栏界不往别的行推：那一行的大空隙可能只是恰好与别的行的词距对齐
    if (members.length < 2) continue;
    const blk = blockAt(members[0].i, (u.x0 + u.x1) / 2);
    const idx = members.map((r) => blk.indexOf(r)).filter((n) => n >= 0);
    if (!idx.length) continue;
    const lo = Math.min(...idx), hi = Math.max(...idx);
    // 别的行在栏界处的空隙。没有跨过栏界的行：包住栏界的那道；跨进栏界的行（右栏的条目从栏界中间起，或者左栏两端排开、排到了
    // 栏界里面）：伸进栏界的几道（宽过 0.8 个字、与栏界重合 2 pt 以上），下面再看哪一道是右栏的起点。这一行要从栏界左边起
    // （左栏有字）：右栏悬挂的标号（"'T" later document"，标号在栏界里、正文与续行对齐）后面的空隙不是栏界
    const opens = (r: FormRow) => r.l.spans[0].x0 < u.x0 - 0.5
      ? r.gaps.filter((g) => Math.min(g.x1, u.x1) - Math.max(g.x0, u.x0) >= 2 && g.w >= 0.8 * r.l.size).sort((p, q) => q.w - p.w) : [];
    const view = (r: FormRow): FormGap[] | null | undefined => {
      if (!crosses(r, u)) { const g = holding(r, u); return g ? [g] : null; }
      const gs = opens(r);
      return gs.length ? gs : undefined;
    };
    // 从证实的行往上、往下推：中间的行都看；往外遇到跨过栏界、又没有伸进栏界的空隙的行就停
    const seen = new Map<FormRow, FormGap[]>(), inside = new Set<FormRow>();
    const look = (n: number) => {
      const v = view(blk[n]);
      if (v) { seen.set(blk[n], v); if (crosses(blk[n], u)) inside.add(blk[n]); }
      return v !== undefined;
    };
    for (let n = lo + 1; n < hi; n++) look(n);
    for (let n = lo - 1; n >= 0 && look(n); n--);
    for (let n = hi + 1; n < blk.length && look(n); n++);
    const held = new Map<FormRow, FormGap>();
    for (const r of members) { const g = holding(r, u); if (g) held.set(r, g); }
    for (const [r, gs] of seen) if (!inside.has(r)) held.set(r, gs[0]);
    const rights = members.map((r) => held.get(r)?.x1).filter((x): x is number => x !== undefined);
    // 别的行（证实的行、空着的行、跨进栏界的行）在这里的空隙
    const others = (r: FormRow) => [...held].filter(([o]) => o !== r).map(([, h]) => h).concat(...[...inside].filter((o) => o !== r).map((o) => seen.get(o)!));
    for (const [r, gs] of seen) {
      if (u.rows.has(r)) continue;
      if (inside.has(r)) {
        // 右栏从这里起：与证实的行的右栏同一处起，或者同一块里另有一行跨进栏界、右栏也从这里起（右栏的另一个起点：条目 "「T」"
        // 从 308 起、续行从 331 起）；只是排开的词距恰好落在这里的一行，没有别的行同处起，不切。还要是本行其余空隙中位数的 1.5 倍
        // 以上，或者左端也与别的行同处（两端对齐的左栏排到同一处，字少的一行词距比栏间距还宽）
        const insideStarts = [...inside].filter((o) => o !== r).flatMap((o) => seen.get(o)!.map((h) => h.x1));
        // 这道空隙左边、栏界里的字要连着左栏的字（见 joined）：OCR 把左栏一行与右栏的标号、正文并成一行时（"…on or after ‖ X ‖ "
        // document of"），标号后面的空隙右端也与续行对齐，但它左边是右栏的标号，不是左栏
        const g = gs.find((g) => (rights.some((x) => Math.abs(x - g.x1) <= 2) || insideStarts.some((x) => Math.abs(x - g.x1) <= 2))
          && (g.x0 <= u.x0 + 2 || joined(r, u.x0, g.x0, -1))
          && (wider(r, g, 1.5) || others(r).some((h) => Math.abs(h.x0 - g.x0) <= 2 && Math.abs(h.x1 - g.x1) <= 2)));
        if (g) r.cuts.add(g.k);
        continue;
      }
      const g = gs[0];
      if (r.cuts.has(g.k)) continue;
      if (!(Math.abs(g.x0 - u.x0) <= 2 || Math.abs(g.x1 - u.x1) <= 2 || rights.some((x) => Math.abs(x - g.x1) <= 2) || far(r, g))) continue;
      // 两端对齐的左栏排到栏边：这一行的左端与另一行在这里的空隙左端同处、右端与证实的行的右端同处（"…date of ‖ "Y" document"）
      const twin = [...held].some(([o, h]) => o !== r && Math.abs(h.x0 - g.x0) <= 2) && rights.some((x) => Math.abs(x - g.x1) <= 2);
      if (twin || wider(r, g, 1.5)) r.cuts.add(g.k);
    }
  }
  return new Map(rows.map((r) => [r.l, r.cuts]));
}

/** 一行文字 → 按页面坐标定位的文本框（按大间距切开，每一段一个；表单页按格切，见 formCutMap） */
function lineBoxes(l: Line, ctx: Ctx, form?: FormSplit): NonNullable<Para["textBoxes"]> {
  const groups: Span[][] = [];
  const cuts = form ? form.cuts.get(l) ?? new Set<number>() : undefined;
  l.spans.forEach((sp, k) => {
    const g = groups[groups.length - 1];
    if (g && (cuts ? !cuts.has(k) : sp.x0 - g[g.length - 1].x1 < 3 * l.size)) g.push(sp);
    else groups.push([sp]);
  });
  return groups.map((g, gi) => {
    const gl = finishLine(g);
    // 表单页的框里不写制表符：词间的空隙都是普通空格（框按原位置放，框里的字靠左排）
    if (form) { proseLines.add(gl); formBoxLines.add(gl); }
    let w = gl.x1 - gl.x0 + 6;
    if (form) {
      // 框宽到这一格的右边为止（下一个框、竖线、留在图里的字形），不贴着原文的字宽：字体换了、译文长了都不折行、不被裁掉
      // （原来 "JP 2014-239384" 的框只有原文那么宽，LibreOffice 在 "-" 后折行，"239384" 被框高裁掉）。
      // 框不伸过这道边界：原来取"原文字宽 + 6"与到边界的宽中大的一个，字排到格边时框伸过竖线、压进下一格（2026-11-29 复核）；
      // 字排满到边界的，框就是原文那么宽。放不下的字下面另外收紧
      const mid = (l.top + l.bottom) / 2;
      const stops = [form.right, ...(groups[gi + 1] ? [groups[gi + 1][0].x0] : []),
        ...form.rules.filter((r) => r.y0 <= mid && r.y1 >= mid && ruleXAt(r, mid) > gl.x1 - 0.5).map((r) => ruleXAt(r, mid)),
        ...form.marks.filter((m) => m.x0 > gl.x1 - 0.5 && m.y0 < l.bottom && m.y1 > l.top).map((m) => m.x0)];
      const room = Math.min(...stops) - gl.x0;
      w = Math.max(room - 1.5, Math.min(room, gl.x1 - gl.x0));
    }
    const p = buildPara([gl], { x0: gl.x0, x1: gl.x0 + w }, gl.x0 + w, ctx);
    p.align = "left"; p.indLeft = 0; p.indRight = 0; p.firstLine = 0; p.tabs = [];
    if (form) {
      // 放不下（Word 字体的字宽加词间的普通空格比框宽）：按差值收紧字距，每字最多 1 pt，框不加宽、不伸过边界。
      // 两种排版模式都做（逐行一致模式另有 lineFits 的同样校验，取两者紧的一个）
      const m = lineMeasure(gl);
      if (m && m.chars && m.word > w - 0.3) {
        const v = Math.max(-1, Math.floor(((w - 0.3 - m.word) / m.chars) * 20) / 20);
        for (const r of p.runs) if (!r.tab && !r.br) r.lineSpacing = Math.min(r.lineSpacing ?? 0, v);
      }
    }
    // 行高按最大的字号：混排的大字（叠在 "input image" 后面的 9 pt "："）超过固定行高时 Word 改用"最小值"行距，文字下沉
    const big = Math.max(gl.size, ...g.filter((sp) => sp.text.trim() && !sp.img).map((sp) => sp.size));
    const lh = big * 1.17;
    p.lineHeight = lh;
    return { x: gl.x0, y: gl.baseline - baselineOffset(lh, big), w, h: lh, para: p };
  });
}

/** 独占一段的行内图片：段前距 = 与上一块的实测间距，左缩进 = 图片的横坐标（并排的多张图用制表位定位） */
function imagePara(imgs: ImageBox[], r: Region, cursor: number): Para {
  const sorted = [...imgs].sort((a, b) => a.x0 - b.x0);
  const y0 = Math.min(...sorted.map((i) => i.y0)), y1 = Math.max(...sorted.map((i) => i.y1));
  const p = tinyPara({ inlineImages: sorted, lineHeight: y1 - y0 });
  p.spaceBefore = Math.max(0, y0 - cursor);
  if (sorted.length === 1) p.indLeft = Math.max(-(r.overhang ?? 0), sorted[0].x0 - r.x0);
  else p.tabs = sorted.map((i) => ({ pos: Math.max(0, Math.round((i.x0 - r.x0) * 20) / 20), align: "left" as const }));
  return p;
}

/** 一个区域的第一段 / 最后一段文字（跳过占位空段）：流式模式下合并被切断的段落 */
function markRegion(bs: Block[]) {
  const real = bs.filter((b) => !(b.kind === "p" && b.tiny && !b.inlineImages && !b.borderBottom));
  const f = real[0], l = real[real.length - 1];
  if (f?.kind === "p" && !f.tiny) f.regionStart = true;
  if (l?.kind === "p" && !l.tiny) l.regionEnd = true;
}

// ---------------------------------------------------------------------------
// 表格 → Word 表格
// ---------------------------------------------------------------------------

function buildTable(t: TableDraft, fills: FillRect[], originX: number, ctx: Ctx): Table {
  const { xs, ys, hs, vs } = t;
  const nR = ys.length - 1, nC = xs.length - 1;
  const border = (s: HSeg | VSeg | null): Border | null => (s && s.color !== "none" ? { width: s.w, color: s.color } : null);

  // 每行的横向合并：相邻两格之间没有竖线 → 合并
  const rowGroups: Array<Array<{ c0: number; c1: number }>> = [];
  for (let r = 0; r < nR; r++) {
    const groups: Array<{ c0: number; c1: number }> = [];
    let c0 = 0;
    for (let c = 0; c < nC; c++) {
      const last = c === nC - 1;
      if (last || coverageV(vs, xs[c + 1], ys[r], ys[r + 1])) {
        groups.push({ c0, c1: c });
        c0 = c + 1;
      }
    }
    rowGroups.push(groups);
  }

  // 纵向合并：上下两格之间没有横线且横向跨度一致
  const vmerge: Array<Map<number, "restart" | "continue">> = rowGroups.map(() => new Map());
  for (let r = 1; r < nR; r++) {
    for (const g of rowGroups[r]) {
      const above = rowGroups[r - 1].find((a) => a.c0 === g.c0 && a.c1 === g.c1);
      if (above && !coverageH(hs, ys[r], xs[g.c0], xs[g.c1 + 1])) {
        if (!vmerge[r - 1].has(g.c0)) vmerge[r - 1].set(g.c0, "restart");
        vmerge[r].set(g.c0, "continue");
      }
    }
  }

  // 每个（合并后的）单元格区域收集文字
  const cellBox = (r: number, g: { c0: number; c1: number }) => {
    let r1 = r;
    while (r1 + 1 < nR && vmerge[r1 + 1].get(g.c0) === "continue") r1++;
    return { x0: xs[g.c0], x1: xs[g.c1 + 1], y0: ys[r], y1: ys[r1 + 1] };
  };

  const rows: Table["rows"] = [];
  for (let r = 0; r < nR; r++) {
    const cells: Cell[] = [];
    for (const g of rowGroups[r]) {
      const vm = vmerge[r].get(g.c0);
      const box = cellBox(r, g);
      const cell: Cell = {
        width: xs[g.c1 + 1] - xs[g.c0],
        gridSpan: g.c1 - g.c0 + 1,
        vMerge: vm,
        borders: {
          top: border(coverageH(hs, ys[r], xs[g.c0], xs[g.c1 + 1])),
          bottom: border(coverageH(hs, ys[r + 1], xs[g.c0], xs[g.c1 + 1])),
          left: border(coverageV(vs, xs[g.c0], ys[r], ys[r + 1])),
          right: border(coverageV(vs, xs[g.c1 + 1], ys[r], ys[r + 1])),
        },
        vAlign: "top",
        blocks: [],
      };
      const fill = fills.find((f) => f.x0 <= box.x0 + 2 && f.x1 >= box.x1 - 2 && f.y0 <= box.y0 + 2 && f.y1 >= box.y1 - 2)
        ?? fills.find((f) => (Math.min(f.x1, box.x1) - Math.max(f.x0, box.x0)) * (Math.min(f.y1, box.y1) - Math.max(f.y0, box.y0)) > 0.8 * (box.x1 - box.x0) * (box.y1 - box.y0));
      if (fill) cell.shade = fill.color;

      if (vm !== "continue") {
        const spans = t.spans.filter((s) => {
          const cx = (s.x0 + s.x1) / 2, cy = (s.top + s.bottom) / 2;
          return cx >= box.x0 && cx < box.x1 && cy >= box.y0 && cy < box.y1;
        });
        if (spans.length) {
          const lines = buildLines(spans);
          const sp0 = lines[0].spans[0], w0 = sp0.text.trimStart().split(/\s+/)[0] ?? "";
          cell.geo = {
            x0: lines[0].x0, firstBase: lines[0].baseline, lastBase: lines[lines.length - 1].baseline, lines: lines.length,
            size: median(lines.map((l) => l.size)), lastX1: lines[lines.length - 1].x1, maxX1: Math.max(...lines.map((l) => l.x1)),
            firstWord: sp0.text.trim().length ? (sp0.x1 - sp0.x0) * w0.length / sp0.text.trim().length : 0,
          };
          const region: Region = { x0: box.x0 + CELL_MARGIN, x1: box.x1 - CELL_MARGIN, overhang: CELL_MARGIN - 0.3, cell: true };
          const contentTop = lines[0].top, contentBottom = lines[lines.length - 1].bottom;
          const topGap = contentTop - box.y0, bottomGap = box.y1 - contentBottom;
          const h = box.y1 - box.y0;
          // 由清单改写的无框线表（释义表、术语索引、“标签：值”）：每一行的词条与释义首行同高，各格一律顶端对齐、
          // 段前距从同一条行界量起，首行就一直同高。原来按原文的上下留白判断：两行的释义上下留白相近，被设成垂直居中，
          // 译文变成一行时落到格子中间，比词条低半行（2026-12-02 认购协议“US$”一行，译文“指美元，即美国的法定货币”）
          if (!t.borderless && topGap > 0.15 * h && Math.abs(topGap - bottomGap) <= Math.max(3, 0.12 * h)) cell.vAlign = "center";
          else if (!t.borderless && bottomGap < 0.5 * lines[0].size && topGap > 0.3 * h) cell.vAlign = "bottom";
          // 单元格内容从上边框下方开始（边框线宽占据单元格空间）
          const { paras } = layoutLines(lines, region, box.y0 + (cell.borders.top?.width ?? 0), ctx);
          if (cell.vAlign !== "top" && paras.length) paras[0].spaceBefore = 0;
          cell.blocks = paras;
        }
      }
      cells.push(cell);
    }
    rows.push({ height: ys[r + 1] - ys[r], cells });
  }
  return { kind: "table", indent: t.x0 - originX, colWidths: xs.slice(1).map((x, i) => x - xs[i]), rows, exactRows: ctx.mode === "exact" };
}

// ---------------------------------------------------------------------------
// 下划线 / 删除线 / 分隔线
// ---------------------------------------------------------------------------

/**
 * 线只在文字项的一部分下面：pdf.js 把同一行里同一字体的文字合成一个文字项，定义条款的第一行
 * "“Accounts Payable” shall mean (i) all trade accounts payable…"是一项，下划线（一个很扁的填充矩形）只在被定义的词下面。
 * applyTextDecorations 要求线至少盖住文字项的一半，盖不到的被当成分隔线，写成两行之间一个带下边框的空段落：定义条款
 * 从第一行之后断成两段（第一行单独成段、常被判成居中），译文换了字宽以后线与文字错开（2026-11-27 APA：357 条这样的线，
 * 26 条定义的译文被切成两半、中间补了"……"）。
 * 在线的起止处把文字项切开（按字宽找最近的字符边界，不切在词中间的空格上），线下那一段带下划线，这条线不再是分隔线。
 * 逐字母加宽排的词（"W I T N E S S E T H"）每个字母下面一小段线：相距不到一个字宽的几段合起来算一条。
 * 表格里的文字（keep）不动：表格已按原来的文字项分好格。
 */
function splitUnderlinedParts(spans: Span[], segs: Seg[], used: Set<Seg>, keep: Set<Span>, parts?: Map<Span, Span[]>): Span[] {
  const hs = mergeH(segs.filter((s) => !used.has(s)));
  if (!hs.length) return spans;
  const out: Span[] = [];
  for (const s of spans) {
    const width = s.x1 - s.x0;
    // 线在下划线的位置（与 applyTextDecorations 相同），整条落在这个文字项的左右范围内
    const band = keep.has(s) || s.img || !s.text.trim() || width <= 0 ? [] : hs
      .filter((h) => h.y >= s.baseline - 0.5 && h.y <= s.baseline + 0.3 * s.size && h.x0 >= s.x0 - 1 && h.x1 <= s.x1 + 1 && h.x1 - h.x0 >= 0.25 * s.size)
      .sort((a, b) => a.x0 - b.x0);
    if (!band.length) { out.push(s); continue; }
    const groups: HSeg[][] = [];
    for (const h of band) {
      const g = groups[groups.length - 1];
      if (g && h.x0 - Math.max(...g.map((x) => x.x1)) <= s.size) g.push(h);
      else groups.push([h]);
    }
    // 字符边界的横坐标：按目标字体的字宽分配文字项的实际宽度（两端对齐拉开的词间距按比例摊开）；没有字宽数据时按字数平分
    const chars = [...s.text];
    const ws = chars.map((ch) => measureWord(ch, s.font, s.bold, s.italic, s.size));
    const known = ws.every((x) => x !== null && x > 0);
    const unit = known ? (ws as number[]) : chars.map(() => 1);
    const total = unit.reduce((a, b) => a + b, 0);
    const xs = [s.x0];
    for (const u of unit) xs.push(xs[xs.length - 1] + (u / total) * width);
    const nearest = (x: number) => xs.reduce((best, v, k) => (Math.abs(v - x) < Math.abs(xs[best] - x) ? k : best), 0);
    const cuts: Array<[number, number]> = [];
    for (const g of groups) {
      let a = nearest(Math.min(...g.map((h) => h.x0))), b = nearest(Math.max(...g.map((h) => h.x1)));
      while (a < b && !chars[a].trim()) a++;
      while (b > a && !chars[b - 1].trim()) b--;
      if (b <= a || (cuts.length && a < cuts[cuts.length - 1][1])) continue;
      cuts.push([a, b]);
      for (const h of g) for (const src of h.src) used.add(src);
    }
    if (!cuts.length) { out.push(s); continue; }
    const piece = (a: number, b: number, underline: boolean): Span | null => {
      if (b <= a) return null;
      const text = chars.slice(a, b).join("");
      const f = (xs[b] - xs[a]) / width;
      return {
        ...s, text, x0: xs[a], x1: xs[b],
        natural: s.natural !== undefined ? s.natural * f : undefined,
        wordW: measureWord(text, s.font, s.bold, s.italic, s.size) ?? (s.wordW !== undefined ? s.wordW * f : undefined),
        underline: underline || s.underline || undefined,
      };
    };
    let at = 0;
    const made: Span[] = [];
    for (const [a, b] of cuts) {
      const before = piece(at, a, false), mid = piece(a, b, true);
      if (before) made.push(before);
      if (mid) made.push(mid);
      at = b;
    }
    const rest = piece(at, chars.length, false);
    if (rest) made.push(rest);
    out.push(...made);
    parts?.set(s, made);
  }
  return out;
}

function applyTextDecorations(spans: Span[], segs: Seg[], used: Set<Seg>): HSeg[] {
  const free = mergeH(segs.filter((s) => !used.has(s)));
  const rules: HSeg[] = [];
  for (const h of free) {
    const under: Span[] = [], strike: Span[] = [];
    for (const s of spans) {
      const overlap = Math.min(h.x1, s.x1) - Math.max(h.x0, s.x0);
      if (overlap < 0.5 * (s.x1 - s.x0)) continue;
      if (h.y >= s.baseline - 0.5 && h.y <= s.baseline + 0.3 * s.size) under.push(s);
      else if (h.y < s.baseline - 0.15 * s.size && h.y > s.baseline - 0.45 * s.size) strike.push(s);
    }
    const marked = [...under, ...strike];
    // 下划线 / 删除线与文字等长；明显长出文字一截的是线（表单的填写线、无框表格的列线恰好从表头文字下方经过）：
    // 当成下划线会只剩文字下面那一段，伸出的部分丢失，前面的制表符也跟着带上下划线
    const over = marked.length ? Math.max(Math.min(...marked.map((s) => s.x0)) - h.x0, h.x1 - Math.max(...marked.map((s) => s.x1))) : 0;
    if (marked.length && over <= Math.max(2, 0.6 * Math.max(...marked.map((s) => s.size)))) {
      for (const s of under) s.underline = true;
      for (const s of strike) s.strike = true;
    } else if (h.x1 - h.x0 >= 20) rules.push(h);
  }
  return rules;
}

/**
 * 正文行里的填写线（流式模式）：画在一行文字的下划线高度上、上面没有文字、左右紧挨着这一行的字（"______day of ________,
 * ______ (the "Effective Date")"、"the laws of the state of ________. Neither Party"）。原来写成一个带下边框的空段落，按原文的
 * 横坐标缩进放在这一行下面，前后的字用制表位排在原来的位置：线与字各排各的，字的宽度一变（翻译、换字体），字压到线上、
 * 线与字之间空出一大截；一句话中间有填写线的，在线那里断成三段，各自翻译（2026-12-07 会话 3cc8c97e，保密协议首页、第 8 条）。
 * 改成同样长度的一串下划线字符，作为这一行的文字随文字排：段落照常成段，线跟着前后的字走，翻译时整句连同空位一起译。
 * 文字压在线上的（填了字的格、比文字长的下划线）、不挨着同一行文字的（签名线、分隔线）照旧
 */
function inlineFillLines(rules: HSeg[], free: Span[]): Span[] {
  const made: Span[] = [];
  for (let k = rules.length - 1; k >= 0; k--) {
    const h = rules[k];
    const row = free.filter((s) => !s.img && s.text.trim() && h.y >= s.baseline - 0.5 && h.y <= s.baseline + 0.35 * s.size);
    if (!row.length || row.some((s) => Math.min(h.x1, s.x1) - Math.max(h.x0, s.x0) > 1)) continue;
    const gapTo = (s: Span) => Math.max(h.x0 - s.x1, s.x0 - h.x1);
    const ref = row.reduce((a, b) => (gapTo(b) < gapTo(a) ? b : a));
    // 标签与线之间可以空一截（"Title:" 后的线与上一行 "Name:" 后的线从同一处起画）
    if (gapTo(ref) > 3 * ref.size || h.x1 - h.x0 < 1.5 * ref.size) continue;
    const uw = measureWord("_", ref.font, ref.bold, ref.italic, ref.size) ?? 0.5 * ref.size;
    const n = Math.max(3, Math.round((h.x1 - h.x0) / uw));
    made.push({
      text: "_".repeat(n), x0: h.x0, x1: h.x1, top: ref.top, bottom: ref.bottom, baseline: ref.baseline, size: ref.size, font: ref.font,
      bold: ref.bold, italic: ref.italic, color: ref.color, natural: n * uw, wordW: n * uw, spaceW: ref.spaceW, wordSpaceW: ref.wordSpaceW, rawFont: ref.rawFont,
      fill: true,
    });
    rules.splice(k, 1);
  }
  return made;
}

/**
 * 填好的表单（流式模式）：空位是文字层里的一串下划线（"Bank: ____"、"Date: ____"），填进去的值（"BANK OF CHINA (HONG KONG)
 * LIMITED"、"October 29, 2026"、账号）是事后叠印在下划线上的另一段文字，字体、字号往往不同（Arial 7–10 pt 压在 10–12 pt
 * 的正文下划线上），基线比下划线所在行高 1.5–4 pt。成行时两者横向重叠、基线又差得比同行容差大，被拆成两行：值单独成段，
 * 排在下划线那一行的上面或下面（"864" / "____ Branch"），或接在整串下划线后面（"____BANK OF CHINA …"）；翻译时值与它的
 * 标签分在两段，版面上值离开了线（2026-12-10 会话 8949e9fb，Bank Leumi 销户指令）。
 * 值改为写在线上：在值的左右端（按字宽找最近的字符边界）把下划线切开，中间那一截换成值的文字、带下划线，基线取下划线这一行；
 * 值前后剩下的下划线照旧，线的总长基本不变。
 * 只认这样的值：没有下划线、字号不超过线所在行的 1.3 倍、基线在线所在行基线以上 0.6 个字号到以下 0.15 个字号之间、
 * 六成以上的宽度压在同一串下划线上、几乎不压线外的字。压在别的字上的叠印（重复绘制的文字层）不在此列
 */
function spliceFilledValues(spans: Span[]): Span[] {
  const carriers = spans.filter((s) => !s.img && /_{3,}/.test(s.text) && s.x1 > s.x0);
  if (!carriers.length) return spans;
  const values = spans.filter((v) => !v.img && v.text.trim() && !v.text.includes("__") && v.x1 > v.x0 && !carriers.includes(v));
  if (!values.length) return spans;
  // 下划线串里各字符的横坐标（按目标字体的字宽分配实际宽度，同 splitUnderlinedParts）
  const geometry = new Map<Span, { chars: string[]; xs: number[]; runs: Array<[number, number]> }>();
  const geom = (c: Span) => {
    let g = geometry.get(c);
    if (g) return g;
    const chars = [...c.text];
    const ws = chars.map((ch) => measureWord(ch, c.font, c.bold, c.italic, c.size));
    const unit = ws.every((x) => x !== null && x > 0) ? (ws as number[]) : chars.map(() => 1);
    const total = unit.reduce((x, y) => x + y, 0);
    const xs = [c.x0];
    for (const u of unit) xs.push(xs[xs.length - 1] + (u / total) * (c.x1 - c.x0));
    const runs: Array<[number, number]> = [];
    for (let k = 0; k < chars.length; ) {
      if (chars[k] !== "_") { k++; continue; }
      let e = k;
      while (e < chars.length && chars[e] === "_") e++;
      if (e - k >= 3) runs.push([k, e]);
      k = e;
    }
    g = { chars, xs, runs };
    geometry.set(c, g);
    return g;
  };
  const ov = (a0: number, a1: number, b0: number, b1: number) => Math.max(0, Math.min(a1, b1) - Math.max(a0, b0));
  const placed = new Map<Span, Array<{ v: Span; run: [number, number] }>>();
  for (const v of values) {
    const w = v.x1 - v.x0;
    let best: { c: Span; run: [number, number]; d: number } | null = null;
    for (const c of carriers) {
      const lift = c.baseline - v.baseline;
      if (lift < -0.15 * c.size || lift > 0.6 * c.size || v.size > 1.3 * c.size) continue;
      if (ov(v.x0, v.x1, c.x0, c.x1) < 0.6 * w) continue;
      const { chars, xs, runs } = geom(c);
      for (const run of runs) {
        const on = ov(v.x0, v.x1, xs[run[0]], xs[run[1]]);
        if (on < 0.6 * w) continue;
        // 线外的字（"Branch"、"No."）几乎不能被压住
        let off = 0;
        for (let k = 0; k < chars.length; k++) if (chars[k] !== "_" && chars[k].trim()) off += ov(v.x0, v.x1, xs[k], xs[k + 1]);
        if (off > 0.15 * w) continue;
        if (!best || Math.abs(lift) < best.d) best = { c, run, d: Math.abs(lift) };
      }
    }
    if (!best) continue;
    const list = placed.get(best.c) ?? [];
    // 同一串线上的几个值彼此不重叠（日期的年、月、日各占一截）
    if (list.some((o) => ov(o.v.x0, o.v.x1, v.x0, v.x1) > 0.3 * Math.min(w, o.v.x1 - o.v.x0))) continue;
    list.push({ v, run: best.run });
    placed.set(best.c, list);
  }
  if (!placed.size) return spans;
  const replaced = new Map<Span, Span[]>();
  const used = new Set<Span>();
  for (const [c, list] of placed) {
    const { chars, xs } = geom(c);
    const width = c.x1 - c.x0;
    const nearest = (x: number, lo: number, hi: number) => {
      let k = lo;
      for (let i = lo; i <= hi; i++) if (Math.abs(xs[i] - x) < Math.abs(xs[k] - x)) k = i;
      return k;
    };
    const piece = (a: number, b: number): Span | null => {
      if (b <= a) return null;
      const text = chars.slice(a, b).join("");
      const f = (xs[b] - xs[a]) / width;
      return {
        ...c, text, x0: xs[a], x1: xs[b],
        natural: c.natural !== undefined ? c.natural * f : undefined,
        wordW: measureWord(text, c.font, c.bold, c.italic, c.size) ?? (c.wordW !== undefined ? c.wordW * f : undefined),
      };
    };
    const made: Span[] = [];
    let at = 0;
    for (const { v, run } of list.sort((p, q) => p.v.x0 - q.v.x0)) {
      const lo = Math.max(at, run[0]);
      let a = nearest(v.x0, lo, run[1]), b = nearest(v.x1, a, run[1]);
      // 值的前后只剩一个下划线的，并进值里（"_SWIFT: …" 看起来像打错的字）
      if (a - lo === 1) a = lo;
      if (run[1] - b === 1) b = run[1];
      if (b <= a) b = Math.min(run[1], a + 1);
      if (b <= a) continue;
      const before = piece(at, a);
      if (before) made.push(before);
      const shift = c.baseline - v.baseline;
      // 值占的是切下来的那一截线（按字符边界取整，比值本身略宽或略窄）：自然宽度按这一截算，不按差额给值加字距
      made.push({ ...v, x0: xs[a], x1: xs[b], top: v.top + shift, bottom: v.bottom + shift, baseline: c.baseline, underline: true, overlay: true,
        natural: xs[b] - xs[a], tracking: undefined });
      used.add(v);
      at = b;
    }
    const rest = piece(at, chars.length);
    if (rest) made.push(rest);
    replaced.set(c, made);
  }
  return spans.flatMap((s) => (used.has(s) ? [] : replaced.get(s) ?? [s]));
}

// ---------------------------------------------------------------------------
// 分栏检测
// ---------------------------------------------------------------------------

type LineSide = "cross" | "two" | "L" | "R";

/**
 * 分栏区域末尾、在左栏范围里却排在两栏之后的几行（信函正文分两栏，末尾的 "Yours faithfully," 落在左栏范围里、签署表上方）：
 * 按栏读，它们被读在右栏之前，译文里“谨上”插进了第 19 条那句话的中间（Bank Leumi 销户指示第 11 页，2026-12-11）。
 * 判断：左栏某一行话没说完（行末不是句号、冒号、分号、问号、叹号），下面隔着一个空行；右栏第一行小写字母开头，接着这句话往下说——
 * 左栏的文字在这一行就转到了右栏。这一行下面的几行（最多 4 行，都只在左栏、都低于右栏的最后一行）不在两栏的文字流里，
 * 是两栏之后的通栏文字。这几行与栏内正文同一字号（页底小字的注释另有规则），且本页这一段下面没有别的左栏正文
 * （左栏在表格、图下面接着排时，表题上面那行没说完的话接在表格下面，不是接到右栏：outlined-table）。
 * 返回 seg 末尾这样的行数（没有时 0）
 */
function afterColumns(seg: Line[], ks: LineSide[], x: number): number {
  const side = (l: Line, left: boolean) => l.spans.filter((s) => ((s.x0 + s.x1) / 2 < x) === left).sort((p, q) => p.x0 - q.x0);
  const rIdx = ks.flatMap((k, n) => (k === "R" || k === "two" ? [n] : []));
  if (!rIdx.length) return 0;
  const rBottom = Math.max(...rIdx.map((n) => seg[n].bottom));
  // 末尾只在左栏、低于右栏最后一行的几行
  let t = seg.length;
  while (t > 0 && ks[t - 1] === "L" && seg[t - 1].top > rBottom) t--;
  // 从下往上找空行：空行下面（最多 4 行）是候选，空行上面最近的一行左栏文字是转到右栏的那一行
  for (let s = seg.length - 1; s >= Math.max(t, seg.length - 4, 1); s--) {
    let p = s - 1;
    while (p >= 0 && ks[p] === "R") p--;
    if (p < 0) return 0;
    const left = side(seg[p], true);
    if (seg[s].top - Math.max(...left.map((sp) => sp.bottom)) <= 0.8 * seg[s].size) continue;
    // 与栏内正文同一字号：页底小字的注释、DOI（期刊首页）不在此列，由首页栏底注释的规则处理
    const bodySize = Math.max(...left.map((sp) => sp.size));
    if (seg.slice(s).some((l) => l.size < 0.92 * bodySize || l.size > 1.15 * bodySize)) return 0;
    const prevText = left.map((sp) => sp.text).join(" ").trim().replace(/["'”’)\]）」』]+$/u, "");
    if (!prevText || /[.!?:;。！？：；]$/u.test(prevText)) return 0;
    // 右栏第一行，要在这一行之上（右栏顶上）
    const r0 = rIdx[0];
    if (r0 >= p) return 0;
    const rText = side(seg[r0], false).map((sp) => sp.text).join(" ").trim().replace(/^["'“‘(（]+/u, "");
    return /^[a-z]/.test(rText) ? seg.length - s : 0;
  }
  return 0;
}

function classify(l: Line, x: number): LineSide {
  if (l.spans.some((s) => s.x0 < x - 1 && s.x1 > x + 1)) return "cross";
  const left = l.spans.filter((s) => (s.x0 + s.x1) / 2 < x), right = l.spans.filter((s) => (s.x0 + s.x1) / 2 >= x);
  if (left.length && right.length) {
    const gap = Math.min(...right.map((s) => s.x0)) - Math.max(...left.map((s) => s.x1));
    // 栏间距可能只有一个字宽（LaTeX 默认 10pt）：两端对齐的词间距通常小于 0.8 个字宽
    return gap < 0.8 * l.size ? "cross" : "two";
  }
  return left.length ? "L" : "R";
}

/**
 * 分栏检测：寻找一条纵向空白（栏间距），使尽可能多的行在其两侧都有文字而不跨越它。
 * 之后按行的纵向顺序切带：不跨越栏间距、且含至少 2 行"两侧都有文字"的连续行才算分栏带，
 * 这样页首的通栏标题/摘要与下面的双栏正文可以共存于同一页。
 */
export function detectGutter(lines: Line[], r: Region): { g0: number; g1: number; x: number } | null {
  if (lines.length < 6) return null;
  const W = r.x1 - r.x0;
  // 逐点打分：左侧整行都在 x 左边的"长行"数、右侧整行都在 x 右边的"长行"数取较小者，减去跨越 x 的行数。
  // 不要求左右两栏的基线对齐（很多双栏文档两栏基线并不对齐），取最高分区间的中点作为分栏线。
  const scores: Array<{ x: number; two: number; eff: number }> = [];
  for (let x = r.x0 + 0.3 * W; x <= r.x0 + 0.7 * W; x += 1) {
    let L = 0, R = 0, cross = 0, two = 0;
    for (const l of lines) {
      const k = classify(l, x);
      if (k === "cross") { cross++; continue; }
      const left = l.spans.filter((s) => (s.x0 + s.x1) / 2 < x), right = l.spans.filter((s) => (s.x0 + s.x1) / 2 >= x);
      // 左边只有紧挨着 x 的一小段（右栏里按网格对齐的国家代码清单 "AE, AG, AL…"，第一个代码落在 x 左边）：
      // 这是从 x 左边不远处起头、跨过 x 的一行，不是左右两栏各有文字
      if (k === "two" && Math.min(...left.map((s) => s.x0)) > r.x0 + 0.5 * (x - r.x0)) { cross++; continue; }
      if (k === "two") two++;
      if (left.length && Math.max(...left.map((s) => s.x1)) - r.x0 > 0.2 * W) L++;
      if (right.length && r.x1 - Math.min(...right.map((s) => s.x0)) > 0.2 * W) R++;
    }
    // 两种证据取其大：两侧同行都有文字的行数（页首有通栏内容时可靠），或左右长行数减去跨栏行数（两栏基线不对齐时可靠）。
    // eff：再减去横跨这里的行数。扫描件的 OCR 文字字距很宽、日文按字格排版、国家代码这类清单按网格对齐，
    // 栏内的字距空隙也会连成一条"竖向空白"，两侧都有文字的行数甚至比真正的栏间距还多——但总有大量的行横跨它；
    // 真正的栏间距只被通栏的标题等少数行跨越
    scores.push({ x, two: Math.max(two, Math.min(L, R) - cross), eff: Math.max(two, Math.min(L, R)) - cross });
  }
  const top = Math.max(0, ...scores.map((s) => s.two));
  if (top < 4 || top < 0.15 * lines.length) return null;
  // 候选：eff 接近最高的位置；其中取离版心中线最近的（两栏版式大多对称；右栏的条目编号与正文之间的空隙也几乎不被跨越，
  // 但它偏在一侧），再取 eff 高的、连续区间长的
  const maxEff = Math.max(...scores.map((sc) => sc.eff));
  const nearEff = (sc: { eff: number }) => sc.eff >= maxEff - Math.max(2, 0.2 * Math.abs(maxEff));
  const mid = (r.x0 + r.x1) / 2;
  type Run = { a: number; b: number; two: number; eff: number };
  const center = (c: Run) => Math.abs((scores[c.a].x + scores[c.b].x) / 2 - mid);
  const better = (c: Run, o: Run) => {
    if (Math.abs(center(c) - center(o)) > 4) return center(c) < center(o);
    return c.eff !== o.eff ? c.eff > o.eff : c.b - c.a > o.b - o.a;
  };
  let bestRun: Run | null = null;
  for (let i = 0; i < scores.length; ) {
    const sc = scores[i];
    if (!nearEff(sc)) { i++; continue; }
    let j = i;
    while (j + 1 < scores.length && scores[j + 1].two === sc.two && scores[j + 1].eff === sc.eff) j++;
    const run = { a: i, b: j, two: sc.two, eff: sc.eff };
    if (!bestRun || better(run, bestRun)) bestRun = run;
    i = j + 1;
  }
  if (!bestRun || bestRun.two < 4 || bestRun.two < 0.15 * lines.length) return null;
  const best = { x: (scores[bestRun.a].x + scores[bestRun.b].x) / 2, two: bestRun.two };
  if (bestRun.eff <= 0) {
    // 横跨这条线的行不比被它分开的行少：要有成片的双栏（上下相连的 4 行以上两侧都有文字，中间没有横跨的行）才算分栏。
    // 按制表位对齐的清单（附图标记说明：每行几组"部件名，编号"）里，隔几行就有两三行的空隙上下对齐，
    // 当成分栏后这几行被拆成左右两栏，读序错乱
    let run = 0, longest = 0;
    for (const l of [...lines].sort((a, b) => a.top - b.top)) {
      const k = classify(l, best.x);
      if (k === "cross") run = 0;
      else if (k === "two") longest = Math.max(longest, ++run);
    }
    if (longest < 4) return null;
  }
  // 不跨栏的行：分栏线左侧 / 右侧的文字片段
  const parts: Array<{ l: Line; L: Span[]; R: Span[] }> = [];
  for (const l of lines) {
    if (classify(l, best.x) === "cross") continue;
    parts.push({ l, L: l.spans.filter((s) => (s.x0 + s.x1) / 2 < best.x), R: l.spans.filter((s) => (s.x0 + s.x1) / 2 >= best.x) });
  }
  const Ls = parts.filter((p) => p.L.length), Rs = parts.filter((p) => p.R.length);
  const endL = (p: { L: Span[] }) => Math.max(...p.L.map((s) => s.x1)), startR = (p: { R: Span[] }) => Math.min(...p.R.map((s) => s.x0));
  const g0 = edgeOf(Ls.map(endL), "max"), g1 = edgeOf(Rs.map(startR), "min");
  if (g1 - g0 < 6) return null;
  // 栏间距必须真是空白，两栏里必须是成段的正文。签字区、表单里左右并排的短标签（"(Signature)      (Signature)"）、
  // 无框表格的表头也是"两侧都有文字"的行，几行就够上面的打分门槛；误判成分栏后，栏边界与这些标签对不上
  // （左栏只到编号"1."的行尾），标签被挤出栏外、整片错位。这类行按单栏 + 制表位还原才对：
  //   - 文字伸进栏间距（越过左栏右边界 / 右栏左边界）的行不能多：真正的分栏只有个别长网址、悬挂标点越界；
  //   - 两栏都要有排满整栏的行（至少一半，最多要求 3 行）：并排的短标签、编号列排不满栏
  const tol = (l: Line) => Math.max(3, 0.5 * l.size);
  const intrude = parts.filter(({ l }) => l.spans.some((s) => s.x1 > g0 + tol(l) && s.x0 < g1 - tol(l))).length;
  if (intrude > Math.max(2, 0.2 * parts.length)) return null;
  const colL = g0 - Math.min(...Ls.flatMap((p) => p.L.map((s) => s.x0))), colR = Math.max(...Rs.flatMap((p) => p.R.map((s) => s.x1))) - g1;
  if (colL < 0.15 * W || colR < 0.15 * W) return null;
  const fullL = Ls.filter((p) => endL(p) <= g0 + tol(p.l) && endL(p) - Math.min(...p.L.map((s) => s.x0)) >= 0.6 * colL).length;
  const fullR = Rs.filter((p) => startR(p) >= g1 - tol(p.l) && Math.max(...p.R.map((s) => s.x1)) - startR(p) >= 0.6 * colR).length;
  const need = (n: number) => Math.min(3, Math.ceil(0.5 * n));
  if (fullL < need(Ls.length) || fullR < need(Rs.length)) return null;
  return { g0, g1, x: best.x };
}

// ---------------------------------------------------------------------------
// 整体
// ---------------------------------------------------------------------------

/**
 * 画成短横线的破折号（参考文献里表示"同上作者"的 "——"、排版软件画的长破折号）：
 * 位于某行文字的字身中部（基线上 0.15–0.65 字号）、处在两段文字之间的空隙里、长度 1–6 个字号 → 还原成 "—" 字符。
 * 否则它既不是文字的下划线 / 删除线，也不构成表格，会被丢掉
 */
function dashRules(pg: PageModel): void {
  const keep: typeof pg.segs = [];
  const added: Span[] = [];
  for (const g of pg.segs) {
    const y = (g.y0 + g.y1) / 2, len = g.x1 - g.x0;
    const row = g.horizontal && g.width <= 1.5 ? pg.spans.filter((s) => s.text.trim() && !s.img && y > s.baseline - 0.65 * s.size && y < s.baseline - 0.15 * s.size) : [];
    const near = row.filter((s) => s.x1 > g.x0 - 2.5 * s.size && s.x0 < g.x1 + 2.5 * s.size);
    const ref = near[0];
    const overlapped = row.some((s) => Math.min(s.x1, g.x1) - Math.max(s.x0, g.x0) > 0.5);
    // 分数线：正上方和正下方都紧挨着文字（分子、分母），不是破折号
    const stacked = (above: boolean) => pg.spans.some((s) => s.text.trim() && s.x1 > g.x0 && s.x0 < g.x1 &&
      (above ? s.baseline <= y + 0.5 && s.baseline > y - 1.2 * s.size : s.top >= y - 1 && s.top < y + 1.2 * s.size));
    if (!ref || overlapped || len < 0.8 * ref.size || len > 6 * ref.size || (stacked(true) && stacked(false))) { keep.push(g); continue; }
    const n = Math.max(1, Math.round(len / ref.size)); // 长破折号宽 1 个字号
    added.push({ ...ref, text: "\u2014".repeat(n), x0: g.x0, x1: g.x1, bold: false, italic: false, natural: n * ref.size, wordW: n * ref.size, img: undefined, type3: undefined });
  }
  if (added.length) { pg.segs = keep; pg.spans = [...pg.spans, ...added]; }
}

/** 复选框字符的字体：与 Word 自带的复选框内容控件相同（☐ / ☒ 用 MS Gothic） */
const CHECKBOX_FONT = "MS Gothic";

/**
 * 表单里画出来的复选框（合同、申请表的勾选项）：四条边围成的小方框 → "☐"，框里画了勾 / 叉的 → "☒"。
 * 方框的上下边太短，既不是下划线也构不成表格，原先被丢掉、只剩左右两条竖线（"| |"）；流式模式下整个方框都不见了。
 * 还原成字符后随文字排版，在 Word 里也能直接改成 ☒ 打勾。
 * 条件：边长 4–20pt、近似正方形、四边齐全；不与其他线相连（表格的格子、连成一排的输入方格留给表格识别）；
 * 框里没有文字、色块、图片；同一行有文字（取它的字号与基线）。
 * 同样大小、孤立的方框但不是复选框（框住的字母 / 编号、同一行没有文字）：返回它的四条边，由调用方画成完整的方框
 */
function checkBoxes(pg: PageModel): Seg[] {
  type B = { x0: number; y0: number; x1: number; y1: number };
  const mid = (a: number, b: number) => (a + b) / 2;
  const near = (a: number, b: number) => Math.abs(a - b) <= 1.5;
  const same = (a: Seg, b: Seg) => a.horizontal === b.horizontal && near(a.x0, b.x0) && near(a.x1, b.x1) && near(a.y0, b.y0) && near(a.y1, b.y1);
  const H = pg.segs.filter((s) => s.horizontal), V = pg.segs.filter((s) => !s.horizontal);
  const goneSegs = new Set<Seg>(), gonePaths = new Set<PathBox>();
  const added: Span[] = [], frames: Seg[] = [];
  let marked = 0;
  for (const top of H) {
    const w = top.x1 - top.x0, yT = mid(top.y0, top.y1);
    if (goneSegs.has(top) || w < 4 || w > 20) continue;
    // 底边与两条竖边：竖边要恰好连起上下两条边（一列上下紧挨的方框，下一个框的顶边不能当成这个框的底边）
    let found: { box: B; sides: Seg[] } | null = null;
    for (const bottom of H) {
      const yB = mid(bottom.y0, bottom.y1);
      if (bottom === top || goneSegs.has(bottom) || !near(bottom.x0, top.x0) || !near(bottom.x1, top.x1) || yB - yT < 0.7 * w || yB - yT > 1.4 * w) continue;
      const side = (x: number) => V.find((v) => !goneSegs.has(v) && near(mid(v.x0, v.x1), x) && near(v.y0, yT) && near(v.y1, yB));
      const l = side(top.x0), r = side(top.x1);
      if (l && r) { found = { box: { x0: top.x0, y0: yT, x1: top.x1, y1: yB }, sides: [top, bottom, l, r] }; break; }
    }
    if (!found) continue;
    const { box, sides } = found;
    const pad = 1.5;
    const touches = (b: B) => b.x1 > box.x0 - pad && b.x0 < box.x1 + pad && b.y1 > box.y0 - pad && b.y0 < box.y1 + pad;
    const within = (b: B) => b.x0 >= box.x0 - pad && b.x1 <= box.x1 + pad && b.y0 >= box.y0 - pad && b.y1 <= box.y1 + pad;
    // 四条边（同一条边描了两遍的也算）之外，不能再有线段碰到方框
    const edges = pg.segs.filter((s) => sides.some((e) => same(s, e)));
    if (pg.segs.some((s) => !edges.includes(s) && touches(s))) continue;
    // 框上的勾 / 叉（斜线、曲线，勾常常伸出框外一点）：打了勾的复选框。与更大的图形相连的不是复选框；
    // 圆角方框角上的小圆弧不是勾
    const h = box.y1 - box.y0, cy = mid(box.y0, box.y1);
    const marks = pg.paths.filter((p) => (p.diagonal || p.curved) && touches(p) && Math.max(p.x1 - p.x0, p.y1 - p.y0) >= 0.3 * Math.min(w, h));
    const reach = { x0: box.x0 - 0.5 * w, y0: box.y0 - 0.5 * h, x1: box.x1 + 0.5 * w, y1: box.y1 + 0.5 * h };
    if (marks.some((p) => p.x0 < reach.x0 || p.x1 > reach.x1 || p.y0 < reach.y0 || p.y1 > reach.y1)) continue;
    const inBox = (s: Span) => mid(s.x0, s.x1) > box.x0 && mid(s.x0, s.x1) < box.x1 && mid(s.top, s.bottom) > box.y0 && mid(s.top, s.bottom) < box.y1;
    const occupied = pg.spans.some((s) => s.text.trim() && inBox(s)) || pg.fills.some(within) || pg.images.some(within);
    // 同一行的文字：竖直方向覆盖方框中心，字号与方框相称
    const row = occupied ? [] : pg.spans.filter((s) => s.text.trim() && !s.img && s.top < cy && s.bottom > cy && h >= 0.4 * s.size && h <= 1.6 * s.size);
    edges.forEach((s) => goneSegs.add(s));
    if (!row.length) {
      // 不是复选框：上下边留在线段里会被丢掉（或被当成框内文字的下划线），只剩左右两条竖线——改由调用方画出四条边
      frames.push(...sides);
      continue;
    }
    const dist = (s: Span) => Math.max(s.x0 - box.x1, box.x0 - s.x1);
    const ref = row.reduce((a, b) => (dist(b) < dist(a) ? b : a));
    for (const p of pg.paths) if (within(p) || marks.includes(p)) gonePaths.add(p);
    // 勾 / 叉在提取时记作"未能转换的矢量图形"，现在已还原
    marked += marks.filter((p) => (p.x1 - p.x0) * (p.y1 - p.y0) > 4).length;
    added.push({
      text: marks.length ? "☒" : "☐", x0: box.x0, x1: box.x1, top: ref.top, bottom: ref.bottom, baseline: ref.baseline, size: ref.size,
      font: CHECKBOX_FONT, bold: false, italic: false, color: top.color,
      natural: box.x1 - box.x0, wordW: ref.size, spaceW: ref.spaceW, wordSpaceW: ref.wordSpaceW,
    });
  }
  if (!goneSegs.size) return frames;
  pg.segs = pg.segs.filter((s) => !goneSegs.has(s));
  pg.paths = pg.paths.filter((p) => !gonePaths.has(p));
  pg.vectorShapes = Math.max(0, pg.vectorShapes - marked);
  if (added.length) pg.spans = [...pg.spans, ...added];
  return frames;
}

/** unread：没有文字层、看得出是成行文字的页（页序号，从 0 起）；它们的整页图在 Word 里标上 pdf2word-page N */
export function buildDocModel(pages0: PageModel[], opts: { mode?: LayoutMode; raster?: boolean; unread?: ReadonlySet<number>; scanBlocks?: boolean } = {}): DocModel {
  // 识别渲染区域时会从页面中移除元素：在副本上进行，原始提取结果保持不变（用于完整性校验、失败时回退）
  // 识别时会从页面中移除元素、插入行内公式：总在副本上进行，失败回退时原始结果不受影响
  const pages = pages0.map((p) => ({ ...p }));
  // 识别文字层把短词拆成一个个字母（"t o a video"、"i t i s possible"、"o f"、"b e applied"）：拼回原词
  for (const pg of pages) if (pg.scan) pg.spans = pg.spans.map((sp) => { const text = joinOcrLetters(sp.text); return text === sp.text ? sp : { ...sp, text }; });
  const allText = pages0.map((p) => p.spans.map((s) => s.text).join(" ")).join("\n");
  const ctx: Ctx = { mode: opts.mode ?? "exact", spacing: new Map(), words: collectWords(allText), hyphenated: new Set(), counts: wordCounts(allText), softHyphens: 0 };
  // 行尾断开的写法不算"本身带连字符"：只收集行中间出现的
  ctx.hyphenated = collectHyphenated(pages0.map((p) => p.spans.map((s) => s.text.replace(/[A-Za-z]+-\s*$/, "")).join(" ")).join("\n"));
  const flow = ctx.mode === "flow";
  const pageW = pages[0]?.width ?? 595, pageH = pages[0]?.height ?? 842;

  // 正文字号 / 字体（按字符数的众数）：用于识别图注、公式
  const sizeN = new Map<number, number>(), baseN = new Map<string, number>();
  for (const pg of pages) for (const s of pg.spans) {
    const n = s.text.replace(/\s/g, "").length;
    sizeN.set(s.size, (sizeN.get(s.size) ?? 0) + n);
    if (!s.math) baseN.set(rawBase(s), (baseN.get(rawBase(s)) ?? 0) + n);
  }
  const top1 = <K,>(m: Map<K, number>) => [...m.entries()].sort((a, b) => b[1] - a[1])[0]?.[0];
  const bodyBase = top1(baseN) ?? "";
  const mathCtx: MathCtx = { bodySize: top1(sizeN) ?? 10, bodyBase, bodyIsTeX: /^(CM|SF|LM|EC)/.test(bodyBase) };
  const rasterText: string[] = [];
  let figureCount = 0, equationCount = 0, inlineMathCount = 0, iconCount = 0;

  // 水印（watermark.ts）：每页重复的浅色大图形先拿出来写进页眉，不参与下面的矢量图、关系图识别
  const watermark = flow ? takeWatermark(pages) : undefined;

  // 扫描页的位图层（见 scanLayer.ts）：可编辑排版下，文字画在位图上面的页不把整页位图垫在文字下面
  // 逐页保留排版只用表单页的做法（格线图垫底、每行文字按原位置一个文本框）：原来表单页的字按普通段落排在整页扫描图上，
  // 左右并排的两栏说明交错成行、行距撑开，页底的"Name and mailing address of the ISA""Form PCT/ISA/210"被挤到下一页
  // （2026-12-16 WO2017038541A1 英文检索报告，100 页变 101 页）。其他扫描页照旧整页垫底、文字按段落排
  const scanPlan = planScanPages(pages);

  // 关系图 / 流程图页（diagram.ts）：图形按原样写成 Word 图形，文字放进原位文本框，不参与下面的分栏、表格、正文识别。
  // 多页重复出现在页顶 / 页底同一高度的行（页眉页脚）不放进文本框，照常按页眉页脚处理
  const diagrams = new Map<PageModel, DiagramPlan>();
  {
    const bandKey = (pg: PageModel, sp: Span) => {
      if (sp.top > 0.12 * pg.height && sp.bottom < 0.88 * pg.height) return "";
      return `${Math.round(sp.baseline / 3)}|${sp.text.replace(/\s+/g, "").replace(/\d+/g, "#")}`;
    };
    const seen = new Map<string, Set<number>>();
    for (const pg of pages) for (const sp of pg.spans) {
      const k = bandKey(pg, sp);
      if (!k) continue;
      if (!seen.has(k)) seen.set(k, new Set());
      seen.get(k)!.add(pg.index);
    }
    for (const pg of pages) {
      if (scanPlan.has(pg) || pageBackgrounds(pg).length || opts.unread?.has(pg.index) || !pg.vectors?.length) continue;
      const ruled = detectTables(pg);
      const tables: Box[] = [...ruled.tables, ...detectRuledTables(pg, ruled.used, new Set(ruled.tables.flatMap((t) => t.spans)))].map((t) => ({ x0: t.x0, y0: t.y0, x1: t.x1, y1: t.y1 }));
      const plan = planDiagram(pg, { tables, furniture: (sp) => { const k = bandKey(pg, sp); return !!k && (seen.get(k)?.size ?? 0) >= 2; } });
      if (plan) diagrams.set(pg, plan);
    }
  }
  const diagramStats = { pages: [...diagrams.values()].map((d) => d.page), shapes: [...diagrams.values()].reduce((a, d) => a + d.shapes.length, 0), boxes: [...diagrams.values()].reduce((a, d) => a + d.boxes.length, 0) };
  const scanStats = { textPages: [] as number[], formPages: [] as number[], blocks: 0, inline: 0, formWords: 0, furniture: 0, stray: 0, pageNumbers: 0, header: 0, blockPages: [] as number[], textBlocks: 0 };

  // 全文共识的栏间距（与下面分栏时的共识同一做法：≥ 20% 的文字页测得出栏间距时取其中位数），释义清单检测用：
  // 本页自己测不出栏间距、却会按共识被切成两栏的释义页（LTB-07 第 7 页）
  const docGutterX = (() => {
    const ls = pages.filter((pg) => !diagrams.has(pg)).map((pg) => buildLines(pg.spans.filter((sp) => sp.text.trim() && !sp.img)));
    const found = ls.filter((l) => l.length >= 6).map((l) => detectGutter(l, { x0: Math.min(...l.map((x) => x.x0)), x1: Math.max(...l.map((x) => x.x1)) }));
    const xs = found.filter((g): g is NonNullable<typeof g> => !!g).map((g) => g.x).sort((a, b) => a - b);
    return xs.length && xs.length >= 0.2 * found.length ? xs[Math.floor(xs.length / 2)] : undefined;
  })();
  // 会被切成两栏的释义清单的词条、释义起点（表格里的文字不算）
  const listCols: DefinitionCols[] = [];
  for (const pg of pages) if (!pageBackgrounds(pg).length && !diagrams.has(pg)) detectDefinitionList(pg, new Set(detectTables(pg).tables.flatMap((t) => t.spans)), docGutterX, [], listCols);

  // 预处理：矢量图（渲染为图片）、表格、装饰线
  const pre = pages.map((pg) => {
    let figures: ImageBox[] = [];
    // 关系图页：图形和文本框都在 diagram 里；页上的图片（徽标）按原位置放在组合上面；没放进文本框的字（页眉页脚）照常处理
    const diagram = diagrams.get(pg);
    if (diagram) {
      pg.spans = pg.spans.filter((sp) => !diagram.used.has(sp));
      // 线条、色块都在组合里：不再另画（逐行一致模式会把它们也写成图形）
      pg.images = []; pg.segs = []; pg.fills = []; pg.paths = [];
      // 图形都保留了：不再计入"未能转换的矢量图形"
      pg.vectorShapes = 0;
      return { pg, tables: [], free: pg.spans, rules: [], figures: [], frames: [], bgs: [], formLines: undefined as Line[] | undefined, scanBlocks: undefined as NonNullable<Para["textBoxes"]> | undefined, diagram };
    }
    // 整页的扫描图 / 底图：作为页面背景单独处理，不参与图片、组图、版心的识别
    let bgs = pageBackgrounds(pg);
    if (bgs.length) { const b = new Set(bgs); pg.images = pg.images.filter((im) => !b.has(im)); }
    // 没有文字层、看得出是成行文字的扫描页，可编辑排版下要求分块时（opts.scanBlocks）：整页图换成抹掉了字的底图
    // （pdf2word-scan N，附图、条码、表格线留着），每块文字一个原位文本框，框里先放这块的原图（pdf2word-text N.K），
    // 调用方识别后换成文字，翻译后文字仍在原来的位置
    const blocks = flow && opts.scanBlocks && opts.unread?.has(pg.index) && pg.scan?.textBlocks?.blocks.length ? pg.scan.textBlocks : undefined;
    if (blocks && bgs.includes(pg.scan!.image)) {
      const whole = pg.scan!.image;
      // 底图上附图的范围（占整张图的比例）和是不是表单页，写进图的说明（descr）：调用方只翻译附图范围里留在底图上的字（1.4.16）。
      // 1988 年 Form 4562（2026-12-07 会话 0fa90e58）：表单底图上没拆下来的"Business or activity…"、手写的"Helicopter"、
      // 反白的"Part I"被当成图里的字，译文"营业活动 直升机""第一部分"按大字重画，伸出表格左边线、压在第一部分的标题上
      const gw = whole.x1 - whole.x0 || 1, gh = whole.y1 - whole.y0 || 1, r4 = (v: number) => Math.round(Math.min(1, Math.max(0, v)) * 10000) / 10000;
      const figs = (blocks.figures ?? []).map((g) => [r4((g.x0 - whole.x0) / gw), r4((g.y0 - whole.y0) / gh), r4((g.x1 - whole.x0) / gw), r4((g.y1 - whole.y0) / gh)]);
      const bg: ImageBox = { ...whole, png: blocks.background, role: "scan", pageNo: pg.index + 1, alt: JSON.stringify({ figures: figs, form: !!blocks.form }) };
      scanStats.blockPages.push(pg.index + 1);
      scanStats.textBlocks += blocks.blocks.length;
      // 文字层里另外加的字（页码、页眉）：不在扫描图里，各按原位置放进自己的文本框，照原样保留（见 nativeTextBoxes）
      const native = pg.scan!.separateText ? nativeTextBoxes(pg) : [];
      return { pg, tables: [], free: [], rules: [], figures: [], frames: [], bgs: bgs.map((im) => (im === whole ? bg : im)), formLines: undefined as Line[] | undefined, scanBlocks: [...blocks.blocks.map((b, k) => scanBlockBox(b, pg.index + 1, k + 1)), ...native], diagram: undefined as DiagramPlan | undefined };
    }
    // 没有文字层、看得出是成行文字的扫描页：整页图标上页码，调用方识别出文字后可以替换
    if (opts.unread?.has(pg.index)) for (const im of bgs) { im.role = "page"; im.pageNo = pg.index + 1; }
    const plan = scanPlan.get(pg);
    if (plan) {
      const whole = pg.scan!.image;
      bgs = bgs.filter((im) => im !== whole);
      pg.images = pg.images.filter((im) => im !== whole);
      scanStats.furniture += plan.furniture;
      scanStats.header += plan.header.size;
      if (plan.form) {
        // 表单页：线框和框里的字合起来才看得懂。扫描图（识别出的字已从图里抹掉，剩下格线）整页垫在下面，
        // 每行文字按原位置放进文本框（独占一页）：翻译只换文字，格线和位置不动
        scanStats.formPages.push(pg.index + 1);
        // 格里没被识别成文字的词（只在扫描图里）：从格线图上取出来（垫底的换成抹掉它们的图），作为行内小图片放回原位、
        // 进那一行的文本框，标成 pdf2word-glyph，调用方识别成文字后和格里的字一样翻译
        const words = pg.scan!.formWords;
        const bg: ImageBox = words ? { ...whole, png: words.background } : whole;
        bg.role = "form";
        bg.pageNo = pg.index + 1;
        if (words) {
          const real = pg.spans.filter((sp) => sp.text.trim());
          const sizes = real.map((sp) => sp.size).sort((a, b) => a - b);
          const usual = sizes.length ? sizes[Math.floor(sizes.length / 2)] : 10;
          const added: Span[] = [];
          for (const p of words.pieces) {
            const im: ImageBox = { x0: p.x0, y0: p.y0, x1: p.x1, y1: p.y1, png: p.png, pxW: p.pxW, pxH: p.pxH, scan: p.kind, role: "glyph", ...(p.line ? { line: p.line } : {}) };
            // 独占一处的词：字号取本页文字的众数，基线在词的下沿
            const size = p.line?.size ?? usual, baseline = p.line?.baseline ?? p.y1;
            const near = (sp: Span) => Math.abs(sp.baseline - baseline) + Math.max(0, sp.x0 - p.x1, p.x0 - sp.x1) / 100;
            const ref = real.length ? real.reduce((a, b) => (near(b) < near(a) ? b : a)) : undefined;
            added.push({
              text: "\uFFFC", x0: p.x0, x1: p.x1, top: baseline - 0.75 * size, bottom: baseline + 0.22 * size, baseline, size,
              font: ref?.font ?? "SimSun", bold: false, italic: false, color: "000000", natural: p.x1 - p.x0, wordW: p.x1 - p.x0,
              spaceW: ref?.spaceW ?? 0.25 * size, wordSpaceW: ref?.wordSpaceW, img: im,
            });
          }
          pg.spans = [...pg.spans, ...added];
          scanStats.formWords += added.length;
        }
        return { pg, tables: [], free: [], rules: [], figures: [], frames: [], bgs: [bg], formLines: buildLines(pg.spans.filter((sp) => sp.text.trim())), scanBlocks: undefined as NonNullable<Para["textBoxes"]> | undefined, diagram: undefined as DiagramPlan | undefined };
      } else {
        scanStats.textPages.push(pg.index + 1);
        const real = pg.spans.filter((sp) => sp.text.trim());
        const tx0 = Math.min(...real.map((sp) => sp.x0)), tx1 = Math.max(...real.map((sp) => sp.x1));
        if (plan.pageNumber) {
          // 印成图的页码：换成这一页的页码文字，由页眉页脚的处理认成页码、写成页码域
          const { box, text } = plan.pageNumber;
          const size = Math.round((box.y1 - box.y0) / 0.72 * 2) / 2;
          const ref = real[0];
          pg.spans.push({
            text, x0: box.x0, x1: box.x1, top: box.y1 - 0.75 * size, bottom: box.y1 + 0.22 * size, baseline: box.y1, size,
            font: ref.font, bold: false, italic: false, color: "000000", natural: box.x1 - box.x0, wordW: box.x1 - box.x0, spaceW: ref.spaceW, wordSpaceW: ref.wordSpaceW,
          });
          scanStats.pageNumbers++;
        }
        for (const im of plan.images) {
          if (plan.header.has(im)) {
            // 每页都一样的页眉页脚块：在页眉页脚区域，由页眉页脚的处理写进 Word 页眉页脚
            pg.images.push(im);
          } else if (im.line) {
            im.role = "glyph";
            // 落在文字行里的漏认字：作为行内图片插回那一行
            const ref = real.reduce((a, b) => (Math.abs(b.baseline - im.line!.baseline) + Math.max(0, b.x0 - im.x1, im.x0 - b.x1) / 100 < Math.abs(a.baseline - im.line!.baseline) + Math.max(0, a.x0 - im.x1, im.x0 - a.x1) / 100 ? b : a));
            const size = im.line.size;
            pg.spans.push({
              text: "\uFFFC", x0: im.x0, x1: im.x1, top: im.line.baseline - 0.75 * size, bottom: im.line.baseline + 0.22 * size, baseline: im.line.baseline, size,
              font: ref.font, bold: false, italic: false, color: "000000", natural: im.x1 - im.x0, wordW: im.x1 - im.x0, spaceW: ref.spaceW, wordSpaceW: ref.wordSpaceW, img: im,
            });
            scanStats.inline++;
          } else if (im.scan === "glyphs" && im.x1 - im.x0 <= 16 && im.y1 - im.y0 <= 16) {
            // 换到下一行行首、独占一行的标点（句末的"。"）：接在上一行末尾，作为行内图片。
            // 其余不挨着任何一行文字的零散墨迹（污点、重影）不保留
            const own = real.some((sp) => Math.min(sp.bottom, im.y1) - Math.max(sp.top, im.y0) > 0);
            const above = own ? [] : real.filter((sp) => sp.baseline <= im.y0 + 1 && im.y0 - sp.baseline <= 2.2 * sp.size);
            const last = above.length ? Math.max(...above.map((sp) => sp.baseline)) : NaN;
            const row = above.filter((sp) => Math.abs(sp.baseline - last) < 1);
            const end = row.reduce<Span | undefined>((a, b) => (!a || b.x1 > a.x1 ? b : a), undefined);
            // 在行首：不比上一行的起点靠右两个字以上（段落编号栏右边、悬在正文左边的句号也算）
            if (end && im.x0 <= Math.min(...row.map((sp) => sp.x0)) + 2 * end.size) {
              im.role = "glyph";
              const w = im.x1 - im.x0, x0 = end.x1 + 0.3;
              pg.spans.push({
                text: "\uFFFC", x0, x1: x0 + w, top: end.baseline - 0.75 * end.size, bottom: end.baseline + 0.22 * end.size, baseline: end.baseline, size: end.size,
                font: end.font, bold: false, italic: false, color: "000000", natural: w, wordW: w, spaceW: end.spaceW, wordSpaceW: end.wordSpaceW, img: im,
              });
              scanStats.inline++;
            } else scanStats.stray++;
          } else if (im.x1 <= tx0 - 2 || im.x0 >= tx1 + 2) {
            // 版心左右之外的（页边的竖排条码）：首页固定在原位置，其余页不要（与页边的装饰线条同样处理）
            if (pg.index === pages[0].index) { im.pinned = true; pg.images.push(im); scanStats.blocks++; } else scanStats.furniture++;
          } else { pg.images.push(im); scanStats.blocks++; }
        }
      }
    }
    // 叠印在下划线上的填写值写到线上（流式模式，见 spliceFilledValues）：在认表格、分栏之前做，值不再是一行单独的文字
    if (flow) pg.spans = spliceFilledValues(pg.spans);
    // 文字底色（高亮的占位符等）先认出来：它们是文字的属性，不能被当成图形截成图片
    textHighlights(pg);
    if (opts.raster) {
      const t0 = detectTables(pg);
      const tb: Box[] = t0.tables.map((t) => ({ x0: t.x0, y0: t.y0, x1: t.x1, y1: t.y1 }));
      tb.push(...detectRuledTables(pg, t0.used, new Set(t0.tables.flatMap((t) => t.spans))).map((t) => ({ x0: t.x0, y0: t.y0, x1: t.x1, y1: t.y1 })));
      figures = detectFigures(pg, mathCtx.bodySize, tb);
      figures.push(...detectImageGrids(pg, mathCtx.bodySize));
      // 带文字标注的位图（子图编号 (a)(b)…、坐标轴文字压在图片上）：连同标注整体渲染成一张图，
      // 否则标注会被当成正文、图片被当成"文字下方的底图"
      for (const im of [...pg.images]) {
        if (im.render) continue;
        const over = pg.spans.filter((s) => s.x1 > im.x0 && s.x0 < im.x1 && s.bottom > im.y0 && s.top < im.y1);
        if (!over.length) continue;
        const inside = over.every((s) => s.x0 >= im.x0 - 2 && s.x1 <= im.x1 + 2 && s.top >= im.y0 - 2 && s.bottom <= im.y1 + 2);
        const chars = over.reduce((n, s) => n + s.text.replace(/\s/g, "").length, 0);
        if (!inside || chars > 300) continue;
        const gone = removeInside(pg, im);
        figures.push({ ...rasterBox({ x0: im.x0, y0: im.y0, x1: im.x1, y1: im.y1 }, pg.index, "figure", spansText(gone)), ...(im.scan ? { scan: im.scan } : {}) });
      }
      for (const f of figures) if (f.alt) rasterText.push(f.alt);
      figureCount += figures.length;
    }
    // 没有可靠文字编码的字形（Type 3 字体画的公式、符号）：独立的公式成图，行内的作为行内图片插回正文行
    if (pg.masks?.length || pg.spans.some((sp) => sp.type3)) {
      const ink = detectMaskInk(pg, mathCtx.bodySize, !!opts.raster);
      figures.push(...ink.display);
      if (ink.inline.length) pg.spans = [...pg.spans, ...ink.inline];
      rasterText.push(...ink.alt);
      equationCount += ink.display.length;
      inlineMathCount += ink.inline.length;
    }
    dashRules(pg);
    const frames = checkBoxes(pg);
    // 作者名后的矢量小图标（ORCID）：渲染成图后作为行内图片
    if (opts.raster) {
      const t1 = detectTables(pg).tables.map((t) => ({ x0: t.x0, y0: t.y0, x1: t.x1, y1: t.y1 }));
      for (const box of detectIconPaths(pg, t1)) { removeInside(pg, box); pg.images.push(box); }
    }
    iconCount += inlineIcons(pg);
    const { tables, used } = detectTables(pg);
    const inTable = new Set(tables.flatMap((t) => t.spans));
    tables.push(...detectRuledTables(pg, used, inTable));
    tables.push(...detectSideBySide(pg, used, inTable));
    if (!bgs.length) tables.push(...detectDefinitionList(pg, inTable, docGutterX, listCols));
    // 由清单改写的无框线表（释义表）里的文字也按下划线切开：释义一行里只有“Section 5.1”带下划线，这一行在文字层里是一项
    // （2026-12-02 认购协议第 12 页释义写成表格后，“Section 5.1”的下划线没切出来，成了表格后面的一条分隔线）。
    // 有框线的表照旧不切；切开的几段替换表格里原来那一项
    const lists = tables.filter((t) => t.borderless);
    const listSpans = new Set(lists.flatMap((t) => t.spans));
    const parts = new Map<Span, Span[]>();
    pg.spans = splitUnderlinedParts(pg.spans, pg.segs, used, new Set([...inTable].filter((sp) => !listSpans.has(sp))), parts);
    for (const [whole, pieces] of parts) {
      if (!listSpans.has(whole)) continue;
      for (const t of lists) if (t.spans.includes(whole)) t.spans = t.spans.flatMap((sp) => (sp === whole ? pieces : [sp]));
      for (const sp of pieces) inTable.add(sp);
    }
    const free = pg.spans.filter((s) => !inTable.has(s));
    // 删除线 / 下划线也标在表格单元格里的文字上（2026-11-26 LTB-03 附件一：表内整行删除线丢失，原来只看表格外的文字）；
    // 没对上任何文字的线照旧
    const rules = applyTextDecorations(pg.spans, pg.segs, used);
    if (flow) {
      const fills = inlineFillLines(rules, free);
      pg.spans.push(...fills);
      free.push(...fills);
    }
    return { pg, tables, free, rules, figures, frames, bgs, formLines: undefined as Line[] | undefined, scanBlocks: undefined as NonNullable<Para["textBoxes"]> | undefined, diagram: undefined as DiagramPlan | undefined };
  });

  // 版心：全部页面的内容边界
  const xs0: number[] = [], xs1: number[] = [], tops: number[] = [], bottoms: number[] = [];
  const tableX0: number[] = [], tableX1: number[] = [];
  for (const { pg, tables, free } of pre) {
    // 以"行"为单位统计左右边界（片段级统计会被行内的词间断开干扰）
    const pls = buildLines(free);
    for (const l of pls) { xs0.push(l.x0); xs1.push(l.x1); }
    // 没有框线的清单表只按文字的边界算（单元格边距挂在版心外，同 Word 的表格）：从正文左界起排的编号清单（附表 I-C、附表 II）
    // 把版心左界往外推了 2.85 pt，全文按正文栏居中的标题都认不出了（2026-11-30）
    for (const t of tables) { tableX0.push(t.borderless ? t.x0 + CELL_MARGIN : t.x0); tableX1.push(t.borderless ? t.x1 - CELL_MARGIN : t.x1); }
    // 双栏的页面：两栏都必须落在版心里（栏宽 = 栏间距到版心边界）。只有一页是双栏时（扫描件首页的著录项目），
    // 全文统计会把它比正文宽的左右边界当成离群值滤掉，左栏从版心外起排、整页错乱。和表格一样把两栏的外边界算进版心
    if (pls.length >= 6) {
      const g = detectGutter(pls, { x0: Math.min(...pls.map((l) => l.x0)), x1: Math.max(...pls.map((l) => l.x1)) });
      if (g) {
        const side = (l: Line) => classify(l, g.x);
        const lx = pls.filter((l) => side(l) === "L" || side(l) === "two").map((l) => l.x0);
        const rx = pls.filter((l) => side(l) === "R" || side(l) === "two").map((l) => l.x1);
        if (lx.length >= 4 && rx.length >= 4) { tableX0.push(edgeOf(lx, "min")); tableX1.push(edgeOf(rx, "max")); }
      }
    }
    const ys = [...free.map((s) => s.top), ...tables.map((t) => t.y0), ...pg.images.map((i) => i.y0)];
    const ye = [...free.map((s) => s.bottom), ...tables.map((t) => t.y1)];
    if (ys.length) tops.push(Math.min(...ys));
    if (ye.length) bottoms.push(Math.max(...ye));
  }
  const left = Math.max(9, Math.min(pageW * 0.4, xs0.length ? Math.min(edgeOf(xs0, "min"), ...tableX0) : 72));
  const maxX1 = xs1.length ? Math.max(edgeOf(xs1, "max"), ...tableX1) : pageW - 72;
  const right = Math.min(pageW - 9, Math.max(maxX1, pageW - left));
  const marginTop = Math.max(9, Math.min(...(tops.length ? tops : [72])) - 4);
  // 底边距留得尽量小：每页都以分页开始，多出的空间不会被使用，但能吸收排版误差，避免页脚被挤到下一页
  const marginBottom = Math.max(2, Math.min(14, pageH - Math.max(...(bottoms.length ? bottoms : [pageH - 72])) - 4));
  const body: Region = { x0: left, x1: right, overhang: Math.max(0, Math.min(36, pageW - right - 4)) };
  ctx.body = body;
  ctx.col = textColumn(pre.flatMap((x) => buildLines(x.free)), left, right);

  const blocks: Block[] = [];
  const stats = { pages: pages.length, paragraphs: 0, tables: 0, images: 0, vectorShapes: 0, rotatedText: 0, columnPages: 0, figures: 0, equations: 0 };
  let curSection: SectionProps = { cols: 1, colWidths: [right - left], colGap: 0, titlePg: flow };
  let curPage = 0;
  const sectKey = (x: SectionProps) => JSON.stringify([x.cols, x.colWidths, x.colGap]);

  // 分节：以一个极小段落承载上一节的属性；返回占用的高度，计入纵向位置
  let freshPage = false;
  const endSection = (next: SectionProps): number => {
    // 分栏节不跨页延续：每页的第一个分栏带都另起一节（跨页延续时，右栏顶部的段前距在部分排版引擎中会丢失）
    const force = !flow && freshPage && next.cols > 1;
    freshPage = false;
    if (!force && sectKey(next) === sectKey(curSection)) return 0;
    blocks.push(tinyPara({ sectionEnd: curSection }));
    // 分栏节沿用本页的纸张大小（横向页面上的分栏仍是横向）；它接着上一节排，不另起一页
    curSection = { ...next, pageW: curSection.pageW, pageH: curSection.pageH, titlePg: flow && curPage === 0, ...(front && curPage >= front.first && curPage <= front.last ? { front: true } : {}),
      ...(lead !== undefined && curPage < lead ? { lead: true } : {}) };
    return TINY;
  };

  // 页眉 / 页脚：页面最上 / 最下 10% 内、与正文之间有明显空白的行，改为绝对定位，不参与文字流
  const pageLines = pre.map((x) => buildLines(x.free));
  const floating = pageLines.map((ls, i) => {
    const H = pre[i].pg.height;
    const out: Line[] = [];
    // 页脚：从下往上
    for (let k = ls.length - 1; k >= 0; k--) {
      const l = ls[k], prev = ls[k - 1];
      if (l.top < H * 0.9) break;
      // 页脚可以有好几行（期刊首页的 doi、收稿日期、版权行），但都与第一行页脚同样字号、且比正文小；
      // 遇到正文字号的行就停：页码上方紧挨着的正文末行、栏底的公式不能被卷进页脚
      const footLike = out.length > 0 && Math.abs(l.size - out[0].size) < 0.6 && l.size < 0.95 * mathCtx.bodySize;
      if (!prev || l.top - prev.bottom > 1.2 * l.size || footLike) out.push(l);
      else break;
    }
    // 页眉：从上往下
    for (let k = 0; k < ls.length; k++) {
      const l = ls[k], next = ls[k + 1];
      if (l.bottom > H * 0.1) break;
      if (!next || next.top - l.bottom > 1.2 * l.size) out.push(l);
      else break;
    }
    return out;
  });
  // 行的身份：数字归一；只印罗马数字页码的行（"~i~""~ii~"）也归一，几页的页码行才认得出是同一行
  const norm = (l: Line) => {
    const t = l.spans.map((sp) => sp.text).join(" ").replace(/\s+/g, " ").trim();
    const rp = romanPage(t);
    return (rp ? t.slice(0, rp.at) + "#R" + t.slice(rp.at + rp.token.length) : t).replace(/\d+/g, "#");
  };
  // 两行紧挨着的页脚（"文档名" + "Page N"）：最下面一行与上一行几乎没有间距，上面逐行往上判断时第一行就停了，
  // 整组页脚留在正文里——流式模式下它连同上方的大段空白排在正文中间，下一页的内容接在它后面。
  // 最下面一组紧挨着、同样小字号、整组与上方正文之间有明显空白的行，在多页重复出现（数字归一后文字相同）就是页脚；
  // 只在一页出现的（栏底的脚注）不动
  const footBlocks = pageLines.map((ls, i) => {
    const H = pre[i].pg.height;
    if (floating[i].some((l) => l.top >= H / 2)) return [];
    const out: Line[] = [];
    for (let k = ls.length - 1; k >= 0; k--) {
      const l = ls[k], below = out[out.length - 1];
      if (l.top < H * 0.9 || l.size >= 0.95 * mathCtx.bodySize) break;
      if (below && (Math.abs(l.size - below.size) >= 0.6 || below.top - l.bottom > 1.2 * l.size)) break;
      out.push(l);
    }
    const above = ls[ls.length - 1 - out.length], first = out[out.length - 1];
    return out.length >= 2 && (!above || first.top - above.bottom > 1.2 * first.size) ? out : [];
  });
  const footPages = new Map<string, Set<number>>();
  const addFoot = (l: Line, i: number) => { const k = norm(l); if (!footPages.has(k)) footPages.set(k, new Set()); footPages.get(k)!.add(i); };
  floating.forEach((ls, i) => { for (const l of ls) if (l.top >= pre[i].pg.height / 2) addFoot(l, i); });
  footBlocks.forEach((b, i) => b.forEach((l) => addFoot(l, i)));
  footBlocks.forEach((b, i) => { if (b.length && b.every((l) => (footPages.get(norm(l))?.size ?? 0) >= 2)) floating[i].push(...b); });
  // 第三条判据：在多页的同一高度重复出现。
  // 中文合同的正文常常排满到版心最底部，页脚紧挨在下面（与正文之间只有几磅空白）；页脚两行左右各一行、
  // 两行字号不同、或与正文同字号时，上面两条判据都认不出来——页脚留在正文里，跨页的条款被它截断。
  // 页眉页脚每页都在同一高度（±3pt）、文字相同（只有页码等数字不同）：页面最下方 / 最上方连续的这种行就是页脚 / 页眉
  if (pages.length >= 2) {
    const nP = pages.length;
    const numsOf = (l: Line) => {
      const t = l.spans.map((sp) => sp.text).join(" ");
      const rp = romanPage(t.replace(/\s+/g, " ").trim());
      return rp ? [rp.value] : (t.match(/\d+/g) ?? []).map(Number);
    };
    // 页码：某一个位置上的数字随页序递增（印刷的数字 − 页序号在这一组里都相同）。
    // 只是数字不同的正文行（"34.4 对于前款所述事项…"与"47.6 对于前款所述事项…"恰好排在页首同一高度）不算
    const pageCounter = (grp: Array<{ i: number; l: Line }>) => {
      const ns = grp.map((c) => numsOf(c.l));
      const len = Math.min(...ns.map((x) => x.length));
      for (let j = 0; j < len; j++) {
        const off = new Map<number, number>();
        grp.forEach((c, k) => { const d = ns[k][j] - pre[c.i].pg.index; off.set(d, (off.get(d) ?? 0) + 1); });
        if (Math.max(...off.values()) >= Math.max(2, 0.8 * grp.length) && new Set(ns.map((x) => x[j])).size >= 2) return true;
      }
      return false;
    };
    const groups = new Map<string, Array<{ i: number; l: Line }>>();
    pageLines.forEach((ls, i) => {
      const H = pre[i].pg.height;
      for (const l of ls) {
        if (l.top < 0.8 * H && l.bottom > 0.2 * H) continue;
        const k = norm(l);
        if (!k) continue;
        if (!groups.has(k)) groups.set(k, []);
        groups.get(k)!.push({ i, l });
      }
    });
    const repeated = new Set<Line>();
    for (const [k, cs] of groups) {
      cs.sort((a, b) => a.l.baseline - b.l.baseline);
      for (let s = 0; s < cs.length; ) {
        let e = s + 1;
        while (e < cs.length && cs[e].l.baseline - cs[s].l.baseline <= 3) e++;
        const grp = cs.slice(s, e);
        s = e;
        const n = new Set(grp.map((c) => c.i)).size;
        if (n < 2) continue;
        // 带页码的行：数字随页序递增；其余的行：至少四成的页面都有（奇偶页不同的页脚各占一半）
        const counter = k.includes("#") && pageCounter(grp);
        if (!counter && n < Math.max(2, 0.4 * nP)) continue;
        for (const c of grp) repeated.add(c.l);
      }
    }
    if (repeated.size) pageLines.forEach((ls, i) => {
      const H = pre[i].pg.height, fl = new Set(floating[i]);
      const byY = [...ls].sort((a, b) => a.baseline - b.baseline);
      const take = (l: Line) => { if (!fl.has(l)) { floating[i].push(l); fl.add(l); } };
      for (let k = byY.length - 1; k >= 0 && byY[k].top >= 0.8 * H && (repeated.has(byY[k]) || fl.has(byY[k])); k--) take(byY[k]);
      for (let k = 0; k < byY.length && byY[k].bottom <= 0.2 * H && (repeated.has(byY[k]) || fl.has(byY[k])); k++) take(byY[k]);
    });
  }
  // 流式模式：只有 Word 页眉页脚能在该页原样再现的行才写进页眉页脚（数字逐位比较，只有页码位可以逐页不同）；
  // 只在一页出现的栏底标题、页首的条款标题、附件标题放回正文。见 furniture.ts
  let furniture: Furniture | undefined;
  /** 前置部分（罗马数字页码的几页）：单独一节，正文另起一节从 1 编页 */
  let front: FrontMatter | undefined;
  /** 印刷页码是 1 的第一页（前面的页不印页码，见 DocModel.lead）：前面几页一节，正文从这一页另起一节、从 1 编页 */
  let lead: number | undefined;
  if (flow && pages.length > 1) {
    furniture = settleFurniture(floating, pre.map((x) => x.pg.height / 2), pre.map((x) => x.pg.index + 1));
    // 前置部分之后还有正文页才分节（整份文件都是罗马数字页码时就是一节）
    if (furniture.front && furniture.front.last < pages.length - 1) {
      front = furniture.front;
      // 前置部分从第一页开始时，第一节就是它；前面有封面时封面另成一节
      if (front.first === 0) curSection.front = true;
    }
    // 印刷页码 = 页序号 + pageNumStart；它是负数时第 1 - pageNumStart 页才印 1（扉页、续页不印）。
    // 有前置部分时正文已另起一节，不再分
    const start = furniture.pick?.pageNumStart;
    if (!front && start !== undefined && start < 0 && 1 - start < pages.length) {
      lead = 1 - start;
      curSection.lead = true;
    }
    floating.forEach((_, i) => { floating[i] = furniture!.keep[i]; });
    // 写不进 Word 页眉页脚的页眉页脚（另一节的页眉、Bates 号）：不回正文，文字计入完整性校验，notes 里说明
    for (const ls of furniture.hidden) for (const l of ls) rasterText.push(l.spans.map((sp) => sp.text).join(""));
  }
  pageLines.forEach((ls, i) => {
    const f = new Set([...floating[i], ...(furniture?.hidden[i] ?? [])]);
    pageLines[i] = ls.filter((l) => !f.has(l));
  });
  ctx.pitch = dominantPitch(pageLines);

  // 分栏在整篇文档中通常一致：先逐页检测，再用最常见的栏间距补全"只有一栏有文字"的页面
  const gutters = pageLines.map((ls) => detectGutter(ls, body));
  const known = gutters.filter((g): g is NonNullable<typeof g> => !!g);
  // 全文共识只在分栏确实是本文的版式时才用：100 页里只有 1 页测出"栏间距"（字距很宽的单栏正文的误检），
  // 不能拿它去切其他页（扫描件首页的著录项目被这样从左栏中间切开，两栏文字交错、撑高版面，压到底图里的横线）
  const textPages = pageLines.filter((ls) => ls.length >= 6).length;
  if (known.length && known.length >= 0.2 * textPages) {
    // 全文共识：栏间距位置取中位数；栏边界取各页中最宽的左栏右边界 / 最靠左的右栏左边界的中位数
    const med = (xs: number[]) => [...xs].sort((a, b) => a - b)[Math.floor(xs.length / 2)];
    const docG = { x: med(known.map((g) => g.x)), g0: med(known.map((g) => g.g0)), g1: med(known.map((g) => g.g1)) };
    pageLines.forEach((ls, i) => {
      const g = gutters[i];
      if (g) {
        // 本页的栏间距与全文一致时，用全文的栏边界（列表、参考文献等不齐的页面自己估计的边界偏窄）
        if (known.length >= 2 && Math.abs(g.x - docG.x) <= 12) gutters[i] = { ...docG };
        return;
      }
      const cross = ls.filter((l) => classify(l, docG.x) === "cross").length;
      if (ls.length >= 4 && cross <= 0.3 * ls.length) { gutters[i] = { ...docG }; return; }
      // 图页：通栏大图、通栏图题之后页面下方只剩几行双栏正文，行太少、又被通栏的图题拉高了"跨栏"比例。
      // 只要有 ≥ 2 行两侧都有文字、且左半止于全文的栏边界、右半起于全文的栏边界（两端对齐的双栏正文），就沿用全文的分栏
      const aligned = ls.filter((l) => {
        if (classify(l, docG.x) !== "two") return false;
        const L = l.spans.filter((sp) => (sp.x0 + sp.x1) / 2 < docG.x), R = l.spans.filter((sp) => (sp.x0 + sp.x1) / 2 >= docG.x);
        return Math.abs(Math.max(...L.map((sp) => sp.x1)) - docG.g0) <= 4 && Math.abs(Math.min(...R.map((sp) => sp.x0)) - docG.g1) <= 4;
      }).length;
      if (aligned >= 2) gutters[i] = { ...docG };
    });
    // 全文共识的栏边界要贴合本页的实际文字：期刊奇偶页的版心左右互换（偶页右栏从 302 起、奇页从 312 起），
    // 沿用共识值会让右栏最左的行落到"栏外"，被当成跨栏行：栏内的行间公式（整栏宽、右端带编号）被拆成零散的碎片
    pageLines.forEach((ls, i) => {
      const g = gutters[i];
      if (!g) return;
      // 每行取最靠近分栏线的那一侧的边：右栏的行首 x0 / 左栏的行尾 x1
      const ownR = ls.filter((l) => classify(l, g.x) !== "cross" && l.spans.some((sp) => (sp.x0 + sp.x1) / 2 >= g.x)).map((l) => Math.min(...l.spans.filter((sp) => (sp.x0 + sp.x1) / 2 >= g.x).map((sp) => sp.x0)));
      const ownL = ls.filter((l) => classify(l, g.x) !== "cross" && l.spans.some((sp) => (sp.x0 + sp.x1) / 2 < g.x)).map((l) => Math.max(...l.spans.filter((sp) => (sp.x0 + sp.x1) / 2 < g.x).map((sp) => sp.x1)));
      const g1 = ownR.length >= 4 ? Math.min(g.g1, edgeOf(ownR, "min")) : g.g1;
      const g0 = ownL.length >= 4 ? Math.max(g.g0, edgeOf(ownL, "max")) : g.g0;
      if (g1 - g0 >= 6 && (g1 !== g.g1 || g0 !== g.g0)) gutters[i] = { g0, g1, x: g.x > g0 && g.x < g1 ? g.x : (g0 + g1) / 2 };
    });
  }

  // 流式模式：上下边距按正文（不含页眉页脚）计算，页眉页脚写进真正的页眉页脚部件
  let mTop = marginTop, mBottom = marginBottom;
  let headerDist: number | undefined, footerDist: number | undefined;
  /** 正文一节（扉页 lead、前置部分 front 之后）自己的上边距，见 SectionProps.marginTop */
  let bodyMarginTop: number | undefined;
  if (flow) {
    const bt: number[] = [], bb: number[] = [], ht: number[] = [], fb: number[] = [], ft: number[] = [];
    /** 每页正文的最高处（不参与排版的页没有） */
    const topOf: Array<number | undefined> = [];
    // 按原位置分块的扫描页（文字在文本框里、垫着整页扫描图）不参与正文的排版，不用它定版心：签署页底部的
    // “[Signature Page …]”块算进页脚的高度，正文与页脚之间的余量没了，全文的下边距从 37 pt 变成 61 pt（Project Panther APA，
    // 2026-12-03）。整份都是这样的页时照旧
    const flowing = pre.some(({ pg }) => !pg.scan?.textBlocks);
    pre.forEach(({ pg, tables, figures }, i) => {
      if (flowing && pg.scan?.textBlocks) return;
      const ls = pageLines[i];
      const pics = [...pg.images.filter((im) => !im.behind && im.y0 > pg.height * 0.1 && im.y1 < pg.height * 0.9), ...figures];
      const ys = [...ls.map((l) => l.top), ...tables.map((t) => t.y0), ...pics.map((f) => f.y0)];
      const ye = [...ls.map((l) => l.bottom), ...tables.map((t) => t.y1), ...pics.map((f) => f.y1)];
      if (ys.length) { bt.push(Math.min(...ys)); topOf[i] = Math.min(...ys); }
      if (ye.length) bb.push(Math.max(...ye));
      for (const l of floating[i]) if (l.top < pg.height / 2) ht.push(l.top); else { fb.push(l.bottom); ft.push(l.top); }
    });
    mTop = Math.max(9, (bt.length ? Math.min(...bt) : 72) - 2);
    // 全文只有一个上边距，取的是各页正文最高处的最小值。扉页（专利公报第 1–2 页，著录项目从 54 pt 起）比说明书页
    // （页顶印着页眉，正文从 90 pt 起）高出一截，说明书各页的正文就紧贴在页眉下面，原文页眉与正文之间的两行空白没了
    // （WO2017038541A1，2026-12-04 会话 ce775099：“明細書”贴着页码“1”）。扉页、前置部分单独成节时，正文一节按
    // 正文各页另算上边距；比全文的低出半行以上才用，其余照旧
    const bodyFrom = front ? front.last + 1 : lead;
    if (bodyFrom !== undefined) {
      const tops = topOf.slice(bodyFrom).filter((t): t is number => t !== undefined);
      const own = tops.length ? Math.max(9, Math.min(...tops) - 2) : undefined;
      if (own !== undefined && own - mTop >= 0.5 * mathCtx.bodySize) bodyMarginTop = own;
    }
    mBottom = Math.max(9, pageH - (bb.length ? Math.max(...bb) : pageH - 72) - 2);
    // 可编辑排版的版面元素比原文略高（同一高度并排的几条线各占一个极小段落），版心按原文正文的最低处算会正好排满：
    // 原文排到最低处的那一页（主动换页后单独成页的签字页）会被挤出一行到下一页。
    // 正文与页脚之间空着的地方留出至多两行余量（不会碰到页脚）
    if (ft.length && bb.length) {
      const room = Math.min(...ft) - Math.max(...bb) - 0.5 * mathCtx.bodySize;
      if (room > 0) mBottom = Math.max(9, mBottom - Math.min(room, 2.4 * mathCtx.bodySize));
    }
    if (ht.length) headerDist = Math.max(4, Math.min(...ht) - 1);
    if (fb.length) footerDist = Math.max(4, pageH - Math.max(...fb) - 1);
  }
  // 全文正文的上下界（按页统计会被"整页大图 + 一行图注"的页面误导）
  const allBody = pageLines.flat();
  const bodyTop = allBody.length ? Math.min(...allBody.map((l) => l.top)) : 0;
  const bodyBottom = allBody.length ? Math.max(...allBody.map((l) => l.bottom)) : pageH;
  // 流式模式：原文提前换页的地方（这一页下方大片空着、最后一段已经结束就换页，如"签字见下页"）保留分页符，
  // 否则下一页的内容会接着排上来。自然换页最多空出几行（孤行控制、放不下的图表），远不到版心的两成；
  // 最后一行排满到栏的右边界的，段落多半接到下一页，也不是主动换页
  const pageEnd = pre.map(({ pg, tables, figures }, i) => Math.max(0, ...pageLines[i].map((l) => l.bottom), ...tables.map((t) => t.y1),
    ...[...pg.images, ...figures].filter((im) => im.y0 < bodyBottom).map((im) => im.y1)));
  const endsMidParagraph = (i: number) => {
    const ls = pageLines[i];
    if (!ls.length) return false;
    const low = Math.max(...ls.map((l) => l.bottom));
    if (low < pageEnd[i] - 2) return false; // 页面最后是表格 / 图
    const last = ls.filter((l) => l.bottom >= low - 2).sort((a, b) => b.x1 - a.x1)[0];
    // 目录的最后一条排满到右边界（引导点），但它不接到下一页（2026-11-27 APA：目录最后一页下方空着，附表清单没有另起一页）
    if (contentsLine(last)) return false;
    const g = gutters[i], edge = g && last.x1 <= g.x ? g.g0 : right;
    return edge - last.x1 <= Math.max(3, 0.03 * (right - left));
  };
  // 目录在上一页结束、这一页不再是目录（附表清单、正文）：另起一页，不看上一页空出多少
  const lowest = (ls: Line[]) => ls.length ? ls.reduce((a, b) => (b.bottom > a.bottom ? b : a)) : undefined;
  const highest = (ls: Line[]) => ls.length ? ls.reduce((a, b) => (b.top < a.top ? b : a)) : undefined;
  const contentsEnd = (pi: number) => {
    const last = lowest(pageLines[pi - 1]), next = highest(pageLines[pi]);
    return !!last && contentsLine(last) && pageEnd[pi - 1] - last.bottom <= 2 && !(next && contentsLine(next)) &&
      !(next && pageLines[pi].some((l) => contentsLine(l) && l.top - next.bottom < 2 * l.size));
  };
  const brokeEarly = (pi: number) => flow && pi > 0 && ((!endsMidParagraph(pi - 1) &&
    bodyBottom - pageEnd[pi - 1] > Math.max(0.2 * (bodyBottom - bodyTop), 8 * mathCtx.bodySize)) || contentsEnd(pi));
  /** 每页的页眉 / 页脚行（流式模式） */
  const hf: Array<{ head: Line[]; foot: Line[]; imgs: ImageBox[]; mid: number }> = [];
  /** 首页栏底的注释（作者单位、基金等）：流式模式下放进首页页脚，正文增减时位置不变 */
  let notes: Para[] = [];
  let notesBottom = 0;

  for (const [pi, { pg, tables, free, rules, figures, frames, bgs }] of pre.entries()) {
    curPage = pi;
    stats.images += pg.images.length + bgs.length;
    // 整页背景：有文字压在上面时放在文字下方（表单底图），没有文字的扫描页浮于文字上方（在 Word 里点一下就能选中、裁剪）
    for (const im of bgs) im.behind = pg.spans.some((s) => s.text.trim() && s.x1 > im.x0 && s.x0 < im.x1 && s.bottom > im.y0 && s.top < im.y1);
    // 与文字重叠的图片（水印、底图）放在文字下方
    // 文字真正压在图片上（文字中心落在图片内部）才算底图；只是边缘相接的（作者照片旁边的简介）不算
    for (const img of pg.images) img.behind = !!img.pinned || pg.spans.some((s) => {
      const cx = (s.x0 + s.x1) / 2, cy = (s.top + s.bottom) / 2;
      return s.text.trim() && cx > img.x0 + 2 && cx < img.x1 - 2 && cy > img.y0 + 2 && cy < img.y1 - 2;
    });
    stats.vectorShapes += pg.vectorShapes;
    stats.rotatedText += pg.rotatedText;
    stats.tables += tables.length;

    const lines = pageLines[pi];
    const gutter = gutters[pi];
    // 文字层是扫描件的识别结果（字画在扫描图上）：字号、基线逐字抖动，上下标另按更严的条件判断（spanFormat）
    ocrLayer = !!pg.scan;
    pageImages = [...pg.images, ...(!flow && pg.scan ? pg.scan.pieces : [])];
    formScanPage = !flow && !!(pg.scan?.formWords || pg.scan?.formRules?.length);
    // 正文的上下界：之外（页眉页脚区域）的图形、图片属于页面装饰，以页面绝对坐标定位
    const inMarginZone = (y0: number, y1: number) => y1 <= bodyTop + 1 || y0 >= bodyBottom - 1;

    // 页首锚点段落：承载本页的浮动图片与页眉页脚文本框，并负责分页（逐页一致模式）
    // 表格之外的线条与色块：作为绝对定位的图形放在页首锚点段落上（不占文字流，位置与原文完全一致）
    // 流式模式：正文区域的横线改为段落边框（随文字移动），竖线、色块等装饰只保留首页页眉页脚区域的
    const inTableArea = (x0: number, y0: number, x1: number, y1: number) =>
      tables.some((t) => x0 >= t.x0 - 2 && x1 <= t.x1 + 2 && y0 >= t.y0 - 2 && y1 <= t.y1 + 2);
    const keepShape = (y0: number, y1: number) => !flow || (pi === 0 && inMarginZone(y0, y1));
    const shapes: NonNullable<Para["shapes"]> = [];
    const ruleSegs: HSeg[] = [];
    for (const h of rules) {
      if (flow && !inMarginZone(h.y, h.y)) ruleSegs.push(h);
      else if (keepShape(h.y, h.y)) shapes.push({ kind: "line", x0: h.x0, y0: h.y, x1: h.x1, y1: h.y, width: h.w, color: h.color, behind: false });
    }
    const usedV = new Set(tables.flatMap((t) => t.vs.flatMap((v) => v.src)));
    for (const v of mergeV(pg.segs.filter((sg) => !sg.horizontal && !usedV.has(sg)))) {
      if (v.y1 - v.y0 >= 8 && !inTableArea(v.x - 1, v.y0, v.x + 1, v.y1) && keepShape(v.y0, v.y1)) shapes.push({ kind: "line", x0: v.x, y0: v.y0, x1: v.x, y1: v.y1, width: v.w, color: v.color, behind: false });
    }
    // 不是复选框的小方框（框住的字母、编号）：四条边都画出来
    for (const s of frames) {
      if (inTableArea(s.x0, s.y0, s.x1, s.y1) || !keepShape(s.y0, s.y1)) continue;
      const x = (s.x0 + s.x1) / 2, y = (s.y0 + s.y1) / 2;
      shapes.push({ kind: "line", x0: s.horizontal ? s.x0 : x, y0: s.horizontal ? y : s.y0, x1: s.horizontal ? s.x1 : x, y1: s.horizontal ? y : s.y1, width: s.width, color: s.color, behind: false });
    }
    for (const f of pg.fills) {
      if (inTableArea(f.x0, f.y0, f.x1, f.y1) || !keepShape(f.y0, f.y1)) continue;
      shapes.push({ kind: "rect", x0: f.x0, y0: f.y0, x1: f.x1, y1: f.y1, width: 0, color: f.color, behind: true });
    }
    // 逐页保留：除了第一页，每页都从新的一页开始（按本次转换的顺序；只转换部分页时第一页不一定是原 PDF 的第 1 页）
    // 可编辑排版：整页背景（扫描页）所在的页、以及它后面的一页都从新的一页开始，否则下一页的内容会排到扫描图上
    // 关系图页同样独占一页（组合按页面绝对坐标定位，正文不能排到它上面）
    const bgBreak = flow && pi > 0 && (bgs.length > 0 || pre[pi - 1].bgs.length > 0 || !!pre[pi].diagram || !!pre[pi - 1].diagram);
    // 前置部分的第一页（前面有封面）：封面一节到此结束，前置部分一节从下一页开始、按罗马数字编页；
    // 正文的第一页：前置部分一节到此结束，正文一节从下一页开始、从 1 编页（分节符本身换页，不再另加分页）
    const frontStart = !!front && pi > 0 && pi === front.first;
    const bodyStart = (!!front && pi === front.last + 1) || pi === lead;
    if (frontStart) {
      blocks.push(tinyPara({ sectionEnd: { ...curSection } }));
      curSection = { ...curSection, front: true, frontStart: true, titlePg: false };
    } else if (bodyStart) {
      blocks.push(tinyPara({ sectionEnd: { ...curSection, ...(front ? { front: true } : { lead: true }) } }));
      curSection = { ...curSection, front: undefined, frontStart: undefined, lead: undefined, titlePg: false, restart: true,
        ...(bodyMarginTop !== undefined ? { marginTop: bodyMarginTop } : {}) };
    }
    // 有页顶窄条（公开号、条码）的扫描页：同样从新的一页开始，窄条才在页顶（见 ScanPlan.topStrip）。落在页眉区域里的
    // 窄条以前写进这一页的页眉、不换页，可页眉按多数页取一套：这一页不是代表页时窄条就丢了（扉页续页用首页的空页眉，
    // 2026-12-04 会话 631b913a），是代表页时又印到了别的页上；现在一律留在正文
    const stripBreak = flow && pi > 0 && (scanPlan.get(pg)?.topStrip?.size ?? 0) > 0;
    // 可编辑排版：纸张大小与全文不同的整页图页（横向的附图页夹在纵向的页中间）单独成节，用自己的纸张；
    // 回到全文纸张的下一页同样另起一节。分节符本身换页，不再另加分页
    let sized = false;
    if (flow && pi > 0 && !frontStart && !bodyStart) {
      const own = (bgs.length > 0 || !!pre[pi].diagram) && Math.abs(pg.width - pageW) + Math.abs(pg.height - pageH) > 0.05 * (pageW + pageH);
      const want = own ? `${pg.width}x${pg.height}` : "";
      const have = curSection.pageW !== undefined ? `${curSection.pageW}x${curSection.pageH}` : "";
      if (want !== have) {
        blocks.push(tinyPara({ sectionEnd: { ...curSection } }));
        curSection = { ...curSection, pageW: own ? pg.width : undefined, pageH: own ? pg.height : undefined, newPage: true, titlePg: false, restart: undefined, frontStart: undefined };
        sized = true;
      }
    }
    const anchor = tinyPara({ pageBreakBefore: !frontStart && !bodyStart && !sized && ((!flow && pi > 0) || brokeEarly(pi) || bgBreak || stripBreak), images: [...bgs, ...pg.images.filter((im) => im.behind)], textBoxes: [], shapes });
    freshPage = true;
    const anchorAt = blocks.length;
    blocks.push(anchor);
    const diagram = pre[pi].diagram;
    if (diagram) {
      anchor.diagram = diagram;
      for (const im of diagram.images) { im.behind = false; anchor.images!.push(im); }
      stats.images += diagram.images.length;
    }
    // 本节有自己的上边距时（正文一节，见 SectionProps.marginTop），页首按它算
    let cursor = (flow ? curSection.marginTop ?? mTop : marginTop) + TINY;
    if (flow) {
      hf.push({ head: floating[pi].filter((l) => l.top < pg.height / 2), foot: floating[pi].filter((l) => l.top >= pg.height / 2), imgs: [], mid: pg.height / 2 });
    } else {
      // 页眉页脚：每一段（按大间距切开）一个绝对定位的文字框
      for (const l of floating[pi]) anchor.textBoxes!.push(...lineBoxes(l, ctx));
    }
    ctx.boxes = flow ? undefined : anchor.textBoxes;
    // 表单页：每行文字按格切成按原位置定位的文本框，压在垫底的格线图上
    const formLines = pre[pi].formLines ?? [];
    let formSplit: FormSplit | undefined;
    if (formLines.length) {
      const grid = { rules: pg.scan?.formRules ?? [], hrules: pg.scan?.formHRules ?? [], marks: pg.scan?.formMarks ?? [], right: pg.width - 18 };
      formSplit = { ...grid, cuts: formCutMap(formLines, grid) };
    }
    for (const l of formLines) anchor.textBoxes!.push(...lineBoxes(l, ctx, formSplit));
    // 没有文字层的文字页：每块文字一个按原位置定位的文本框，压在抹掉了字的底图上
    for (const tb of pre[pi].scanBlocks ?? []) anchor.textBoxes!.push(tb);

    // 条目：行 / 表格 / 分隔线 / 图片，按纵向位置排序后切成"通栏带"与"分栏带"
    type Item = PageItem;
    const items: Array<Item & { top: number }> = [];
    // 行的类型：跨栏 / 两侧 / 仅左 / 仅右；连续的非跨栏行里至少有 2 行"两侧"才算分栏带
    const kinds = lines.map((l) => (gutter ? classify(l, gutter.x) : "cross"));
    // 通栏段落的末行（图题、摘要的最后一行很短，只落在左半边）：与上一行行距相同、左端对齐或同样居中 → 仍属通栏
    for (let i = 1; i < lines.length; i++) {
      if (kinds[i] === "cross" || kinds[i] === "two" || kinds[i - 1] !== "cross") continue;
      const l = lines[i], p = lines[i - 1];
      const pitch = l.baseline - p.baseline;
      const sameStyle = Math.abs(l.size - p.size) < 0.3;
      const aligned = Math.abs(l.x0 - p.x0) < 2 || Math.abs((l.x0 + l.x1) / 2 - (p.x0 + p.x1) / 2) < 3;
      const nextGap = lines[i + 1] ? lines[i + 1].baseline - l.baseline : Infinity;
      if (sameStyle && aligned && pitch > 0.9 * l.size && pitch < 1.4 * l.size && nextGap > pitch + 0.5) kinds[i] = "cross";
    }
    // 分栏行的判定：按"跨栏行"与大的纵向空白把行切成若干段；一段属于分栏区域，当且仅当
    //   段内至少 2 行两侧都有文字，或者至少 2 行恰好止于栏的右边界（两端对齐的栏内正文，如图下方只有一栏有字的区域）。
    // 通栏的标题、摘要末行等短行不会被误切进分栏节里，段落也不会被拆散。
    const colLine = new Array(lines.length).fill(false);
    if (gutter) {
      const atColEdge = (l: Line, k: LineSide) => (k === "L" ? Math.abs(l.x1 - gutter.g0) <= 2 : k === "R" ? Math.abs(l.x1 - right) <= 2 : false);
      const parts = (l: Line) => ({ L: l.spans.filter((sp) => (sp.x0 + sp.x1) / 2 < gutter.x), R: l.spans.filter((sp) => (sp.x0 + sp.x1) / 2 >= gutter.x) });
      for (let i = 0; i < lines.length; ) {
        if (kinds[i] === "cross") { i++; continue; }
        let j = i + 1;
        let lastL = kinds[i] === "R" ? -Infinity : lines[i].bottom;
        while (j < lines.length && kinds[j] !== "cross" && lines[j].top - lines[j - 1].bottom < 2.5 * Math.max(lines[j].size, lines[j - 1].size)) {
          // 两侧都有字、却离左栏的上一行很远、左右两半又都伸进了栏间距的一行：不是两栏里的一行，是分栏区域下面的一行通栏文字，
          // 字距恰好落在栏间距上（WO2017038541A1 首页著录项目下面的 "(54) Title: VIDEO PROCESSING … METHOD, AND PROGRAM"，
          // 被切成左右两栏的两行，2026-11-27）。从这里另起一段再判断
          if (kinds[j] === "two" && lines[j].top - lastL >= 2.5 * lines[j].size) {
            const { L, R } = parts(lines[j]);
            if (Math.max(...L.map((sp) => sp.x1)) > gutter.g0 + 1 && Math.min(...R.map((sp) => sp.x0)) < gutter.g1 - 1) break;
          }
          if (kinds[j] !== "R") lastL = lines[j].bottom;
          j++;
        }
        const seg = lines.slice(i, j), ks = kinds.slice(i, j);
        const two = ks.filter((k) => k === "two").length;
        const edge = seg.filter((l, k) => atColEdge(l, ks[k])).length;
        const both = ks.filter((k) => k === "L").length >= 2 && ks.filter((k) => k === "R").length >= 2;
        // 只有一栏有文字、另一栏并排的是表格或图：同样属于分栏区域（例如左栏的表题紧挨右栏的表格）
        const segTop = Math.min(...seg.map((l) => l.top)), segBottom = Math.max(...seg.map((l) => l.bottom));
        // 或者紧挨着栏内的表格/图（两栏表题并排、表题与表格之间没有跨栏内容）
        const onlySide = ks.every((k) => k === "L") ? "L" : ks.every((k) => k === "R") ? "R" : null;
        // 版心外固定在页边的图（首页左边距里竖排的公开号条码）不在哪一栏旁边
        const facing = [...tables, ...figures, ...pg.images.filter((im) => !im.render && !im.pinned)].some((t) => {
          const side = t.x1 <= gutter.x + 2 ? "L" : t.x0 >= gutter.x - 2 ? "R" : "full";
          if (side === "full") return false;
          if (onlySide && side !== onlySide) return t.y0 < segBottom + 6 && t.y1 > segTop - 6;
          // 栏内图表紧挨着的题注（在图下方或表上方）：属于这一栏
          if (onlySide && side === onlySide) return (segTop - t.y1 > -2 && segTop - t.y1 < 18) || (t.y0 - segBottom > -2 && t.y0 - segBottom < 18);
          return !onlySide && t.y0 < segBottom + 12 && t.y1 > segTop - 12;
        });
        // 只有一栏有文字、且像栏内正文（有接近整栏宽的行）：例如最后一页左栏剩下的几行
        const colW = (gutter.g0 - left);
        const sideBody = !!onlySide && seg.length >= 3 && seg.every((l) => l.size <= mathCtx.bodySize * 1.15) &&
          seg.filter((l) => l.x1 - l.x0 > 0.85 * colW).length >= 2 && seg.every((l) => l.x1 - l.x0 < 1.05 * colW);
        if (two >= 2 || edge >= 2 || both || facing || sideBody) {
          // 本页这一段下面还有左栏的正文：左栏没有到头，不判断
          const leftGoesOn = lines.slice(j).some((l, k) => (kinds[j + k] === "L" || kinds[j + k] === "two") && !inMarginZone(l.top, l.bottom));
          const tail = leftGoesOn ? 0 : afterColumns(seg, ks, gutter.x);
          for (let k = i; k < j - tail; k++) colLine[k] = true;
        }
        i = j;
      }
    }
    // 分栏行：把每一栏的文字片段收集起来，在栏内重新成行（整页成行时，左右栏基线相近的片段可能被错误地配对）
    const leftSpans: Span[] = [], rightSpans: Span[] = [];
    lines.forEach((l, i) => {
      if (!gutter || !colLine[i]) { items.push({ kind: "line", line: l, side: "full", top: l.top }); return; }
      for (const sp of l.spans) ((sp.x0 + sp.x1) / 2 < gutter.x ? leftSpans : rightSpans).push(sp);
    });
    for (const l of buildLines(leftSpans)) items.push({ kind: "line", line: l, side: "L", top: l.top });
    for (const l of buildLines(rightSpans)) items.push({ kind: "line", line: l, side: "R", top: l.top });
    // 表格、分隔线、图片：完全落在某一栏内的归入该栏，否则为通栏
    const sideOf = (x0: number, x1: number): "full" | "L" | "R" =>
      !gutter ? "full" : x1 <= gutter.x + 2 ? "L" : x0 >= gutter.x - 2 ? "R" : "full";
    // 本页分栏正文实际的左 / 右边界（奇偶页版心左右互换，全文最左 / 最右的值对本页偏出几个点）：
    // 判断"右端带编号的行间公式"、居中、缩进都以栏的实际边界为准
    const colEdge = (() => {
      if (!gutter) return { l: left, r: right };
      const rs = lines.filter((l) => l.x0 >= gutter.g1 - 1 && l.x1 - l.x0 > 0.5 * (right - gutter.g1)).map((l) => l.x1);
      const ls = lines.filter((l) => l.x1 <= gutter.g0 + 1 && l.x1 - l.x0 > 0.5 * (gutter.g0 - left)).map((l) => l.x0);
      return { l: ls.length >= 4 ? Math.max(left, edgeOf(ls, "min")) : left, r: rs.length >= 4 ? Math.min(right, edgeOf(rs, "max")) : right };
    })();
    // 比第一页窄的页（横向文件里夹着的纵向页、按文字方向读的 /Rotate 页）：右边界按同样的右边距从本页右边缘量起，
    // 否则整页的行都比"版心"短得多，每行都被当成段落结束
    const pageRight = pg.width < pageW - 1 ? Math.max(left + 0.3 * (pg.width - left), Math.min(right, pg.width - (pageW - right))) : right;
    const regionOf = (side: "full" | "L" | "R"): Region =>
      side === "full" || !gutter ? { x0: left, x1: pageRight } : side === "L" ? { x0: colEdge.l, x1: gutter.g0 } : { x0: gutter.g1, x1: colEdge.r };
    for (const t of tables) items.push({ kind: "table", t, side: sideOf(t.x0, t.x1), top: t.y0 });

    // 旁边有文字的图片（流式模式）：挂在段落上、文字环绕；旁边那几行的缩进由环绕产生，行本身改为从栏边界起排
    const floatedLines = new Map<Extract<Item, { kind: "line" }> & { top: number }, { line: Line; reg: Region }>();
    const floatedImgs: ImageBox[] = [];
    const floatBeside = (img: ImageBox, side0: "full" | "L" | "R", besideLines: Array<Extract<Item, { kind: "line" }> & { top: number }>) => {
      // 旁边是通栏文字（期刊页眉：左徽标、右封面、中间刊名）：图片随通栏文字排，否则它单独落进分栏带，找不到可挂的段落
      const side = besideLines.length && besideLines.every((it) => it.side === "full") ? "full" : side0;
      const reg = regionOf(side);
      // 环绕间距：改写行边界之前，量图片与旁边文字行、下方文字行的实测距离
      const clamp = (v: number, hi: number) => Math.min(hi, Math.max(2, v));
      let gapR = Infinity, gapL = Infinity, gapB = Infinity;
      for (const it of besideLines) {
        if (it.line.x0 >= img.x1 - 6) gapR = Math.min(gapR, it.line.x0 - img.x1);
        else gapL = Math.min(gapL, img.x0 - it.line.x1);
      }
      for (const it of items) {
        if (it.kind !== "line" || besideLines.includes(it as any) || !(side === "full" || it.side === side || it.side === "full")) continue;
        if (it.line.top >= img.y1 - 1 && it.line.x0 < img.x1 + 1) gapB = Math.min(gapB, it.line.top - img.y1);
      }
      img.wrap = {
        r: Number.isFinite(gapR) ? clamp(gapR, 30) : 2,
        l: Number.isFinite(gapL) ? clamp(gapL, 30) : 2,
        // 下方文字行的 top 含字体上方留白，只取一半，避免整行文字被多推下去
        b: gapB < 20 ? clamp(gapB * 0.5, 8) : 2,
      };
      for (const it of besideLines) {
        if (!floatedLines.has(it)) floatedLines.set(it, { line: it.line, reg });
        const orig = besideOrig.get(it.line) ?? it.line;
        it.line = it.line.x0 >= img.x1 - 6 ? { ...it.line, x0: reg.x0 } : { ...it.line, x1: reg.x1 };
        besideOrig.set(it.line, orig);
      }
      floatedImgs.push(img);
      items.push({ kind: "float", img, side, top: img.y0 - 0.01 });
    };
    const besideOf = (img: { x0: number; y0: number; x1: number; y1: number }, side: "full" | "L" | "R") =>
      items.filter((it): it is Extract<Item, { kind: "line" }> & { top: number } =>
        it.kind === "line" && (side === "full" || it.side === side || it.side === "full") &&
        it.line.bottom > img.y0 + 2 && it.line.top < img.y1 - 2 && (it.line.x0 >= img.x1 - 6 || it.line.x1 <= img.x0 + 6));

    // 行间公式、首字下沉：按区域识别，渲染为图片，从文字流中移除
    //   公式：独占一段的行内图片（随文字流移动，正文增减时不会与文字重叠）；
    //   首字下沉：逐行一致模式按页面坐标定位，流式模式挂在段落上、文字环绕
    const rasters: Box[] = [];
    if (opts.raster) {
      const extra: Box[] = [...pg.segs, ...pg.fills, ...pg.paths];
      for (const side of ["full", "L", "R"] as const) {
        const reg = regionOf(side);
        const sideLines = items.filter((it): it is Extract<typeof it, { kind: "line" }> & { top: number } => it.kind === "line" && it.side === side).map((it) => it.line);
        if (!sideLines.length) continue;
        const found = [
          ...detectEquations(sideLines, reg, mathCtx, extra).map((e) => ({ ...e, kind: "equation" as const })),
          ...detectDropCaps(sideLines, mathCtx).map((d) => ({ lines: [d.line], box: d.box, kind: "dropcap" as const, rest: d.rest })),
        ];
        for (const f of found) {
          const gone = new Set(f.lines);
          for (let k = items.length - 1; k >= 0; k--) {
            const it = items[k];
            if (it.kind === "line" && gone.has(it.line)) items.splice(k, 1);
          }
          // 首字母与正文并在同一行时，只取首字母成图，其余正文放回
          const rest = "rest" in f ? f.rest : undefined;
          if (rest) items.push({ kind: "line", line: rest, side, top: rest.top });
          const capSpans = f.lines.flatMap((l) => l.spans).filter((sp) => !rest || !rest.spans.includes(sp));
          const alt = spansText(capSpans);
          if (alt) rasterText.push(alt);
          const box = rasterBox(f.box, pg.index, f.kind, alt);
          if (f.kind === "equation") {
            items.push({ kind: "image", imgs: [box], side, top: f.box.y0 });
            equationCount++;
          } else if (flow) {
            floatBeside(box, side, besideOf(f.box, side));
          } else {
            // 首字下沉前后的文字不能被并成同一段
            items.push({ kind: "break", side, top: f.box.y0 + 0.01 });
            anchor.images!.push(box);
          }
          rasters.push(f.box);
        }
      }
      if (rasters.length) {
        const within = (x0: number, y0: number, x1: number, y1: number) => rasters.some((r) => x0 >= r.x0 - 1 && x1 <= r.x1 + 1 && y0 >= r.y0 - 1 && y1 <= r.y1 + 1);
        anchor.shapes = anchor.shapes!.filter((sh) => !within(Math.min(sh.x0, sh.x1), Math.min(sh.y0, sh.y1), Math.max(sh.x0, sh.x1), Math.max(sh.y0, sh.y1)));
        for (let k = ruleSegs.length - 1; k >= 0; k--) if (within(ruleSegs[k].x0, ruleSegs[k].y, ruleSegs[k].x1, ruleSegs[k].y)) ruleSegs.splice(k, 1);
      }
    }
    // 流式模式：正文区域的横线 → 段落边框
    for (const h of ruleSegs) items.push({ kind: "rule", h, side: sideOf(h.x0, h.x1), top: h.y });

    // 图片（照片、矢量图）：
    //   - 页眉页脚区域的（徽标等）：页面绝对坐标；
    //   - 旁边有文字的：逐行一致模式用页面绝对坐标，流式模式挂在段落上、文字环绕；
    //   - 其余：独占一段的行内图片，并排的几张放在同一段里
    const pics = [...pg.images.filter((im) => !im.behind), ...figures].sort((a, b) => a.y0 - b.y0);
    const rest: ImageBox[] = [];
    // 从扫描图上裁下来的块：外接框含留白和线框，略微越过栏间距的中线不算通栏；没碰到另一栏的文字就属于这一栏
    const sideOfImage = (img: ImageBox): "full" | "L" | "R" =>
      img.scan && gutter ? (img.x1 <= gutter.g1 - 1 ? "L" : img.x0 >= gutter.g0 + 1 ? "R" : "full") : sideOf(img.x0, img.x1);
    for (const img of pics) {
      const side = sideOfImage(img);
      // 流式模式：页眉页脚区域的图片（徽标）写进页眉页脚，每页都在原位置，不随正文移动
      // 扫描页上只这一页有的页顶窄条（ScanPlan.topStrip：公开号、条码）不是页眉，留在正文
      if (inMarginZone(img.y0, img.y1) && !(flow && scanPlan.get(pg)?.topStrip?.has(img))) { (flow ? hf[pi].imgs : anchor.images!).push(img); continue; }
      const beside = besideOf(img, side);
      if (beside.length) {
        if (flow) floatBeside(img, side, beside);
        else anchor.images!.push(img);
        continue;
      }
      rest.push(img);
    }
    // 夹在两侧浮动图片之间、原本居中的行（期刊页眉的刊名）：在 Word 里居中于两图之间的空白，
    // 行的范围按版心对称放置，段落识别为居中
    for (const [it, { line: o, reg }] of floatedLines) {
      const overlaps = floatedImgs.filter((im) => im.y1 > o.top && im.y0 < o.bottom);
      const a = Math.max(reg.x0, ...overlaps.filter((im) => im.x1 <= o.x0 + 6).map((im) => im.x1));
      const b = Math.min(reg.x1, ...overlaps.filter((im) => im.x0 >= o.x1 - 6).map((im) => im.x0));
      const c = (o.x0 + o.x1) / 2, w = o.x1 - o.x0;
      if (Math.abs(c - (a + b) / 2) <= 3 && o.x0 - a > 4 && b - o.x1 > 4) {
        const rc = (reg.x0 + reg.x1) / 2;
        const orig = besideOrig.get(it.line) ?? o;
        it.line = { ...it.line, x0: rc - w / 2, x1: rc + w / 2 };
        besideOrig.set(it.line, orig);
      }
    }
    const groups: ImageBox[][] = [];
    for (const img of rest) {
      const g = groups.find((gr) => gr.some((o) => sideOfImage(o) === sideOfImage(img) &&
        Math.min(o.y1, img.y1) - Math.max(o.y0, img.y0) > 0.5 * Math.min(o.y1 - o.y0, img.y1 - img.y0)));
      if (g) g.push(img); else groups.push([img]);
    }
    for (const g of groups) {
      const overlap = g.some((a, i) => g.some((b, j) => j > i && Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0) > 2));
      if (overlap) { anchor.images!.push(...g); continue; } // 互相叠放的图片：保持页面绝对坐标
      const x0 = Math.min(...g.map((i) => i.x0)), x1 = Math.max(...g.map((i) => i.x1));
      // 与上面判断旁边有没有文字时用同一个归属：扫描图上裁下来的附图略微越过栏间距的中线（WO2017038541A1 首页的附图右缘
      // 在 325，栏间距中线 316），按通栏排会把右栏的摘要从附图处切成两段、各成一节（2026-11-27）
      const sides = new Set(g.map(sideOfImage));
      items.push({ kind: "image", imgs: g, side: sides.size === 1 ? [...sides][0] : sideOf(x0, x1), top: Math.min(...g.map((i) => i.y0)) });
    }
    items.sort((a, b) => a.top - b.top);

    // 首页栏底的注释（流式模式）：栏内最后几行字号小于正文、上方有空白或短横线隔开 → 移到首页页脚
    if (flow && pi === 0) {
      for (const side of ["L", "R", "full"] as const) {
        const own = items.filter((it) => it.side === side);
        let k = own.length;
        const small = (it: Item) => it.kind === "line" && it.line.size <= mathCtx.bodySize * 0.92;
        while (k > 0 && small(own[k - 1])) k--;
        if (k === own.length || k === 0) continue;
        const first = own[k] as Extract<Item, { kind: "line" }> & { top: number };
        const prev = own[k - 1];
        if (first.line.top < pg.height * 0.65 || /^(fig(ure)?|table|图|表)\b/i.test(spansText(first.line.spans))) continue;
        let start = k;
        if (prev.kind === "rule") start = k - 1;
        else if (!(prev.kind === "line" && first.line.top - prev.line.bottom > 0.8 * first.line.size)) continue;
        const moved = own.slice(start);
        // 正文里有上标引用号（"…仲裁。¹"）对应的脚注：与后面各页的脚注一样留在本页正文末尾（小字号段落），
        // 不移进首页页脚——否则只有第一页的脚注进页脚、其余页的在正文里，同一份文件两种放法。
        // 首页页脚只收论文首页那种没有引用号的注释（作者单位、收稿日期）
        const refs = new Set(own.slice(0, k).flatMap((it) => (it.kind === "line" ? superscripts(it.line) : [])));
        const labelled = moved.filter((it) => it.kind === "line" && refs.has(noteLabel(it.line)));
        if (refs.size && labelled.length && labelled.length >= 0.5 * moved.filter((it) => it.kind === "line" && noteLabel(it.line)).length) continue;
        for (const it of moved) items.splice(items.indexOf(it), 1);
        const reg = regionOf(side);
        const out = layoutItems(moved, reg, moved[0].top - 0.01, [], ctx);
        for (const b of out.blocks) {
          if (b.kind !== "p") continue;
          b.indLeft += reg.x0 - left;
          b.indRight += right - reg.x1;
          b.tabs = b.tabs.map((t) => ({ ...t, pos: t.pos + reg.x0 - left }));
          if (!notes.length && b === out.blocks[0]) b.spaceBefore = 0;
          notes.push(b);
        }
        notesBottom = Math.max(notesBottom, ...moved.map((it) => (it.kind === "line" ? it.line.bottom : it.top)));
      }
    }

    // 逐行一致模式：与分栏行处于同一高度的通栏行（扫描件首页：徽标下跨过栏间的 "P O | P C T"，与左栏的
    // "2017 年 3 月 9 日"、"W 画" 同高）。按带排版只能一带接一带，同一高度的几行被排成上下几行，
    // 后面的带整块下移，压到底图里的横线上。两行中字少的改为按原位置的文本框，不参与文字流
    if (ctx.boxes) {
      type LineItem = Extract<Item, { kind: "line" }> & { top: number };
      const lineItems = items.filter((it): it is LineItem => it.kind === "line");
      const gone = new Set<LineItem>();
      for (const a of lineItems) {
        if (a.side !== "full") continue;
        for (const b of lineItems) {
          if (b.side === "full" || !sameRow(a.line, b.line)) continue;
          const m = lineChars(a.line) <= lineChars(b.line) ? a : b;
          if (lineChars(m.line) <= 12) gone.add(m);
        }
      }
      for (const m of gone) {
        ctx.boxes.push(...lineBoxes(m.line, ctx));
        items.splice(items.indexOf(m), 1);
      }
    } else if (flow) {
      // 流式模式：与通栏行同一高度、只有几个字的分栏行并进那一行（徽标下的 "WIPO | PCT" 被识别成 "W 画" 和
      // "P O … P C T"，前者落在左栏范围、后者跨过栏间距）。否则它被挤到下面的分栏带里、占掉左栏的第一行，
      // 左栏的 (51) 比右栏的 (74) 低一行（2026-11-27 WO2017038541A1 首页）
      type LineItem = Extract<Item, { kind: "line" }> & { top: number };
      const lineItems = items.filter((it): it is LineItem => it.kind === "line");
      for (const a of lineItems) {
        if (a.side !== "full") continue;
        for (const b of lineItems) {
          if (b.side === "full" || !items.includes(b) || lineChars(b.line) > 12 || !sameRow(a.line, b.line)) continue;
          if (Math.abs(b.line.baseline - a.line.baseline) > 0.3 * Math.max(a.line.size, b.line.size)) continue;
          a.line = {
            ...a.line, spans: [...a.line.spans, ...b.line.spans].sort((p, q) => p.x0 - q.x0),
            x0: Math.min(a.line.x0, b.line.x0), x1: Math.max(a.line.x1, b.line.x1),
            top: Math.min(a.line.top, b.line.top), bottom: Math.max(a.line.bottom, b.line.bottom),
          };
          a.top = Math.min(a.top, b.top);
          items.splice(items.indexOf(b), 1);
        }
      }
    }

    // 通栏条目把页面切成若干带；分栏条目只有在两侧都有内容的区域才构成分栏带
    const bands: Array<{ cols: boolean; items: typeof items }> = [];
    for (const it of items) {
      const cols = it.side !== "full";
      const last = bands[bands.length - 1];
      if (last && last.cols === cols) last.items.push(it);
      else bands.push({ cols, items: [it] });
    }
    if (bands.some((b) => b.cols)) stats.columnPages++;
    // 流式模式：每页的第一块紧接上一页的内容，不保留页面顶部的空白
    // （原文在这里主动换页的，新的一页从页首排起，保留原来的上边距）
    if (flow && pi > 0 && items.length && !anchor.pageBreakBefore) cursor = items[0].top;
    const pageFirst = blocks.length;

    for (const band of bands) {
      if (!band.cols) {
        cursor += endSection({ cols: 1, colWidths: [right - left], colGap: 0 });
        const out = layoutItems(band.items, pageRight === right ? body : { ...body, x1: pageRight }, cursor, pg.fills, ctx);
        if (flow) markRegion(out.blocks);
        blocks.push(...out.blocks);
        cursor = out.cursor;
      } else {
        let g = gutter!;
        // 右栏的左边界不能在右栏文字的右边：右栏的条目编号（著录项目 "(74)""(81)""(84)"）比正文靠左，栏间距按正文的起点
        // 估出来时编号落在栏外，成了负的首行缩进。LibreOffice 照样画在栏间距里，Word / WPS 在栏边界把它截掉，只剩半个编号
        // （2026-11-29 WO2017038541A1 首页）。右栏从这一带右栏内容最靠左的地方起，栏间距相应变窄（不小于 2 pt）
        // 只看以编号起头的文字行（编号悬在正文左边、成了负的首行缩进；图片、表格伸进栏间距 Word 照样显示），伸出 3 pt 以上才改。
        // 一般的分栏正文不动：右栏整体右移会让跨栏接续的段落接不上
        const rLeft = Math.min(...band.items.filter((i) => i.side === "R" && i.kind === "line" && labelHead(i.line)).map((i) => (i.kind === "line" ? i.line.x0 : Infinity)));
        if (Number.isFinite(rLeft) && rLeft < g.g1 - 3 && rLeft > g.g0 + 2) g = { ...g, g1: rLeft };
        const lw = g.g0 - left + 0.3, rw = right - g.g1 + 0.3;
        if (flow) {
          // 两栏共同的上方空白放在分节之前（单栏节里的空段），左右两栏的顶部对齐
          const gap = Math.min(...band.items.map((i) => i.top)) - cursor - 3;
          if (gap > 2) { blocks.push(spacer(gap)); cursor += gap; }
        }
        cursor += endSection({ cols: 2, colWidths: [Math.round(lw * 2) / 2, Math.round(rw * 2) / 2], colGap: Math.round((g.g1 - g.g0 - 0.6) * 2) / 2 });
        const start = cursor;
        const L = layoutItems(band.items.filter((i) => i.side === "L"), { x0: left, x1: left + lw, overhang: Math.max(0, g.g1 - g.g0 - 4) }, start, pg.fills, ctx);
        // 流式模式：右栏紧接左栏排（同一个分栏节内连续流动），段前距从本带顶部算起
        const rStart = flow ? Math.min(...band.items.map((i) => i.top)) : start;
        const R = layoutItems(band.items.filter((i) => i.side === "R"), { x0: g.g1 - 0.3, x1: right, overhang: body.overhang }, rStart, pg.fills, ctx);
        if (flow) {
          markRegion(L.blocks);
          markRegion(R.blocks);
          // 左栏以图片、表格结束（左栏是附图，右栏是摘要）：右栏的文字在它旁边，不是接着它往下排的续文。分栏符把右栏留在右栏；
          // 不加时 Word 平衡两栏，右栏开头的几行排到了左栏的附图下面（WO2017038541A1 首页，2026-11-27）
          const lastL = [...L.blocks].reverse().find((b) => !(b.kind === "p" && b.tiny && !b.inlineImages));
          const beside = R.blocks.length > 0 && !!lastL && (lastL.kind === "table" || (lastL.kind === "p" && !!lastL.inlineImages));
          // 右栏另起一项（著录项目 "(74) 代理人…"、以编号开头的条目），带又不高（不是满页的两栏正文）：右栏不是左栏的续文，
          // 也加分栏符。不加时由 Word / LibreOffice 平衡两栏决定右栏从哪一行起，译文左右两栏长短变化不一样，分栏点会移动；
          // 被平衡排到栏顶的那一段，段前距在栏顶被去掉（2026-11-27 WO2017038541A1 首页：(74) 比左栏的 (51) 高出一行）
          const firstR = band.items.find((i) => i.side === "R");
          const bandH = Math.max(...band.items.map((i) => (i.kind === "line" ? i.line.bottom : i.top))) - Math.min(...band.items.map((i) => i.top));
          const fresh = !beside && R.blocks.length > 0 && firstR?.kind === "line" && labelHead(firstR.line) && bandH <= 0.5 * pg.height;
          const lead: Para[] = beside || fresh ? [tinyPara({ columnBreakBefore: true })] : [];
          const f = R.blocks[0];
          // 右栏顶部离带顶的距离：分栏符后的段前距 LibreOffice 会去掉，改成固定高度的空段（两种排版引擎都保留）
          if (fresh && f?.kind === "p" && f.spaceBefore > 2 * TINY) { lead.push(spacer(f.spaceBefore - TINY)); f.spaceBefore = 0; }
          blocks.push(...L.blocks, ...lead, ...R.blocks);
          cursor = Math.max(L.cursor, R.cursor);
          continue;
        }
        // 段前距统一改为"固定高度的空段"：
        //   - LibreOffice 把分栏节第一段的段前距放在栏区域之上（右栏顶部随之下移），分栏符后的段前距则被吞掉；
        //   - Word 则保留两者。空段的行高在两种排版引擎中都不会被压缩，位置一致。
        const hoistable = (f: Block | undefined): f is Para => f?.kind === "p" && (!f.tiny || !!f.inlineImages) && f.spaceBefore > 0.5;
        const hoist = (bs: Block[], lead: Para[]) => {
          const f = bs[0];
          if (hoistable(f)) {
            lead.push(spacer(f.spaceBefore - (lead.length ? TINY : 0)));
            f.spaceBefore = 0;
          }
          return [...lead, ...bs];
        };
        blocks.push(...hoist(L.blocks, []));
        if (R.blocks.length) {
          // 右栏：先放一个承载分栏符的极小段落，再放占位空段与右栏内容
          const lead = [tinyPara({ columnBreakBefore: true })];
          blocks.push(...(hoistable(R.blocks[0]) ? hoist(R.blocks, lead) : [...lead, ...R.blocks]));
          R.cursor += TINY;
        }
        cursor = Math.max(L.cursor, R.cursor);
      }
    }
    // 流式模式：记下原 PDF 的分页位置
    if (flow && pi > 0) {
      const f = blocks.slice(pageFirst).find((b): b is Para => b.kind === "p" && (!b.tiny || !!b.inlineImages));
      if (f) f.pageMark = true;
    }
    // 流式模式：没有挂任何东西的页首锚点段落不需要
    if (flow && !anchor.pageBreakBefore && !anchor.images!.length && !anchor.shapes!.length && !anchor.textBoxes!.length && !anchor.diagram) blocks.splice(anchorAt, 1);
  }

  // 流式模式：合并被分栏、分页切断的段落（左栏末段 + 右栏首段、上一页末段 + 下一页首段）
  if (flow) mergeSplitParagraphs(blocks, ctx);
  if (flow) for (const b of blocks) if (b.kind === "table") mergeWrappedRows(b, ctx);
  // 流式模式：表题与下面的表格 / 表格图片、图片与下面的图题保持在同一页
  if (flow) {
    const capRe = /^\s*((table|tab\.)\s*[\dIVXLC]+|TABLE\s+[IVXLC\d]+|表\s*\d+)/i, figRe = /^\s*((fig\.?|figure)\s*\d+|图\s*\d+)/i;
    const real = blocks.filter((b) => !(b.kind === "p" && b.tiny && !b.inlineImages));
    real.forEach((b, i) => {
      const n = real[i + 1];
      if (!n || b.kind !== "p") return;
      const t = textOfPara(b);
      const nIsObj = n.kind === "table" || (n.kind === "p" && !!n.inlineImages);
      if (capRe.test(t) && nIsObj) b.keepNext = true;
      if (b.inlineImages && n.kind === "p" && figRe.test(textOfPara(n))) b.keepNext = true;
      // 题注分成了两段（第二段是题注的续行）
      if ((capRe.test(t) || figRe.test(t)) && n.kind === "p" && !n.inlineImages && n.size === b.size && textOfPara(n).length < 200 && real[i + 2] && (real[i + 2].kind === "table" || (real[i + 2] as Para).inlineImages)) b.keepNext = (n as Para).keepNext = true;
    });
  }

  // 字符间距：同一字体/字号/字形的样本中位数明显偏离 0 时应用（例如样式里设置了紧缩 0.1 磅）
  const paras = collectParas(blocks);
  const spacingOf = new Map<string, number>();
  for (const [k, v] of ctx.spacing) {
    const m = median(v);
    if (v.length >= 2 && Math.abs(m) >= 0.03) spacingOf.set(k, Math.round(m * 20) / 20);
  }
  for (const p of paras) for (const r of p.runs) {
    if (r.tab || r.br) continue;
    const sp = spacingOf.get(fontKey(r));
    const base = r.tracking !== undefined ? Math.round(r.tracking * 20) / 20 : r.paraSpacing ?? sp ?? 0;
    const v = r.lineSpacing !== undefined ? Math.min(r.lineSpacing, base) : base;
    r.spacing = Math.abs(v) >= 0.03 ? v : undefined;
  }
  // 逐行一致模式的安全余量：两端对齐段落的文字略微收紧 0.04 pt/字，Word 会把行重新拉满到栏宽，
  // 视觉上不变，但可避免因度量误差导致某一行比原来长出一点而被折成两行
  if (ctx.mode === "exact") {
    for (const p of paras) {
      if (p.align !== "both") continue;
      for (const r of p.runs) if (!r.tab && !r.br) r.spacing = Math.round(((r.spacing ?? 0) - 0.04) * 100) / 100;
    }
    // 不折行校验：自然宽度 + 字符间距 ≤ 可用宽度；超出的行按差值再收紧（字宽数据来自 PDF 自身的字体度量）
    for (const p of paras) {
      for (const f of p.lineFits ?? []) {
        const rs = p.runs.slice(f.start, f.end).filter((r) => !r.tab && !r.br);
        if (!rs.length) continue;
        const sp = Math.min(...rs.map((r) => r.spacing ?? 0));
        const need = f.natural + sp * f.chars;
        // 余量随字数增加：Word / LibreOffice 排版时每个字的字宽都按设备单位取整，一行几十个字累计能差出半个多 pt。
        // 固定 0.3 pt 时，Arial 粗体 50 个字的标题收紧到只差 0.6 pt 仍被 LibreOffice 折成两行（HCformer 第 10 页）
        const margin = Math.max(0.3, 0.02 * f.chars);
        if (need > f.avail - margin) {
          const v = Math.floor(((f.avail - margin - f.natural) / Math.max(1, f.chars)) * 20) / 20;
          if (v > -1) for (const r of rs) r.spacing = Math.min(r.spacing ?? 0, v);
        }
      }
      delete p.lineFits;
    }
  }

  // 标题识别：字号明显大于正文的短段落
  stats.paragraphs = paras.filter((p) => !p.tiny).length;
  const sizeChars = new Map<number, number>();
  const fontChars = new Map<string, number>();
  for (const p of paras) for (const r of p.runs) {
    sizeChars.set(r.size, (sizeChars.get(r.size) ?? 0) + r.text.length);
    fontChars.set(r.font, (fontChars.get(r.font) ?? 0) + r.text.length);
  }
  const bodySize = [...sizeChars.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 11;
  const bodyFont = [...fontChars.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ?? "Times New Roman";
  const topLevel = blocks.filter((b): b is Para => b.kind === "p" && !b.tiny);
  // 标题：按"视觉样式"（字号、粗细、字体、颜色）分组；字号明显大于正文，或带编号且样式与正文不同的短段落
  const sig = (p: Para) => {
    const r = p.runs.find((x) => x.text.trim()) ?? p.runs[0];
    return r ? `${p.size}|${r.bold ? 1 : 0}|${r.font}|${r.color}|${r.italic ? 1 : 0}` : "";
  };
  const cands = topLevel.filter((p) => isHeadingCandidate(p, bodySize, bodyFont));
  const sigs = [...new Set(cands.map(sig))].sort((a, b) => Number(b.split("|")[0]) - Number(a.split("|")[0]) || Number(b.split("|")[1]) - Number(a.split("|")[1]));
  // 同一样式出现过多（像正文一样频繁）的不算标题
  const counts = new Map<string, number>();
  for (const p of topLevel) counts.set(sig(p), (counts.get(sig(p)) ?? 0) + 1);
  const valid = sigs.filter((g) => (counts.get(g) ?? 0) <= Math.max(3, topLevel.length * 0.15));
  for (const p of cands) {
    const k = valid.indexOf(sig(p));
    if (k >= 0) p.heading = Math.min(3, k + 1);
  }

  // 流式模式：页眉页脚
  const hfOut = flow ? buildHeaders(hf, notes, notesBottom, { x0: left, x1: right }, right, ctx, headerDist ?? mTop / 2, furniture, front) : undefined;
  // 完整性校验：每页计入 Word 在这一页实际显示的页眉页脚（页码域按该页的页码展开），而不是判成页眉页脚的原文——
  // 判错的行若没有写进去，缺的字会如实计为未转换
  if (hfOut) {
    const shown = (ps: Para[] | undefined, i: number) => (ps ?? []).map((p) => p.runs.map((r) =>
      r.field === "PAGE" ? String(i + hfOut.start).padStart(r.fieldDigits ?? 0, "0") : r.field === "NUMPAGES" ? String(pre.length) : r.tab ? "" : r.text).join("")).join("\n");
    const fo = hfOut.front;
    // 前置部分第 i 页印的罗马数字：它第一页印 fo.start
    const romanAt = (i: number, upper: boolean) => { const t = toRoman(fo!.start + i - front!.first); return upper ? t.toUpperCase() : t; };
    const shownFront = (ps: Para[] | undefined, i: number) => (ps ?? []).map((p) => p.runs.map((r) =>
      r.field === "PAGE" && r.fieldFormat ? romanAt(i, r.fieldFormat === "ROMAN")
        : r.field === "PAGE" ? String(i + hfOut.start) : r.tab ? "" : r.text).join("")).join("\n");
    pre.forEach((_, i) => {
      // 印页码之前的几页（lead）：扉页以外的页用首页的页眉；首页的页脚里有首页的注释时这几页没有页脚
      if (lead !== undefined && i > 0 && i < lead) {
        rasterText.push(shown(hfOut.headers.first, i), notes.length ? "" : shown(hfOut.footers.first, i));
        return;
      }
      const part = i === 0 && hfOut.headers.first ? "first" : hfOut.headers.even && (i + hfOut.start) % 2 === 0 ? "even" : "default";
      // 前置部分的页（封面用首页的那一套，与正文相同）
      if (fo && front && i >= front.first && i <= front.last && part !== "first") {
        rasterText.push(shownFront(fo.headers.default, i), shownFront(fo.footers.default, i));
        return;
      }
      rasterText.push(shown(hfOut.headers[part], i), shown(hfOut.footers[part], i));
    });
  }
  // 去掉的排版断词连字符：计入完整性校验
  if (ctx.softHyphens) rasterText.push("-".repeat(ctx.softHyphens));
  if (ctx.leaders) rasterText.push(ctx.leaders);

  return {
    pageW, pageH,
    margins: flow ? { top: mTop, bottom: mBottom, left, right: pageW - right } : { top: marginTop, bottom: marginBottom, left, right: pageW - right },
    blocks,
    finalSection: curSection,
    bodyFont, bodySize,
    stats: {
      ...stats, images: stats.images + iconCount, figures: figureCount, equations: equationCount, inlineMath: inlineMathCount,
      ...(scanStats.textPages.length || scanStats.formPages.length || scanStats.blockPages.length ? { scan: scanStats } : {}),
      ...(diagramStats.pages.length ? { diagram: diagramStats } : {}),
    },
    rasterText: rasterText.join("\n"),
    mode: ctx.mode,
    ...(hfOut ? { headers: hfOut.headers, footers: hfOut.footers, pageNumStart: hfOut.front || lead !== undefined ? undefined : hfOut.pageNumStart, headerDist, footerDist } : {}),
    ...(hfOut?.front ? { front: hfOut.front } : {}),
    ...(lead !== undefined ? { lead: { page: lead, footer: !notes.length } } : {}),
    ...(furniture?.notes.length ? { notes: furniture.notes } : {}),
    ...(watermark ? { watermark } : {}),
  };
}

const textOfPara = (p: Para) => p.runs.map((r) => (r.tab ? "\t" : r.text)).join("");

/** 把 b 的文字接到 a 的末尾（断开处的空格、软连字符按两侧文字处理） */
/** 并段用到的上下文：判断行尾连字符是不是排版断词 */
type JoinCtx = Pick<Ctx, "words" | "hyphenated" | "counts" | "softHyphens">;

function appendRuns(a: Para, b: Para, ctx: JoinCtx) {
  const tail = a.runs[a.runs.length - 1], head = b.runs[0];
  if (tail && head && !tail.tab && !head.tab) {
    tail.text = tail.text.replace(/\s+$/, "");
    const ht = head.text.replace(/^\s+/, "");
    if (/[A-Za-z]-$/.test(tail.text) && /^[A-Za-z]/.test(ht) && isSoftHyphen(tail.text.slice(0, -1), ht, ctx.words, ctx.hyphenated, ctx.counts)) {
      tail.text = tail.text.slice(0, -1);
      ctx.softHyphens++;
    } else if (!/[-‐]$/.test(tail.text) && !(CJK.test(tail.text.slice(-1)) && CJK.test(ht[0] ?? ""))) tail.text += " ";
    head.text = ht;
  }
  if (b.pageMark && head) a.runs.push({ ...head, text: "", pageMark: true });
  a.runs.push(...b.runs.filter((r) => r.tab || r.text));
}

/**
 * 流式模式：没有横线分开的表格里，名称一栏折行的续行被拆成了单独的行（认购协议附表 I-C 股权表：“James Tan (options
 * granted” / “under 2011 Equity Incentive” / “Plan)”三行，数量、比例只在第一行，2026-11-30）：译文里一个股东名称断成三格，
 * 各自翻译。只有第一格有字、其余格都空的行，若读得出是上一行第一格的续行，就并进那一格。
 *
 * 只有第一格有字的行也可能是一条独立的条目（没有数量的股东“eBay”、小计、分组标题）：并错了就把两个股东合成一个，
 * 数量也归错了人（2026-12-01 复核：“Alpha Holdings｜100”下面的“eBay｜空”只因小写起头就被并成“Alpha Holdings eBay｜100”）。
 * 所以从上往下逐行看，每一行与上一行（含已并进来的续行）的整段文字比较，把证据加起来，合计两分才并：
 * - 文字：上一格括号没闭合（3）；这一行只是公司名称的后缀 Limited、I, L.P.、Plan)（3）；上一格以逗号、& 或 and / of 等
 *   连接词结尾（2）；这一行小写起头（1，也可能是 eBay 这样的名称）；上一格缺公司后缀、这一行（连同紧跟的后缀行）以
 *   Limited / L.P. 等收尾，名称在这一行才写完（1）；上一格已是完整的公司名称（-1）
 * - 折行：这一行的第一个词放不进上一格末行（排版只能折到下一行）（1）；放得进还有富余（-1，不是自然折行）
 * - 行距：这一行紧跟上一格末行，明显小于表里条目之间的间距（2）；与条目间距一样宽，而表里能看出行距比条目间距小，
 *   或比条目间距还宽（-2）；悬挂缩进的续行（比首行靠右）（1）
 * - 不并：两行之间有横线、字号不同、比上一格首行更靠左（凸出）、以编号或项目符号起头
 * 证据不足时保留独立的行：漏并只是一个名称占两格，错并会改变内容。连续几行都是续行（名称跨四行：
 * “… (options granted” / “under 2011 Equity” / “Incentive Plan, vesting” / “shares)”）逐行并进同一格，括号闭合以前都算续行
 */
export function mergeWrappedRows(t: Table, ctx: JoinCtx) {
  const textOf = (c: Cell | undefined) => (c?.blocks ?? []).map((p) => textOfPara(p)).join(" ").trim();
  const ruled = (b: Border | null | undefined) => !!b && b.width > 0 && b.color !== "none";
  const othersHaveText = (row: Table["rows"][number]) => row.cells.slice(1).some((c) => textOf(c));
  const SUFFIX_LINE = /^(?:Limited|Ltd\.?|L\.?P\.?|LLC|Inc\.?|Co\.,? Ltd\.?|Corp(?:oration|\.)?|(?:[IVX]+|\d+),? L\.?P\.?|Plan\)?|Partners?|Pte\.? Ltd\.?|GmbH|S\.A\.|B\.V\.|N\.V\.|AG)$/i;
  const ENTITY_END = /\b(?:Limited|Ltd\.?|Inc\.?|L\.P\.|LLC|Corporation|Corp\.|GmbH|Pte\. Ltd\.)(?:\s*\([^()]*\))?$/;
  const openCount = (s: string) => (s.match(/[(（[]/g) ?? []).length - (s.match(/[)）\]]/g) ?? []).length;
  // 表里的行距（同一格里折行的两行基线间距）、条目间距（相邻两条都在别的栏有字的条目之间）、第一栏文字的右界
  const pitches: number[] = [], gaps: number[] = [];
  let colRight = -Infinity;
  for (const row of t.rows) for (const [k, c] of row.cells.entries()) {
    const g = c.geo;
    if (g && g.lines >= 2) pitches.push((g.lastBase - g.firstBase) / (g.lines - 1));
    if (g && k === 0) colRight = Math.max(colRight, g.maxX1);
  }
  for (let r = 1; r < t.rows.length; r++) {
    const a = t.rows[r - 1], b = t.rows[r], ga = a.cells[0]?.geo, gb = b.cells[0]?.geo;
    if (ga && gb && a.cells.length === b.cells.length && othersHaveText(a) && othersHaveText(b)) gaps.push(gb.firstBase - ga.lastBase);
  }
  const linePitch = pitches.length ? median(pitches) : undefined;
  const entryGap = gaps.length >= 2 ? median(gaps) : undefined;
  const lone = (r: number) => {
    const row = t.rows[r], prev = t.rows[r - 1];
    return !!row && !!prev && row.cells.length === prev.cells.length && row.cells.length >= 2 && !!textOf(row.cells[0]) && !othersHaveText(row) &&
      !row.cells.some((c) => c.vMerge === "restart") && row.cells[0].blocks.length === 1;
  };
  /** 这一行连同紧跟的后缀行（“Investments Asia 8 (Cayman)” / “Limited”）：看名称在哪一行写完 */
  const unitText = (r: number) => {
    let s = textOf(t.rows[r].cells[0]);
    for (let k = r + 1; lone(k) && (openCount(s) > 0 || SUFFIX_LINE.test(textOf(t.rows[k].cells[0]))); k++) s += " " + textOf(t.rows[k].cells[0]);
    return s;
  };

  const evidence = (above: string, r: number, ga: Cell["geo"], gb: Cell["geo"]): number => {
    const below = textOf(t.rows[r].cells[0]);
    let score = 0;
    const open = openCount(above);
    if (open > 0) score += 3;
    else if (SUFFIX_LINE.test(below)) score += 3;
    else if (/(?:[,，&]|\b(?:and|or|of|the|for|in|under|to|de|du))$/i.test(above)) score += 2;
    else if (/^[a-z]/.test(below)) score += 1;
    if (open <= 0 && ENTITY_END.test(above)) score -= 1;
    else if (open <= 0 && !SUFFIX_LINE.test(below) && /^[A-Z]/.test(below) && ENTITY_END.test(unitText(r))) score += 1;
    if (ga && gb) {
      const size = Math.max(ga.size, gb.size), gap = gb.firstBase - ga.lastBase;
      if (gb.x0 < ga.x0 - 0.6 * size) return -9;
      if (gb.x0 > ga.x0 + 0.6 * size) score += 1;
      if (Number.isFinite(colRight) && gb.firstWord > 0) {
        const end = ga.lastX1 + 0.25 * size + gb.firstWord;
        if (end > colRight + 0.15 * size) score += 1;
        else if (end <= colRight - 0.5 * size) score -= 1;
      }
      if (entryGap !== undefined) {
        if (gap <= entryGap - 0.3 * size) score += 2;
        else if (gap >= entryGap + 0.5 * size) score -= 2;
        else if (linePitch !== undefined && entryGap - linePitch >= 0.3 * size && gap >= entryGap - 0.15 * size) score -= 2;
      }
    }
    return score;
  };

  for (let r = 1; r < t.rows.length; r++) {
    if (!lone(r)) continue;
    const row = t.rows[r], prev = t.rows[r - 1];
    const first = textOf(row.cells[0]), above = textOf(prev.cells[0]);
    if (!above || ruled(row.cells[0].borders.top) || ruled(prev.cells[0].borders.bottom)) continue;
    const head = first.split(/\s/)[0];
    if (BULLET.test(head) || CLAUSE_LABEL.test(head)) continue;
    const ga = prev.cells[0].geo, gb = row.cells[0].geo;
    if (ga && gb && Math.abs(ga.size - gb.size) > 0.5) continue;
    if (evidence(above, r, ga, gb) < 2) continue;
    const target = [...prev.cells[0].blocks].reverse().find((p) => textOfPara(p).trim());
    if (!target) continue;
    appendRuns(target, row.cells[0].blocks[0], ctx);
    if (ga && gb) { ga.lastBase = gb.lastBase; ga.lines += gb.lines; ga.lastX1 = gb.lastX1; ga.maxX1 = Math.max(ga.maxX1, gb.maxX1); }
    prev.height += row.height;
    t.rows.splice(r, 1);
    r--;
  }
}

/** 流式模式：合并被分栏、分页切断的段落 */
function mergeSplitParagraphs(blocks: Block[], ctx: Ctx) {
  const body = blocks.filter((b): b is Para => b.kind === "p" && !b.tiny && textOfPara(b).length > 40);
  if (!body.length) return;
  const sizeN = new Map<number, number>(), fontN = new Map<string, number>();
  for (const p of body) {
    sizeN.set(p.size, (sizeN.get(p.size) ?? 0) + 1);
    const f = p.runs.find((r) => r.text.trim())?.font ?? "";
    fontN.set(f, (fontN.get(f) ?? 0) + 1);
  }
  const bodySize = [...sizeN.entries()].sort((a, b) => b[1] - a[1])[0][0];
  const bodyFont = [...fontN.entries()].sort((a, b) => b[1] - a[1])[0][0];
  // 正文段落普遍首行缩进（如 IEEE）：栏首没有缩进的段落就是上一栏的延续
  const indented = body.filter((p) => Math.abs(p.size - bodySize) < 0.3 && p.firstLine > 0.5 * p.size).length;
  const indentStyle = indented >= 3 && indented >= 0.25 * body.length;

  // 段落里的制表符只在开头的编号之后（"(e)⇥All payments …"、"(d)⇥(i)⇥The Purchase Price …"：首行缩进、编号后跳到制表位起排）：
  // 制表位只管首行的编号，续段接上来不受影响。原来带制表位的段落一律不与下一页的续段合并，跨页的条款在页首断成两段、
  // 分开翻译："together with interest on such amount from" / "the Closing Date to …" 译文丢了“利息”（Project Panther APA
  // 第 2.8(e)、2.11(c) 款，2026-12-03）
  const labelTabsOnly = (a: Para) => {
    if (a.runs.some((r) => r.br)) return false;
    const parts = textOfPara(a).split("\t");
    if (parts.length < 2) return false;
    const heads = parts.slice(0, -1).map((t) => t.trim());
    return heads.some(Boolean) && heads.every((t) => !t || BULLET.test(t) || CLAUSE_LABEL.test(t)) && /\S/.test(parts[parts.length - 1]);
  };
  // 日文权利要求按要素分行排，最后一个要素停在页末、下一页页首一行写完这句（"…前記入力画像フレームを補正する" /
  // "請求項4に記載の映像処理装置。"）：页内的同样两行按要素规则（element）接成一段，跨页时上一段末行没排满、
  // 原来一律不接，"根据权利要求4所述的视频处理装置"被拆到下一段，从属关系读不清（2026-12-10 会话 f0c400b3，
  // WO2017038541A1 第5、14项）。与页内同一规则：上一段以逗号结束，或以平假名结束（句子没写完）而下一段第一句不长于
  // 一行、写完这句，或以格助词开头；下一段从上一段正文左边界到缩进三个字之间起排，不以编号、段落号开头
  const elementCont = (a: Para, at: string, b: Para, bt: string) => {
    if (ctx.mode !== "flow" || !CJK.test(at.slice(-1)) || /^[\[［【〔(（]/.test(bt)) return false;
    const first = bt.match(/^[^。．]*[。．]/)?.[0].replace(/\s+/g, "");
    if (!(/[、，,]$/.test(at) || (/[\u3041-\u3096]$/.test(at) && ((!!first && first.length <= 40) || /^[をにがでへ]/.test(bt))))) return false;
    const left = b.indLeft + Math.min(0, b.firstLine);
    return left >= a.indLeft - 1.5 && left <= a.indLeft + 3 * Math.max(a.size, b.size);
  };
  const canMerge = (a: Para, b: Para) => {
    if ((a.tabs.length && !a.labelTab && !labelTabsOnly(a)) || b.tabs.length || b.floats?.length) return false;
    const at = textOfPara(a).trimEnd(), bt = textOfPara(b).trimStart();
    if (!a.lastFull && !elementCont(a, at, b, bt)) return false;
    // 下一页页首只剩一行续行时，左右的空白可能恰好接近对称，被误判成居中：
    // 上一段在句子中间断开、这一行以句末标点收尾，仍是续行（居中的标题不以句号结尾）
    const strayCenter = b.align === "center" && !b.runs.some((r) => r.br) && /[。.!?！？；;]["'”’)\]]?$/.test(bt) && !/[.!?。！？:：；;]["'”’)\]]?$/.test(at);
    if (!(a.align === "both" || a.align === "left") || !(b.align === "both" || b.align === "left" || strayCenter)) return false;
    // 识别文字层的段落字号按字种给、逐行忽大忽小（同一页的正文 8–11.5pt）：相差不超过三成就算同一字号
    if (Math.abs(a.size - b.size) > (a.ocr && b.ocr ? Math.max(0.3, 0.3 * Math.max(a.size, b.size)) : 0.3) || Math.abs(b.firstLine) > 0.3 * b.size) return false;
    if (isHeadingCandidate(a, bodySize, bodyFont) || isHeadingCandidate(b, bodySize, bodyFont)) return false;
    if (!at || !bt || ((BULLET.test(bt.split(/\s/)[0]) && !longVowel(at, bt.split(/\s/)[0])) || CLAUSE_LABEL.test(bt.split(/\s/)[0]))) return false;
    // 图题、表题自成一段（"TABLE V: …""Fig. 2: …"），不能并进上一段
    if (/^((fig\.?|figure|table)\s*[\dIVXLC]+[a-z]?\s*[:.．：]|TABLE\s+[IVXLC\d]+\b|[图表]\s*\d+)/i.test(bt)) return false;
    // 悬挂缩进的条款在页首接着排：下一页第一段没有编号、左缩进与上一页末段的正文对齐，就是同一条款的续行
    // （新的条款都以编号开头，已在上面排除）
    const hangCont = a.firstLine < -0.5 && Math.abs(b.indLeft - a.indLeft) <= 1.5 && Math.abs(b.firstLine) <= 0.5;
    return indentStyle || hangCont || !/[.!?。！？:：]["'”’)\]]?$/.test(at) || /^[a-z]/.test(bt);
  };
  const out: Block[] = [];
  let last: Para | null = null;
  const lastCellPara = (t: Table): Para | undefined => {
    const row = t.rows[t.rows.length - 1];
    const cell = row && [...row.cells].reverse().find((c) => c.blocks.some((x) => textOfPara(x).trim()));
    const ps = cell?.blocks.filter((x) => textOfPara(x).trim());
    return ps?.[ps.length - 1];
  };
  const continuesCell = (a: Para, b: Para) => {
    const at = textOfPara(a).trimEnd(), bt = textOfPara(b).trimStart();
    return !!at && !!bt && !b.tabs.length && !b.floats?.length && !b.inlineImages?.length && b.heading === undefined &&
      Math.abs(a.size - b.size) <= 0.3 && !/[.!?。！？:：;；]["'”’)\]]?$/.test(at) &&
      (/^[a-z]/.test(bt) || (CJK.test(at.slice(-1)) && CJK.test(bt[0])) || /^(?:Limited|Ltd\.?|L\.P\.|LLC|Inc\.?)\b/.test(bt)) &&
      !BULLET.test(bt.split(/\s/)[0]) && !CLAUSE_LABEL.test(bt.split(/\s/)[0]);
  };
  const openBracket = (t: string) => (t.match(/[(（[]/g) ?? []).length > (t.match(/[)）\]]/g) ?? []).length;
  const closesCell = (a: Para, b: Para) => {
    const bt = textOfPara(b).trim();
    return !!bt && bt.length <= 80 && !b.tabs.length && !b.floats?.length && !b.inlineImages?.length && !b.images?.length &&
      b.heading === undefined && !b.runs.some((r) => r.br) && Math.abs(a.size - b.size) <= 0.3 &&
      !BULLET.test(bt.split(/\s/)[0]) && !CLAUSE_LABEL.test(bt.split(/\s/)[0]);
  };
  let cellCont: Para | null = null;
  for (const b of blocks) {
    if (b.kind === "p" && b.tiny) {
      if (b.sectionEnd || b.inlineImages || b.borderBottom || b.pageBreakBefore) last = null;
      out.push(b);
      continue;
    }
    // 上一页以表格收尾、末格的文字停在句子中间，这一页第一段是它的续行（释义表的最后一条释义跨页：
    // “…resulting from the conversion of the full” / “principal amount of the Note;”，2026-11-30 认购协议）：
    // 续行并进那一格。续行只有一行时两侧留白可能恰好接近，被当成居中，所以不看对齐方式。
    // 表格与续行之间的页首标记段（PageStart：没有文字的小段）跳过
    let k = out.length - 1;
    while (k >= 0) {
      const o = out[k];
      if (o.kind !== "p" || !o.tiny || textOfPara(o).trim() || o.sectionEnd || o.inlineImages?.length || o.images?.length) break;
      k--;
    }
    const prev = k >= 0 ? out[k] : undefined;
    const tail = prev?.kind === "table" ? lastCellPara(prev) : undefined;
    if (b.kind === "p" && b.regionStart && tail && continuesCell(tail, b)) {
      appendRuns(tail, b, ctx);
      cellCont = tail;
      continue;
    }
    // 续行之后紧跟的几行（股东名称跨页后剩下三行：“Limited (and including the” / “Convertible Note Conversion” /
    // “Shares)”，2026-12-01 认购协议附表 I-C）：那一格的括号还没闭合时，后面不带编号、字号相同的短行也是同一格的续行，
    // 括号闭合为止
    if (b.kind === "p" && tail && tail === cellCont && openBracket(textOfPara(tail)) && closesCell(tail, b)) {
      appendRuns(tail, b, ctx);
      continue;
    }
    cellCont = null;
    if (b.kind === "p" && last && b.regionStart && last.regionEnd && canMerge(last, b)) {
      appendRuns(last, b, ctx);
      last.regionEnd = b.regionEnd;
      last.lastFull = b.lastFull;
      continue;
    }
    out.push(b);
    last = b.kind === "p" ? b : null;
  }
  blocks.splice(0, blocks.length, ...out);
}

/** 流式模式：由每页的页眉页脚行生成首页 / 奇数页 / 偶数页的页眉页脚，页码改为 PAGE 域 */
function buildHeaders(hf: Array<{ head: Line[]; foot: Line[]; imgs: ImageBox[]; mid: number }>, notes: Para[], notesBottom: number, body: Region, right: number, ctx: Ctx, headerTop: number,
  furniture?: Furniture, front?: FrontMatter):
  { headers: HeaderSet; footers: HeaderSet; pageNumStart?: number; start: number; front?: NonNullable<DocModel["front"]> } | undefined {
  const n = hf.length;
  if (!hf.some((x) => x.head.length || x.foot.length || x.imgs.length) && !notes.length) return undefined;
  const lineText = (l: Line) => l.spans.map((s) => s.text).join(" ");
  // 页码：印刷的数字 - 页序号 在多数页上一致
  let pageNumStart: number | undefined;
  const pick: FurniturePick | undefined = furniture?.pick;
  if (pick) pageNumStart = pick.pageNumStart;
  else if (n >= 2) {
    const off = new Map<number, Set<number>>();
    hf.forEach((x, i) => {
      for (const l of [...x.head, ...x.foot]) for (const m of lineText(l).matchAll(/(?<![\d.,])\d{1,4}(?![\d.,]?\d)/g)) {
        const k = Number(m[0]) - i;
        if (!off.has(k)) off.set(k, new Set());
        off.get(k)!.add(i);
      }
    });
    const best = [...off.entries()].sort((a, b) => b[1].size - a[1].size)[0];
    if (best && best[1].size >= Math.max(2, Math.ceil(n * 0.5))) pageNumStart = best[0];
  }
  const printed = (i: number) => i + (pageNumStart ?? 1);
  // 总页数（"第 3 页 共 12 页""Page 3 of 12""3 / 12"）：页码从 1 起、每页都印着同一个数且等于页数时写成 NUMPAGES 域，
  // 可编辑排版重新分页、增删内容后仍然正确。只转换了部分页时印的总数大于页数，保持原文
  const TOTAL = new RegExp(`(?:共\\s*|of\\s+|/\\s*|／\\s*)${n}(?!\\d)`);
  const totalPages = pageNumStart === 1 && n >= 2 &&
    hf.filter((x) => [...x.head, ...x.foot].some((l) => TOTAL.test(lineText(l).replace(/\s+/g, " ")))).length >= Math.max(2, Math.ceil(n * 0.5));

  const markPage = (p: Para, num: number, field: "PAGE" | "NUMPAGES" = "PAGE", digits = 0) => {
    const s = String(num).padStart(digits, "0");
    const re = new RegExp(`(?<!\\d)${s}(?!\\d)`, "g");
    let idx = field === "PAGE" ? p.runs.findIndex((r) => !r.tab && !r.field && r.text.trim() === s) : -1;
    let at = -1;
    if (idx < 0) {
      for (let k = p.runs.length - 1; k >= 0 && idx < 0; k--) {
        const r = p.runs[k];
        if (r.tab || r.field) continue;
        const ms = [...r.text.matchAll(re)];
        if (ms.length) { idx = k; at = ms[ms.length - 1].index!; }
      }
    } else at = p.runs[idx].text.indexOf(s);
    if (idx < 0) return false;
    const r = p.runs[idx];
    const parts: Run[] = [];
    if (at > 0) parts.push({ ...r, text: r.text.slice(0, at) });
    // 补零的页码：各页页码位数相同时，前导零写成文字、后面接普通 PAGE 域（LibreOffice 等不支持数字格式开关的
    // 程序也显示正确）；位数会变（第 9 页到第 10 页）时才用 PAGE \# "000000"
    const lead = digits > String(num).length ? s.slice(0, digits - String(num).length) : "";
    const sameWidth = String(printed(0)).length === String(printed(n - 1)).length;
    if (lead && sameWidth) parts.push({ ...r, text: lead }, { ...r, text: String(num), field });
    else parts.push({ ...r, text: s, field, ...(lead ? { fieldDigits: digits } : {}) });
    if (at + s.length < r.text.length) parts.push({ ...r, text: r.text.slice(at + s.length) });
    p.runs.splice(idx, 1, ...parts);
    return true;
  };
  const mk = (ls: Line[], i: number, kind: "head" | "foot" = "head"): Para[] => {
    const out = mkText(ls, i);
    const imgs = (hf[i]?.imgs ?? []).filter((im) => (kind === "head") === ((im.y0 + im.y1) / 2 < hf[i].mid));
    if (imgs.length) {
      if (!out.length) out.push(tinyPara({}));
      const host = out[0];
      if (kind === "head") {
        // 相对页边距 / 第一段顶部：浏览器预览按偏移量直接定位，与 Word 一致
        const top = ls.length ? Math.min(...ls.map((l) => l.baseline - baselineOffset(l.size * 1.17, l.size))) : headerTop;
        host.hfImages = imgs.map((img) => ({ img, dx: img.x0 - body.x0, dy: img.y0 - top }));
      } else host.images = imgs;
    }
    return out;
  };
  const mkText = (ls: Line[], i: number): Para[] => {
    const out: Para[] = [];
    let cur: number | null = null;
    for (const l of [...ls].sort((a, b) => a.top - b.top)) {
      const p = buildPara([l], body, right, ctx);
      p.lineHeight = Math.round(l.size * 1.17 * 20) / 20;
      const top = l.baseline - baselineOffset(p.lineHeight, l.size);
      p.spaceBefore = cur === null ? 0 : Math.max(0, top - cur);
      cur = top + p.lineHeight;
      // 先标总页数（最后一页的页码与总页数相同，总数在后）
      if (totalPages && TOTAL.test(p.runs.map((r) => r.text).join("").replace(/\s+/g, " "))) markPage(p, n, "NUMPAGES");
      // 页码域只放在真正的页码位上（furniture.ts 逐位确认过的行）；页眉里恰好等于该页页码的版本号、条款号保持原文
      if (pageNumStart !== undefined && (!furniture || furniture.pageNumberLines.has(l))) markPage(p, printed(i));
      const digits = furniture?.paddedPageLines.get(l);
      if (pageNumStart !== undefined && digits) markPage(p, printed(i), "PAGE", digits);
      delete p.lineFits;
      out.push(p);
    }
    return out;
  };
  const imgSig = (p: Para) => [...(p.hfImages ?? []).map((h) => h.img), ...(p.images ?? [])].map((im) => `${Math.round(im.x0)},${Math.round(im.y0)},${Math.round(im.x1)},${Math.round(im.y1)}`).join(";");
  const sigOf = (ps: Para[]) => ps.map((p) => `${p.align}|${p.tabs.map((t) => t.align + t.pos).join(",")}|${p.runs.map((r) => (r.field ? "#" : r.tab ? "\t" : r.text)).join("")}|${imgSig(p)}`).join("\n");
  const sig = (i: number) => sigOf(mk(hf[i].head, i)) + "||" + sigOf(mk(hf[i].foot, i, "foot"));
  const rest = [...Array(n).keys()].slice(1);
  const odd = rest.filter((i) => printed(i) % 2 === 1), even = rest.filter((i) => printed(i) % 2 === 0);
  // 每组取出现最多的页眉页脚（个别页面不同时以多数为准）
  const sigs = new Map<number, string>();
  const sigAt = (i: number) => { if (!sigs.has(i)) sigs.set(i, sig(i)); return sigs.get(i)!; };
  const major = (ids: number[]) => {
    const n = new Map<string, number[]>();
    for (const i of ids) { const k = sigAt(i); if (!n.has(k)) n.set(k, []); n.get(k)!.push(i); }
    return [...n.values()].sort((a, b) => b.length - a.length)[0]?.[0];
  };
  // 代表页：furniture.ts 已按文字身份选定（其余页只留下了与代表页相同的行，每一行都能原样再现）。
  // 页眉页脚里只有图片（扫描页上每页相同的公开号条）时它没有依据，按多数页选
  const byText = pick && hf.some((x) => x.head.length || x.foot.length) ? pick : undefined;
  const oddRep = byText ? byText.defPage : major(odd), evenRep = byText ? byText.evenRep : major(even);
  const evenOdd = byText ? byText.evenOdd : oddRep !== undefined && evenRep !== undefined && sigAt(oddRep) !== sigAt(evenRep);
  const defPage = byText ? byText.defPage : evenOdd ? oddRep! : major(rest) ?? 0;
  const rep0 = evenOdd && printed(0) % 2 === 0 ? evenRep! : defPage;
  const titlePg = notes.length > 0 || (byText ? byText.titlePg : n > 1 && sigAt(0) !== sigAt(rep0));
  const headers: HeaderSet = { default: mk(hf[defPage].head, defPage) };
  const footers: HeaderSet = { default: mk(hf[defPage].foot, defPage, "foot") };
  if (evenOdd) { headers.even = mk(hf[evenRep!].head, evenRep!); footers.even = mk(hf[evenRep!].foot, evenRep!, "foot"); }
  if (titlePg) {
    headers.first = mk(hf[0].head, 0);
    const f0 = mk(hf[0].foot, 0, "foot");
    if (notes.length && f0.length && hf[0].foot.length) {
      const top = Math.min(...hf[0].foot.map((l) => l.top));
      f0[0].spaceBefore = Math.max(0, top - notesBottom - 2);
    }
    footers.first = [...notes, ...f0];
  }
  // 前置部分：取它第一页的页眉页脚，罗马数字页码换成罗马数字格式的 PAGE 域；封面仍用首页那一套
  let frontOut: NonNullable<DocModel["front"]> | undefined;
  if (front) {
    const i = front.first;
    const fHeaders: HeaderSet = { default: mk(hf[i].head, i) }, fFooters: HeaderSet = { default: mk(hf[i].foot, i, "foot") };
    const token = front.upper ? toRoman(front.value).toUpperCase() : toRoman(front.value);
    const re = new RegExp(`(?<![A-Za-z])${token}(?![A-Za-z])`);
    let marked = false;
    for (const p of [...fFooters.default!, ...fHeaders.default!]) {
      const k = p.runs.findIndex((r) => !r.tab && !r.field && re.test(r.text));
      if (k < 0 || marked) continue;
      const r = p.runs[k], at = r.text.search(re);
      const parts: Run[] = [];
      if (at > 0) parts.push({ ...r, text: r.text.slice(0, at) });
      parts.push({ ...r, text: token, field: "PAGE", fieldFormat: front.upper ? "ROMAN" : "roman" });
      if (at + token.length < r.text.length) parts.push({ ...r, text: r.text.slice(at + token.length) });
      p.runs.splice(k, 1, ...parts);
      marked = true;
    }
    if (marked) {
      if (titlePg) { fHeaders.first = headers.first; fFooters.first = footers.first; }
      frontOut = { headers: fHeaders, footers: fFooters, fmt: front.upper ? "upperRoman" : "lowerRoman", start: front.value, bodyStart: printed(front.last + 1) };
    }
  }
  return { headers, footers, pageNumStart: pageNumStart !== undefined && pageNumStart !== 1 ? pageNumStart : undefined, start: pageNumStart ?? 1, ...(frontOut ? { front: frontOut } : {}) };
}

type PageItem = { side: "full" | "L" | "R" } & (
  | { kind: "line"; line: Line }
  | { kind: "table"; t: TableDraft }
  | { kind: "rule"; h: HSeg }
  | { kind: "break" }
  /** 独占一段的行内图片（行间公式、图） */
  | { kind: "image"; imgs: ImageBox[] }
  /** 旁边有文字的图片：挂在紧随其后的那一行所在的段落上，文字环绕 */
  | { kind: "float"; img: ImageBox }
);

/** 在一个区域（整页版心 / 某一栏）内按纵向顺序排布行、表格、分隔线 */
function layoutItems(items: Array<PageItem & { top: number }>, r: Region, cursor: number, fills: FillRect[], ctx: Ctx): { blocks: Block[]; cursor: number } {
  const blocks: Block[] = [];
  let pending: Line[] = [];
  const floats = new Map<Line, ImageBox[]>();
  let waiting: ImageBox[] = [];
  // 本区域里已经放下的浮动图片：旁边的段落按它们定左右缩进（layoutLines）
  const beside: ImageBox[] = [];
  const flush = () => {
    if (!pending.length) return;
    const out = layoutLines(pending, r, cursor, ctx, floats, ctx.boxes, beside);
    blocks.push(...out.paras);
    cursor = out.cursor;
    pending = [];
  };
  for (const it of items) {
    if (it.kind === "line") {
      if (waiting.length) { floats.set(it.line, waiting); beside.push(...waiting); waiting = []; }
      pending.push(it.line);
    } else if (it.kind === "float") waiting.push(it.img);
    else if (it.kind === "image") {
      flush();
      const p = imagePara(it.imgs, r, cursor);
      blocks.push(p);
      cursor = Math.max(cursor, Math.min(...it.imgs.map((i) => i.y0))) + p.lineHeight;
    } else if (it.kind === "break") flush();
    else if (it.kind === "table") {
      flush();
      const t = it.t;
      // 旁边并排有文字（如"照片框 + 作者简介"）：表格改为浮动定位，不占文字流，旁边的文字保持原位
      const beside = items.some((o) => o.kind === "line" && o.line.bottom > t.y0 + 2 && o.line.top < t.y1 - 2 && (o.line.x0 >= t.x1 - 1 || o.line.x1 <= t.x0 + 1));
      if (beside) {
        const tb = buildTable(t, fills, r.x0, ctx);
        tb.float = { x: t.x0, y: t.y0 };
        blocks.push(tb);
        continue;
      }
      const gap = it.t.y0 - cursor;
      if (gap > 1) { blocks.push(spacer(gap)); cursor += gap; }
      blocks.push(buildTable(it.t, fills, r.x0, ctx));
      cursor = it.t.y1;
    } else {
      flush();
      const p = tinyPara({ borderBottom: { width: it.h.w, color: it.h.color } });
      const gap = Math.max(0, it.h.y - cursor - 1);
      p.indLeft = Math.max(0, it.h.x0 - r.x0);
      p.indRight = Math.max(0, r.x1 - it.h.x1);
      // 相邻两段的下边框、缩进都相同时，Word / LibreOffice 把它们并成一组、只在组末画一条线（表单里连着的三条填写线只剩一条）：
      // 中间隔一个没有边框的空段，空段的高度就是原来的段前距
      const prev = blocks[blocks.length - 1];
      const sep = prev?.kind === "p" && !!prev.borderBottom && Math.abs(prev.indLeft - p.indLeft) < 0.05 && Math.abs(prev.indRight - p.indRight) < 0.05;
      if (sep) blocks.push(spacer(gap));
      else p.spaceBefore = gap;
      blocks.push(p);
      // 同一高度并排的几条线（左右两条签字线、无框表格每列一条）各占一个极小段落：位置按它们实际占的高度累计，
      // 否则每多一条线下面的内容就往下错 1pt，一页下来累积十几磅，单独成页的签字页被挤出一行到下一页
      cursor += (sep ? Math.max(1, gap) : gap) + TINY;
    }
  }
  flush();
  // 后面没有文字可挂的浮动图片：改为独占一段
  for (const img of waiting) {
    const p = imagePara([img], r, cursor);
    blocks.push(p);
    cursor = Math.max(cursor, img.y0) + p.lineHeight;
  }
  return { blocks, cursor };
}

const HEADING_NUM = /^(第[一二三四五六七八九十百\d]+[章节部分篇]|[一二三四五六七八九十]+[、.．]|（[一二三四五六七八九十]+）|\d+(\.\d+){0,3}[.)]?\s|[IVX]+\.\s|[A-Z]\.\s|APPENDIX|ACKNOWLEDG|REFERENCES)/;

function isHeadingCandidate(p: Para, bodySize: number, bodyFont: string): boolean {
  const text = p.runs.map((r) => r.text).join("").trim();
  if (!text || text.length > 100 || p.runs.some((r) => r.br)) return false;
  if (/[。；;，,]$/.test(text)) return false;
  const runs = p.runs.filter((r) => r.text.trim());
  const bold = runs.every((r) => r.bold);
  const distinct = bold || runs.some((r) => r.font !== bodyFont || r.color !== "000000");
  if (p.size >= bodySize * 1.2 && (bold || p.size >= bodySize * 1.45)) return true;
  if (p.size >= bodySize * 1.1 && distinct) return true;
  return HEADING_NUM.test(text) && distinct && text.length <= 60 && p.size >= bodySize * 0.8;
}

function collectParas(blocks: Block[]): Para[] {
  const out: Para[] = [];
  for (const b of blocks) {
    if (b.kind === "p") { out.push(b); for (const t of b.textBoxes ?? []) out.push(t.para); for (const t of b.diagram?.boxes ?? []) out.push(...t.paras); }
    else for (const r of b.rows) for (const c of r.cells) out.push(...c.blocks);
  }
  return out;
}

/**
 * 没有文字层的文字页上的一块文字（ScanTextBlock）：按原位置定位的文本框，框里一段，段里先放这块的原图（pdf2word-text 页.块，
 * 带上估计的字体、字号）。调用方把它识别成文字、换成文字 run 时沿用这些格式；段落的行距是原文的行距（图在时按"最小值"，
 * 不裁图），两端对齐与否按原文。框按框宽折行、随文字长高，译文比原文长时不会被裁掉
 */
function scanBlockBox(b: ScanTextBlock, page: number, no: number): NonNullable<Para["textBoxes"]>[number] {
  const img: ImageBox = { x0: b.x0, y0: b.y0, x1: b.x1, y1: b.y1, png: b.png, pxW: b.pxW, pxH: b.pxH, role: "text", pageNo: page, blockNo: no };
  // 粗体记在图的 run 上（换成文字时沿用）；下划线只记在 descr 里：图的 run 带下划线，Word 会在图下面画一道线
  const run: Run = { text: "\uFFFC", font: "Times New Roman", size: b.size, bold: !!b.bold, italic: false, color: "000000", img };
  // 单行块：行距不超过块本身的高度。行比图高时图落在基线上、整块往下沉（页眉、表格里的数值下沉 2.5–6 pt）；
  // 多行块的图比行距高得多，行高就是图高，不受影响
  const lineHeight = b.lines > 1 ? b.pitch : Math.min(b.pitch, b.y1 - b.y0);
  const para: Para = { kind: "p", runs: [run], align: b.align, indLeft: 0, indRight: 0, firstLine: 0, spaceBefore: 0, lineHeight, tabs: [], size: b.size };
  // 调用方回填译文、接续跨栏的段落时要用的版面信息（见 cli/pdf2word.ts 的契约）
  const descr = JSON.stringify({ col: b.col, band: b.band, ...(b.furniture ? { furniture: true } : {}), lines: b.lines, size: b.size, pitch: Math.round(b.pitch * 100) / 100, align: b.align,
    ...(b.bold ? { bold: true } : {}), ...(b.underline ? { underline: b.underline } : {}), ...(b.touched ? { touched: b.touched } : {}) });
  // 表格的格里的块（1.4.5）：框放宽到格（b.frame），原图仍是原来的大小，按段落的对齐落在原来的位置
  const fx0 = b.frame ? b.frame.x0 : b.x0, fx1 = b.frame ? b.frame.x1 : b.x1;
  return { x: fx0, y: b.y0, w: fx1 - fx0, h: b.y1 - b.y0, para, wrap: true, name: `pdf2word-block ${page}.${no}`, descr };
}

/**
 * 扫描页上另外加的文字层（页码、页眉，scan.separateText）：同一基线的文字片段并成一行，每行一个原位文本框，框里是文字本身
 * （不是图），翻译时与扫描块一样原位替换。名字 pdf2word-native N.K，调用方不必识别
 */
function nativeTextBoxes(pg: PageModel): NonNullable<Para["textBoxes"]> {
  const real = pg.spans.filter((sp) => sp.text.trim() && !sp.img).sort((a, b) => a.baseline - b.baseline || a.x0 - b.x0);
  const lines: Span[][] = [];
  for (const sp of real) {
    const last = lines[lines.length - 1];
    if (last && Math.abs(last[0].baseline - sp.baseline) <= 0.3 * sp.size) last.push(sp);
    else lines.push([sp]);
  }
  return lines.map((line, k) => {
    const x0 = Math.min(...line.map((sp) => sp.x0)), x1 = Math.max(...line.map((sp) => sp.x1));
    const y0 = Math.min(...line.map((sp) => sp.top)), y1 = Math.max(...line.map((sp) => sp.bottom));
    const size = line[0].size;
    const runs: Run[] = line.map((sp, i) => ({ text: (i ? " " : "") + sp.text.trim(), font: sp.font, size: sp.size, bold: sp.bold, italic: sp.italic, color: sp.color }));
    const para: Para = { kind: "p", runs, align: "left", indLeft: 0, indRight: 0, firstLine: 0, spaceBefore: 0, lineHeight: Math.max(y1 - y0, 1.15 * size), tabs: [], size };
    // 框比字略宽：Word 量出的字宽与 PDF 的稍有出入，框紧了会折行
    return { x: x0, y: y0, w: x1 - x0 + 0.6 * size, h: y1 - y0, para, wrap: true, name: `pdf2word-native ${pg.index + 1}.${k + 1}` };
  });
}

const TINY = 1;
function tinyPara(extra: Partial<Para>): Para {
  return { kind: "p", runs: [], align: "left", indLeft: 0, indRight: 0, firstLine: 0, spaceBefore: 0, lineHeight: TINY, tabs: [], tiny: true, size: 1, ...extra };
}
function spacer(height: number): Para {
  return tinyPara({ lineHeight: Math.max(1, height) });
}
