/**
 * 旧版 PowerPoint（.ppt，PowerPoint 97-2003 二进制格式）→ .docx。
 *
 * 两个引擎：
 *   libreoffice  服务器上装了 LibreOffice 时优先：先另存为 .pptx，再按 .pptx 转换（图片、表格、文字格式都保留）。
 *   builtin      内置的纯 Node 解析器（[MS-PPT]）：按幻灯片顺序取出标题、正文、文本框和演讲者备注的文字，不含图片。
 * 默认 auto：有 LibreOffice 用它，没有或失败时用内置引擎。也可用环境变量 PPT_ENGINE=builtin|libreoffice 固定。
 *
 * 内置引擎的读取路径：Current User 流 → 最新的 UserEditAtom → 持久化目录（persistId → 偏移，沿 offsetLastEdit 合并历次保存）
 * → DocumentContainer 里的 SlideListWithText（幻灯片顺序与大纲文字）→ 各 SlideContainer / NotesContainer 的绘图里的文本框。
 */

import { CompoundFile, DocFileError } from "../docConvert/cfb.js";
import { DocError } from "../../documents/types.js";
import { buildDocx, A4_LANDSCAPE, type Block } from "./docxWriter.js";
import { pptxToDocx } from "./pptx.js";
import type { UploadConversion } from "./index.js";

const RT = {
  Document: 0x03e8,
  Slide: 0x03ee,
  SlideAtom: 0x03ef,
  Notes: 0x03f0,
  SlidePersistAtom: 0x03f3,
  SlideListWithText: 0x0ff0,
  TextHeaderAtom: 0x0f9f,
  TextCharsAtom: 0x0fa0,
  TextBytesAtom: 0x0fa8,
  OutlineTextRefAtom: 0x0f9e,
  UserEditAtom: 0x0ff5,
  PersistDirectoryAtom: 0x1772,
  ClientTextbox: 0xf00d,
  SpContainer: 0xf004,
  PlaceholderAtom: 0x0bc3,
  SlideShowSlideInfoAtom: 0x03f9,
} as const;

/** PlaceholderAtom.placementId → TextHeaderAtom.textType（LibreOffice 写的 .ppt 把正文标成"其他"，靠占位符类型认出标题、正文） */
const PLACEHOLDER_TEXT_TYPE: Record<number, number> = { 0x0d: 0, 0x0f: 6, 0x11: 0, 0x0e: 1, 0x12: 1, 0x13: 1, 0x10: 5 };

/** TextHeaderAtom.textType */
const TITLE_TYPES = new Set([0, 6]);
const BODY_TYPES = new Set([1, 7, 8]);
const NOTES_TYPE = 2;

interface Rec { type: number; instance: number; container: boolean; start: number; body: number; end: number }

function header(s: Buffer, at: number, limit: number): Rec | null {
  if (at + 8 > limit) return null;
  const vi = s.readUInt16LE(at);
  const len = s.readUInt32LE(at + 4);
  const end = at + 8 + len;
  if (end > limit) return null;
  return { type: s.readUInt16LE(at + 2), instance: vi >> 4, container: (vi & 0xf) === 0xf, start: at, body: at + 8, end };
}

function children(s: Buffer, r: Rec): Rec[] {
  const out: Rec[] = [];
  let p = r.body;
  while (p < r.end) {
    const h = header(s, p, r.end);
    if (!h) break;
    out.push(h);
    p = h.end;
  }
  return out;
}

interface TextItem { type: number; text: string }

function decodeText(s: Buffer, r: Rec): string {
  const raw = r.type === RT.TextCharsAtom ? s.subarray(r.body, r.end - ((r.end - r.body) % 2)).toString("utf16le") : s.subarray(r.body, r.end).toString("latin1");
  return raw.replace(/\x0b/g, "\n").replace(/[\x00-\x08\x0e-\x1f]/g, "");
}

/** 一个容器里的所有文字：文本框（ClientTextbox）里的文字或大纲引用，按出现顺序 */
function collectTexts(s: Buffer, root: Rec, outline: TextItem[], used: Set<number>): TextItem[] {
  const out: TextItem[] = [];
  const walk = (r: Rec, depth: number, ph: number | undefined) => {
    if (depth > 64) return;
    let type = 4;
    const typed = () => (type === 4 && ph !== undefined ? ph : type);
    for (const c of children(s, r)) {
      if (c.type === RT.TextHeaderAtom && c.end - c.body >= 4) type = s.readUInt32LE(c.body);
      else if (c.type === RT.TextCharsAtom || c.type === RT.TextBytesAtom) out.push({ type: typed(), text: decodeText(s, c) });
      else if (c.type === RT.OutlineTextRefAtom && c.end - c.body >= 4) {
        const i = s.readInt32LE(c.body);
        if (outline[i]) { out.push(outline[i]); used.add(i); }
      } else if (c.type === RT.SpContainer) walk(c, depth + 1, placeholderType(s, c));
      else if (c.container) walk(c, depth + 1, ph);
    }
  };
  walk(root, 0, undefined);
  return out;
}

/** 形状（OfficeArtSpContainer）的占位符类型，换算成 textType；不是占位符时 undefined */
function placeholderType(s: Buffer, sp: Rec): number | undefined {
  let found: number | undefined;
  const walk = (r: Rec, depth: number) => {
    for (const c of children(s, r)) {
      if (found !== undefined || depth > 8) return;
      if (c.type === RT.PlaceholderAtom && c.end - c.body >= 5) found = PLACEHOLDER_TEXT_TYPE[s[c.body + 4]] ?? -1;
      else if (c.container && c.type !== RT.SpContainer) walk(c, depth + 1);
    }
  };
  walk(sp, 0);
  return found === undefined || found < 0 ? undefined : found;
}

/** 幻灯片是否隐藏（SlideShowSlideInfoAtom.fHidden） */
function isHiddenSlide(s: Buffer, slide: Rec): boolean {
  const a = children(s, slide).find((c) => c.type === RT.SlideShowSlideInfoAtom);
  return !!a && a.end - a.body >= 12 && (s.readUInt16LE(a.body + 10) & 0x4) !== 0;
}

/** 持久化目录：persistId → 流内偏移（新的保存覆盖旧的） */
function persistDirectory(s: Buffer, cur: Buffer): { dir: Map<number, number>; docRef: number } {
  if (cur.length < 20) throw new Error("Current User 流太短");
  let edit = cur.readUInt32LE(16);
  const dir = new Map<number, number>();
  let docRef = 0;
  const seen = new Set<number>();
  while (!seen.has(edit) && seen.size < 1000) {
    seen.add(edit);
    const h = header(s, edit, s.length);
    if (!h || h.type !== RT.UserEditAtom || h.end - h.body < 20) throw new Error("UserEditAtom 损坏");
    if (!docRef) docRef = s.readUInt32LE(h.body + 16);
    const lastEdit = s.readUInt32LE(h.body + 8);
    const pd = header(s, s.readUInt32LE(h.body + 12), s.length);
    if (!pd || pd.type !== RT.PersistDirectoryAtom) throw new Error("PersistDirectoryAtom 损坏");
    let p = pd.body;
    while (p + 4 <= pd.end) {
      const v = s.readUInt32LE(p);
      const id = v & 0xfffff, n = v >>> 20;
      p += 4;
      for (let k = 0; k < n && p + 4 <= pd.end; k++, p += 4) if (!dir.has(id + k)) dir.set(id + k, s.readUInt32LE(p));
    }
    if (!lastEdit) break;
    edit = lastEdit;
  }
  return { dir, docRef };
}

interface SlideEntry { persistId: number; slideId: number; outline: TextItem[] }

function slideLists(s: Buffer, doc: Rec): Map<number, SlideEntry[]> {
  const lists = new Map<number, SlideEntry[]>();
  for (const c of children(s, doc)) {
    if (c.type !== RT.SlideListWithText) continue;
    const entries: SlideEntry[] = [];
    let type = 4;
    for (const a of children(s, c)) {
      if (a.type === RT.SlidePersistAtom && a.end - a.body >= 16) {
        entries.push({ persistId: s.readUInt32LE(a.body), slideId: s.readUInt32LE(a.body + 12), outline: [] });
      } else if (a.type === RT.TextHeaderAtom && a.end - a.body >= 4) type = s.readUInt32LE(a.body);
      else if ((a.type === RT.TextCharsAtom || a.type === RT.TextBytesAtom) && entries.length) entries[entries.length - 1].outline.push({ type, text: decodeText(s, a) });
    }
    lists.set(c.instance, entries);
  }
  return lists;
}

function containerAt(s: Buffer, off: number | undefined, type: number): Rec | null {
  if (off === undefined) return null;
  const h = header(s, off, s.length);
  return h && h.type === type ? h : null;
}

export function pptToDocxBuiltin(buf: Buffer, filename: string): UploadConversion {
  let cf: CompoundFile;
  try {
    cf = new CompoundFile(buf);
  } catch (e) {
    if (buf.subarray(0, 4).toString("latin1") === "PK\x03\x04") return pptxToDocx(buf, filename);
    throw new DocError(`不是 PowerPoint 97-2003 演示文稿（${e instanceof DocFileError ? e.message.replace(/Word 97-2003 文档/g, "Office 97-2003 文件") : "文件可能已损坏"}）。`, "unsupported");
  }
  if (cf.has("EncryptedSummary")) throw new DocError("这个演示文稿受密码保护，无法转换。请在 PowerPoint 中取消密码后再上传。", "unsupported");
  if (!cf.has("PowerPoint Document")) throw new DocError("不是 PowerPoint 97-2003 演示文稿（缺少 PowerPoint Document 流，可能是 Word 或 Excel 文件）。", "unsupported");
  const s = cf.stream("PowerPoint Document");

  let doc: Rec | null = null;
  let dir = new Map<number, number>();
  try {
    const pd = persistDirectory(s, cf.stream("Current User"));
    dir = pd.dir;
    doc = containerAt(s, dir.get(pd.docRef), RT.Document);
  } catch { /* 持久化目录读不了：退回顺序扫描 */ }
  if (!doc) {
    // 顺序扫描最后一个 DocumentContainer（多次保存时最新的在后面）
    let p = 0;
    while (p < s.length) {
      const h = header(s, p, s.length);
      if (!h) break;
      if (h.type === RT.Document) doc = h;
      p = h.end;
    }
  }
  if (!doc) throw new DocError("PowerPoint 文件已损坏：找不到文档结构（DocumentContainer）。", "unsupported");

  const lists = slideLists(s, doc);
  const slides = lists.get(0) ?? [];
  const notesById = new Map((lists.get(2) ?? []).map((n) => [n.slideId, n]));
  if (!slides.length) throw new DocError("这个演示文稿里没有幻灯片。", "unsupported");

  const blocks: Block[] = [];
  let sourceChars = 0, notesCount = 0, readDrawing = 0, hidden = 0;
  slides.forEach((sl, i) => {
    const used = new Set<number>();
    const slide = containerAt(s, dir.get(sl.persistId), RT.Slide);
    let items: TextItem[] = [];
    let notesRef = 0, isHidden = false;
    if (slide) {
      readDrawing++;
      items = collectTexts(s, slide, sl.outline, used);
      const atom = children(s, slide).find((c) => c.type === RT.SlideAtom);
      if (atom && atom.end - atom.body >= 20) notesRef = s.readUInt32LE(atom.body + 16);
      isHidden = isHiddenSlide(s, slide);
      if (isHidden) hidden++;
    }
    // 大纲里有、绘图里没引用到的文字（例如绘图读不了时）补在后面
    sl.outline.forEach((t, k) => { if (!used.has(k)) items.push(t); });
    items = items.filter((t) => t.text.trim());

    const titleIdx = items.findIndex((t) => TITLE_TYPES.has(t.type));
    const title = titleIdx >= 0 ? items.splice(titleIdx, 1)[0].text.replace(/[\r\n]+/g, " ").trim() : "";
    if (title) sourceChars += title.replace(/\s/g, "").length;
    blocks.push({ kind: "heading", level: 1, text: (title || `幻灯片 ${i + 1}`) + (isHidden ? "（隐藏的幻灯片）" : ""), pageBreakBefore: i > 0 });
    for (const t of items) {
      if (t.type === NOTES_TYPE) continue;
      for (const line of t.text.split("\r")) {
        if (!line.trim()) continue;
        sourceChars += line.replace(/\s/g, "").length;
        blocks.push({ kind: "para", runs: [{ text: line }], list: BODY_TYPES.has(t.type) ? "bullet" : undefined, level: 0 });
      }
    }

    // 演讲者备注
    const notes = notesRef ? notesById.get(notesRef) : undefined;
    if (notes) {
      const nUsed = new Set<number>();
      const nc = containerAt(s, dir.get(notes.persistId), RT.Notes);
      let nItems = nc ? collectTexts(s, nc, notes.outline, nUsed) : [];
      notes.outline.forEach((t, k) => { if (!nUsed.has(k)) nItems.push(t); });
      nItems = nItems.filter((t) => t.type === NOTES_TYPE && t.text.trim());
      const lines = nItems.flatMap((t) => t.text.split("\r")).filter((l) => l.trim());
      if (lines.length) {
        notesCount++;
        lines.forEach((l, k) => {
          sourceChars += l.replace(/\s/g, "").length;
          blocks.push({ kind: "para", note: true, runs: k === 0 ? [{ text: "备注：", bold: true }, { text: l }] : [{ text: l }] });
        });
      }
    }
  });

  const built = buildDocx(blocks, { page: A4_LANDSCAPE, title: filename.replace(/\.[^.]+$/, "") });
  const lines = [
    `${slides.length} 张幻灯片 → ${built.paragraphs} 个段落${notesCount ? `、${notesCount} 张幻灯片的演讲者备注` : ""}（内置引擎，只转换文字）。`,
    "每张幻灯片的标题成为“标题 1”并从新的一页开始；图片、表格结构、文字格式、版式不保留。",
    "服务器上安装 LibreOffice 后重新上传，可以连同图片、表格一起转换。",
  ];
  if (hidden) lines.push(`其中 ${hidden} 张是隐藏的幻灯片，标题后标注了“（隐藏的幻灯片）”。`);
  if (readDrawing < slides.length) lines.push(`${slides.length - readDrawing} 张幻灯片只取到了大纲文字（文本框可能缺失）。`);
  return { data: built.data, engine: "builtin", report: lines.join("\n"), coverage: sourceChars ? Math.min(1, built.chars / sourceChars) : 1 };
}

export type PptEngine = "auto" | "builtin" | "libreoffice";

let officeAvailable: Promise<boolean> | undefined;
async function hasOffice(): Promise<boolean> {
  officeAvailable ??= import("../convert.js").then((m) => m.checkExternalTools()).then((t) => !!t.soffice).catch(() => false);
  return officeAvailable;
}

export async function pptToDocx(buf: Buffer, filename: string, opts: { engine?: PptEngine } = {}): Promise<UploadConversion> {
  const engine = opts.engine ?? ((process.env.PPT_ENGINE as PptEngine | undefined) || "auto");
  // 其实是 .pptx（扩展名写成了 .ppt）
  if (buf.subarray(0, 4).toString("latin1") === "PK\x03\x04") {
    const r = pptxToDocx(buf, filename);
    return { ...r, report: `这个文件其实是 .pptx（扩展名写成了 .ppt），已按 .pptx 转换。\n${r.report}` };
  }
  if (engine !== "builtin" && (await hasOffice())) {
    try {
      const { convertViaOffice } = await import("../convert.js");
      const pptx = await convertViaOffice(buf, "ppt", "pptx", "Impress MS PowerPoint 2007 XML");
      const r = pptxToDocx(pptx, filename);
      return { ...r, engine: "libreoffice", report: `已由 LibreOffice 读取 PowerPoint 97-2003 格式。\n${r.report}` };
    } catch (e) {
      if (engine === "libreoffice") throw e;
      const r = pptToDocxBuiltin(buf, filename);
      return { ...r, report: `LibreOffice 转换失败（${(e as Error).message.replace(/[。.]$/, "").slice(0, 80)}），已改用内置引擎。\n${r.report}` };
    }
  }
  if (engine === "libreoffice") throw new DocError("没有检测到 LibreOffice，无法用它转换 .ppt。", "unsupported");
  return pptToDocxBuiltin(buf, filename);
}
