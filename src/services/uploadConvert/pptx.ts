/**
 * PowerPoint（.pptx）→ .docx：一张幻灯片一节。
 *
 *   标题占位符        → 标题 1（第一张以外的幻灯片从新的一页开始）
 *   正文 / 文本框     → 段落；正文占位符和带项目符号的段落 → Word 项目符号 / 编号列表，保留缩进级别
 *   加粗、斜体、下划线、颜色 → 保留；字号不保留（幻灯片字号放进 Word 太大）
 *   表格              → Word 表格
 *   图片（PNG / JPEG / GIF / BMP） → 原样嵌入，按幻灯片上的显示尺寸、超出版心时等比缩小
 *   演讲者备注        → 幻灯片末尾的"备注"段落（灰底）
 * 图表、SmartArt、EMF / WMF / SVG 图片、动画不转换，在报告里列出。
 * 同一张幻灯片上的形状按从上到下、从左到右的位置排序（组合内部按组合自身的顺序）。
 */

import path from "node:path/posix";
import { ZipPackage } from "../../documents/docx/zip.js";
import { parseXml, type XElement } from "../../documents/docx/xml.js";
import { imageInfo } from "../../documents/docx/build.js";
import { DocError } from "../../documents/types.js";
import { A4_LANDSCAPE, A4_PORTRAIT, buildDocx, runsText, type Block, type Run } from "./docxWriter.js";
import type { UploadConversion } from "./index.js";

const REL_SLIDE = "/slide";
const REL_NOTES = "/notesSlide";

interface Ctx {
  zip: ZipPackage;
  part: string;
  rels: Map<string, { type: string; target: string }>;
  blocks: Block[];
  stats: { sourceChars: number; images: number; skipped: Map<string, number> };
}

function readRels(zip: ZipPackage, part: string): Map<string, { type: string; target: string }> {
  const relPart = path.join(path.dirname(part), "_rels", path.basename(part) + ".rels");
  const out = new Map<string, { type: string; target: string }>();
  if (!zip.has(relPart)) return out;
  const doc = parseXml(zip.readText(relPart));
  for (const r of doc.root.descendants()) {
    if (r.local !== "Relationship") continue;
    const id = r.getAttr("Id"), target = r.getAttr("Target"), type = r.getAttr("Type") ?? "";
    if (!id || !target || r.getAttr("TargetMode") === "External") continue;
    out.set(id, { type, target: target.startsWith("/") ? target.slice(1) : path.normalize(path.join(path.dirname(part), target)) });
  }
  return out;
}

const kids = (el: XElement | undefined, local: string) => (el ? el.elements().filter((e) => e.local === local) : []);
const kid = (el: XElement | undefined, local: string) => el?.elements().find((e) => e.local === local);

function skip(ctx: Ctx, what: string) {
  ctx.stats.skipped.set(what, (ctx.stats.skipped.get(what) ?? 0) + 1);
}

/** a:p 的文字 run（a:r / a:fld / a:br） */
function paraRuns(p: XElement, ctx: Ctx): Run[] {
  const runs: Run[] = [];
  for (const c of p.elements()) {
    if (c.local === "br") { runs.push({ text: "\n" }); continue; }
    if (c.local !== "r" && c.local !== "fld") continue;
    const text = kids(c, "t").map((t) => t.children.map((x) => (x.type === "text" ? x.text : "")).join("")).join("");
    if (!text) continue;
    ctx.stats.sourceChars += text.replace(/\s/g, "").length;
    const rPr = kid(c, "rPr");
    const color = kid(kid(rPr, "solidFill"), "srgbClr")?.getAttr("val");
    runs.push({
      text,
      bold: rPr?.getAttr("b") === "1" || rPr?.getAttr("b") === "true",
      italic: rPr?.getAttr("i") === "1" || rPr?.getAttr("i") === "true",
      underline: !!rPr?.getAttr("u") && rPr.getAttr("u") !== "none",
      color: color && color.toUpperCase() !== "000000" && color.toUpperCase() !== "FFFFFF" ? color : undefined,
    });
  }
  // 行尾的换行没有意义
  while (runs.length && runs[runs.length - 1].text === "\n") runs.pop();
  return runs;
}

function txBodyBlocks(txBody: XElement | undefined, ctx: Ctx, opts: { body: boolean }): Block[] {
  const out: Block[] = [];
  for (const p of kids(txBody, "p")) {
    const runs = paraRuns(p, ctx);
    if (!runsText(runs).trim()) continue;
    const pPr = kid(p, "pPr");
    const level = Number(pPr?.getAttr("lvl") ?? 0) || 0;
    const noBullet = !!kid(pPr, "buNone");
    const numbered = !!kid(pPr, "buAutoNum");
    const bullet = !!kid(pPr, "buChar") || !!kid(pPr, "buBlip");
    const list = noBullet ? undefined : numbered ? "number" : bullet || opts.body ? "bullet" : undefined;
    const algn = pPr?.getAttr("algn");
    const align = algn === "ctr" ? "center" : algn === "r" ? "right" : algn === "just" ? "both" : undefined;
    out.push({ kind: "para", runs, list, level: list ? level : level || undefined, align: list ? undefined : align });
  }
  return out;
}

function phType(sp: XElement): string | undefined {
  const nv = sp.elements().find((e) => e.local.startsWith("nv"));
  const ph = kid(kid(nv, "nvPr"), "ph");
  if (!ph) return undefined;
  return ph.getAttr("type") ?? "body";
}

function offset(el: XElement): { x: number; y: number } {
  const props = kid(el, "spPr") ?? kid(el, "grpSpPr") ?? el.elements().find((e) => e.local === "xfrm") ?? undefined;
  const xfrm = el.local === "graphicFrame" ? kid(el, "xfrm") : kid(props, "xfrm");
  const off = kid(xfrm, "off");
  return { x: Number(off?.getAttr("x") ?? 0) || 0, y: Number(off?.getAttr("y") ?? 0) || 0 };
}

function extent(el: XElement): { cx: number; cy: number } | undefined {
  const xfrm = kid(kid(el, "spPr"), "xfrm");
  const ext = kid(xfrm, "ext");
  const cx = Number(ext?.getAttr("cx") ?? 0), cy = Number(ext?.getAttr("cy") ?? 0);
  return cx > 0 && cy > 0 ? { cx, cy } : undefined;
}

function shapeBlocks(el: XElement, ctx: Ctx, title: { text: string }): Block[] {
  switch (el.local) {
    case "sp": {
      const ph = phType(el);
      const txBody = kid(el, "txBody");
      if (ph === "title" || ph === "ctrTitle") {
        const text = kids(txBody, "p").map((p) => runsText(paraRuns(p, ctx)).replace(/\n/g, " ").trim()).filter(Boolean).join(" ");
        if (!title.text) { title.text = text; return []; }
        return text ? [{ kind: "para", runs: [{ text, bold: true }] }] : [];
      }
      if (ph === "sldNum" || ph === "dt" || ph === "ftr") return [];
      return txBodyBlocks(txBody, ctx, { body: ph === "body" || ph === "obj" });
    }
    case "pic": {
      const embed = kid(kid(el, "blipFill"), "blip")?.getAttr("r:embed");
      const rel = embed ? ctx.rels.get(embed) : undefined;
      if (!rel || !ctx.zip.has(rel.target)) { skip(ctx, "图片（链接到外部文件）"); return []; }
      const data = ctx.zip.read(rel.target);
      const info = imageInfo(data);
      if (!info) { skip(ctx, `${path.extname(rel.target).slice(1).toUpperCase() || "未知格式"} 图片`); return []; }
      ctx.stats.images++;
      const ext = extent(el);
      const descr = kid(kid(el, "nvPicPr"), "cNvPr")?.getAttr("descr");
      return [{ kind: "image", data, info, descr, widthPt: ext ? ext.cx / 12700 : undefined, heightPt: ext ? ext.cy / 12700 : undefined }];
    }
    case "graphicFrame": {
      const gd = kid(kid(el, "graphic"), "graphicData");
      const tbl = kid(gd, "tbl");
      if (tbl) {
        const rows = kids(tbl, "tr").map((tr) =>
          kids(tr, "tc").filter((tc) => tc.getAttr("hMerge") !== "1" && tc.getAttr("vMerge") !== "1").map((tc) => {
            const runs: Run[] = [];
            for (const p of kids(kid(tc, "txBody"), "p")) {
              const r = paraRuns(p, ctx);
              if (runs.length) runs.push({ text: "\n" });
              runs.push(...r);
            }
            return runs;
          }),
        );
        return [{ kind: "table", rows }];
      }
      const uri = gd?.getAttr("uri") ?? "";
      skip(ctx, uri.includes("chart") ? "图表" : uri.includes("diagram") ? "SmartArt" : uri.includes("ole") ? "嵌入对象" : "其他对象");
      return [];
    }
    case "grpSp":
      return sortShapes(el.elements(), ctx, title);
    case "cxnSp":
      return [];
    case "AlternateContent": {
      const choice = kid(el, "Fallback") ?? kid(el, "Choice");
      return choice ? sortShapes(choice.elements(), ctx, title) : [];
    }
    default:
      return [];
  }
}

function sortShapes(els: XElement[], ctx: Ctx, title: { text: string }): Block[] {
  const shapes = els.filter((e) => ["sp", "pic", "graphicFrame", "grpSp", "cxnSp", "AlternateContent"].includes(e.local));
  // 标题占位符先处理，保证标题取自它而不是其他文本框
  const order = shapes.map((e, i) => ({ e, i, ...offset(e), t: e.local === "sp" && /^(title|ctrTitle)$/.test(phType(e) ?? "") ? 0 : 1 }));
  order.sort((a, b) => a.t - b.t || Math.round(a.y / 91440) - Math.round(b.y / 91440) || a.x - b.x || a.i - b.i);
  return order.flatMap((o) => shapeBlocks(o.e, ctx, title));
}

export function pptxToDocx(buf: Buffer, filename: string): UploadConversion {
  let zip: ZipPackage;
  try {
    zip = new ZipPackage(buf);
  } catch {
    throw new DocError("无法读取这个 .pptx 文件：不是有效的 PowerPoint 文件（可能已损坏，或受密码保护）。", "unsupported");
  }
  if (!zip.has("ppt/presentation.xml")) {
    if (zip.has("word/document.xml")) throw new DocError("这个文件其实是 Word 文档（.docx），请把扩展名改为 .docx 后再上传。", "unsupported");
    throw new DocError("无法读取这个 .pptx 文件：缺少 ppt/presentation.xml（不是 PowerPoint 演示文稿，或已损坏）。", "unsupported");
  }
  const presPart = "ppt/presentation.xml";
  const pres = parseXml(zip.readText(presPart)).root;
  const presRels = readRels(zip, presPart);
  const sldSz = kid(pres, "sldSz");
  const wide = Number(sldSz?.getAttr("cx") ?? 4) >= Number(sldSz?.getAttr("cy") ?? 3);
  const slideParts = kids(kid(pres, "sldIdLst"), "sldId")
    .map((s) => presRels.get(s.getAttr("r:id") ?? ""))
    .filter((r): r is { type: string; target: string } => !!r && r.type.endsWith(REL_SLIDE) && zip.has(r.target))
    .map((r) => r.target);

  const stats = { sourceChars: 0, images: 0, skipped: new Map<string, number>() };
  const blocks: Block[] = [];
  let hidden = 0, notesCount = 0;
  slideParts.forEach((part, i) => {
    const sld = parseXml(zip.readText(part)).root;
    const ctx: Ctx = { zip, part, rels: readRels(zip, part), blocks, stats };
    const title = { text: "" };
    const tree = kid(kid(sld, "cSld"), "spTree");
    const content = sortShapes(tree?.elements() ?? [], ctx, title);
    const isHidden = sld.getAttr("show") === "0";
    if (isHidden) hidden++;
    blocks.push({ kind: "heading", level: 1, text: (title.text || `幻灯片 ${i + 1}`) + (isHidden ? "（隐藏的幻灯片）" : ""), pageBreakBefore: i > 0 });
    blocks.push(...content);
    // 演讲者备注
    const notesRel = [...ctx.rels.values()].find((r) => r.type.endsWith(REL_NOTES) && zip.has(r.target));
    if (notesRel) {
      const notes = parseXml(zip.readText(notesRel.target)).root;
      const nctx: Ctx = { ...ctx, part: notesRel.target, rels: readRels(zip, notesRel.target) };
      const paras: Run[][] = [];
      for (const sp of kid(kid(notes, "cSld"), "spTree")?.descendants() ?? []) {
        if (sp.local !== "sp" || phType(sp) !== "body") continue;
        for (const p of kids(kid(sp, "txBody"), "p")) {
          const r = paraRuns(p, nctx);
          if (runsText(r).trim()) paras.push(r);
        }
      }
      if (paras.length) {
        notesCount++;
        blocks.push({ kind: "para", note: true, runs: [{ text: "备注：", bold: true }, ...paras[0]] });
        for (const r of paras.slice(1)) blocks.push({ kind: "para", note: true, runs: r });
      }
    }
  });
  if (!slideParts.length) throw new DocError("这个演示文稿里没有幻灯片。", "unsupported");

  const built = buildDocx(blocks, { page: wide ? A4_LANDSCAPE : A4_PORTRAIT, title: filename.replace(/\.[^.]+$/, "") });
  // 写进 Word 的字符数里包含自动生成的"幻灯片 N""备注："等，核对时只按原文字符计（封顶 100%）
  const coverage = stats.sourceChars ? Math.min(1, built.chars / stats.sourceChars) : 1;
  const lines = [
    `${slideParts.length} 张幻灯片 → ${built.paragraphs} 个段落${built.tables ? `、${built.tables} 个表格` : ""}${stats.images ? `、${stats.images} 张图片` : ""}${notesCount ? `、${notesCount} 张幻灯片的演讲者备注` : ""}。`,
    "每张幻灯片的标题成为“标题 1”并从新的一页开始，正文的项目符号与缩进级别保留；幻灯片的版式、背景、动画不保留。",
  ];
  if (hidden) lines.push(`其中 ${hidden} 张是隐藏的幻灯片，标题后标注了“（隐藏的幻灯片）”。`);
  if (stats.skipped.size) lines.push(`未转换：${[...stats.skipped].map(([k, n]) => `${k} ${n} 个`).join("、")}。`);
  return { data: built.data, engine: "builtin", report: lines.join("\n"), coverage };
}
