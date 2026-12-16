/**
 * 从简单的块模型生成 .docx（图片、演示文稿上传时转换为 Word 用）。
 *
 * 只用 Word 内置样式（标题 1–3、正文、列表段落、表格网格），不带任何多余格式：转换结果交给 DocxDocument
 * 编辑时，新段落沿用的就是这些干净的样式。
 */

import { createZip } from "../../documents/docx/zip.js";
import { encodeText } from "../../documents/docx/xml.js";
import { abstractNumXml, emu, hex6, imageInfo, pictureXml, runContent, twip, type ImageInfo } from "../../documents/docx/build.js";

export interface Run { text: string; bold?: boolean; italic?: boolean; underline?: boolean; sizePt?: number; color?: string }

export type Block =
  | { kind: "heading"; level: 1 | 2 | 3; text: string; pageBreakBefore?: boolean }
  | { kind: "para"; runs: Run[]; level?: number; list?: "bullet" | "number"; align?: "left" | "center" | "right" | "both"; note?: boolean }
  | { kind: "image"; data: Buffer; info?: ImageInfo; descr?: string; widthPt?: number; heightPt?: number }
  | { kind: "table"; rows: Run[][][] };

export interface PageSetup { widthPt: number; heightPt: number; marginPt: number }

export const A4_PORTRAIT: PageSetup = { widthPt: 595.3, heightPt: 841.9, marginPt: 72 };
export const A4_LANDSCAPE: PageSetup = { widthPt: 841.9, heightPt: 595.3, marginPt: 72 };

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const XML_HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n`;

function runXml(r: Run): string {
  if (!r.text) return "";
  const pr =
    (r.bold ? "<w:b/><w:bCs/>" : "") +
    (r.italic ? "<w:i/><w:iCs/>" : "") +
    (r.color && hex6(r.color, "") ? `<w:color w:val="${hex6(r.color, "000000")}"/>` : "") +
    (r.sizePt ? `<w:sz w:val="${Math.round(r.sizePt * 2)}"/><w:szCs w:val="${Math.round(r.sizePt * 2)}"/>` : "") +
    (r.underline ? `<w:u w:val="single"/>` : "");
  return `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ""}${runContent("w", r.text)}</w:r>`;
}

/** 合并相邻的同格式 run，并去掉空 run */
function mergeRuns(runs: Run[]): Run[] {
  const out: Run[] = [];
  for (const r of runs) {
    if (!r.text) continue;
    const last = out[out.length - 1];
    if (last && !!last.bold === !!r.bold && !!last.italic === !!r.italic && !!last.underline === !!r.underline && last.sizePt === r.sizePt && last.color === r.color) last.text += r.text;
    else out.push({ ...r });
  }
  return out;
}

export function runsText(runs: Run[]): string {
  return runs.map((r) => r.text).join("");
}

export interface BuiltDocx { data: Buffer; paragraphs: number; tables: number; images: number; chars: number }

export function buildDocx(blocks: Block[], opts: { page?: PageSetup; title?: string } = {}): BuiltDocx {
  const page = opts.page ?? A4_PORTRAIT;
  const textW = page.widthPt - 2 * page.marginPt;
  const textH = page.heightPt - 2 * page.marginPt;
  const media: Array<{ rid: string; name: string; data: Buffer; ext: string; mime: string }> = [];
  let docPr = 1, paragraphs = 0, tables = 0, images = 0, chars = 0;
  let usesBullet = false, usesNumber = false;

  const para = (b: Extract<Block, { kind: "para" }>): string => {
    const runs = mergeRuns(b.runs);
    chars += runsText(runs).replace(/\s/g, "").length;
    paragraphs++;
    let ppr = "";
    if (b.list) {
      if (b.list === "bullet") usesBullet = true; else usesNumber = true;
      ppr += `<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="${Math.min(8, Math.max(0, b.level ?? 0))}"/><w:numId w:val="${b.list === "bullet" ? 1 : 2}"/></w:numPr>`;
    } else if (b.level) {
      ppr += `<w:ind w:left="${420 * Math.min(8, b.level)}"/>`;
    }
    if (b.note) ppr += `<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>`;
    if (b.align && b.align !== "left") ppr += `<w:jc w:val="${b.align}"/>`;
    return `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ""}${runs.map(runXml).join("")}</w:p>`;
  };

  const body: string[] = [];
  for (const b of blocks) {
    if (b.kind === "heading") {
      paragraphs++;
      chars += b.text.replace(/\s/g, "").length;
      const ppr = `<w:pStyle w:val="Heading${b.level}"/>${b.pageBreakBefore ? "<w:pageBreakBefore/>" : ""}`;
      body.push(`<w:p><w:pPr>${ppr}</w:pPr>${b.text ? `<w:r>${runContent("w", b.text)}</w:r>` : ""}</w:p>`);
    } else if (b.kind === "para") {
      body.push(para(b));
    } else if (b.kind === "image") {
      const info = b.info ?? imageInfo(b.data);
      if (!info || !info.width || !info.height) continue;
      images++;
      paragraphs++;
      // 原始尺寸：给定的（演示文稿里的显示尺寸）或按 96 dpi；只缩小不放大，完整放进版心
      let w = b.widthPt ?? info.width * 0.75;
      let h = b.heightPt ?? info.height * 0.75;
      const k = Math.min(1, textW / w, (textH - 24) / h);
      w *= k; h *= k;
      const n = media.length + 1;
      const rid = `rIdImg${n}`;
      const name = `image${n}.${info.ext === "jpeg" ? "jpeg" : info.ext}`;
      media.push({ rid, name, data: b.data, ext: info.ext, mime: info.mime });
      const id = docPr++;
      body.push(`<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r>${pictureXml({ w: "w", rId: rid, cx: emu(w), cy: emu(h), id, name: `图片 ${id}`, descr: b.descr })}</w:r></w:p>`);
    } else if (b.kind === "table") {
      const cols = Math.max(1, ...b.rows.map((r) => r.length));
      if (!b.rows.length) continue;
      tables++;
      const colW = Math.floor(twip(textW) / cols);
      const rows = b.rows.map((r) => {
        const cells = Array.from({ length: cols }, (_, i) => r[i] ?? []);
        return `<w:tr>${cells.map((c) => {
          const ps = splitLines(mergeRuns(c));
          return `<w:tc><w:tcPr><w:tcW w:w="${colW}" w:type="dxa"/></w:tcPr>${ps.map((runs) => { chars += runsText(runs).replace(/\s/g, "").length; return `<w:p>${runs.map(runXml).join("")}</w:p>`; }).join("")}</w:tc>`;
        }).join("")}</w:tr>`;
      }).join("");
      body.push(
        `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="${colW * cols}" w:type="dxa"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>` +
        `<w:tblGrid>${Array.from({ length: cols }, () => `<w:gridCol w:w="${colW}"/>`).join("")}</w:tblGrid>${rows}</w:tbl>`,
      );
      // 表格后面紧跟表格时 Word 会把它们合并：隔一个空段
      body.push(`<w:p/>`);
    }
  }
  if (!body.length || body[body.length - 1].startsWith("<w:tbl")) body.push("<w:p/>");

  const landscape = page.widthPt > page.heightPt;
  const sect =
    `<w:sectPr><w:pgSz w:w="${twip(page.widthPt)}" w:h="${twip(page.heightPt)}"${landscape ? ' w:orient="landscape"' : ""}/>` +
    `<w:pgMar w:top="${twip(page.marginPt)}" w:right="${twip(page.marginPt)}" w:bottom="${twip(page.marginPt)}" w:left="${twip(page.marginPt)}" w:header="851" w:footer="992" w:gutter="0"/>` +
    `<w:cols w:space="425"/><w:docGrid w:linePitch="312"/></w:sectPr>`;
  const documentXml = `${XML_HEAD}<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${body.join("")}${sect}</w:body></w:document>`;
  const numbering = usesBullet || usesNumber;

  const exts = new Map(media.map((m) => [m.name.slice(m.name.lastIndexOf(".") + 1), m.mime]));
  const files: Array<{ name: string; data: Buffer }> = [];
  const add = (name: string, s: string) => files.push({ name, data: Buffer.from(s, "utf8") });
  add("[Content_Types].xml",
    `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
    [...exts].map(([e, mime]) => `<Default Extension="${e}" ContentType="${mime}"/>`).join("") +
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
    `<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>` +
    (numbering ? `<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>` : "") +
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` +
    `</Types>`);
  add("_rels/.rels",
    `${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`);
  add("word/document.xml", documentXml);
  add("word/styles.xml", stylesXml());
  add("word/settings.xml",
    `${XML_HEAD}<w:settings xmlns:w="${W_NS}"><w:zoom w:percent="100"/><w:defaultTabStop w:val="420"/><w:characterSpacingControl w:val="compressPunctuation"/>` +
    `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
  if (numbering) {
    add("word/numbering.xml",
      `${XML_HEAD}<w:numbering xmlns:w="${W_NS}">${abstractNumXml("w", 0, "bullet")}${abstractNumXml("w", 1, "number")}` +
      `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>`);
  }
  add("word/_rels/document.xml.rels",
    `${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>` +
    (numbering ? `<Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>` : "") +
    media.map((m) => `<Relationship Id="${m.rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${m.name}"/>`).join("") +
    `</Relationships>`);
  const now = new Date().toISOString().replace(/\.\d+Z$/, "Z");
  add("docProps/core.xml",
    `${XML_HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
    `<dc:title>${encodeText(opts.title ?? "")}</dc:title><dc:creator>文案 Agent</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`);
  for (const m of media) files.push({ name: `word/media/${m.name}`, data: m.data });
  return { data: createZip(files), paragraphs, tables, images, chars };
}

/** 单元格文字里的换行 → 多个段落 */
function splitLines(runs: Run[]): Run[][] {
  const out: Run[][] = [[]];
  for (const r of runs) {
    const parts = r.text.split("\n");
    parts.forEach((p, i) => {
      if (i > 0) out.push([]);
      if (p) out[out.length - 1].push({ ...r, text: p });
    });
  }
  return out;
}

function stylesXml(): string {
  const heading = (n: number, size: number, before: number, after: number) =>
    `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/>` +
    `<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="${before}" w:after="${after}"/><w:outlineLvl w:val="${n - 1}"/></w:pPr>` +
    `<w:rPr><w:b/><w:bCs/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr></w:style>`;
  return (
    `${XML_HEAD}<w:styles xmlns:w="${W_NS}">` +
    `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="宋体" w:hAnsi="Calibri" w:cs="Times New Roman"/><w:kern w:val="2"/><w:sz w:val="21"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>` +
    `<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>` +
    heading(1, 32, 360, 160) + heading(2, 28, 240, 120) + heading(3, 24, 200, 100) +
    `<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:ind w:firstLineChars="0" w:firstLine="0"/></w:pPr></w:style>` +
    `<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>` +
    `<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>` +
    `<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="39"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>` +
    `<w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr></w:style>` +
    `</w:styles>`
  );
}
