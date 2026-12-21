/**
 * 自动化测试（npm test）
 *
 *  1. 引擎保真：字节级往返、最小修改、格式继承、修订/批注、引用过期检测（docx / markdown / html）
 *  2. 代理主循环：用"脚本化的模拟模型"跑完整的 QueryEngine——并行只读工具、权限确认（允许 / 记住 / 拒绝）、
 *     plan 模式拦截、先读后改、并行子代理、保真守卫、消息配对修复、压缩。
 *
 * 不调用真实的 DeepSeek API，不需要 API Key。设置 DOC_AGENT_TEST_DOCX=某个.docx 可额外对真实文档做往返与编辑测试。
 */

import fs from "node:fs/promises";
import os from "node:os";
import * as zlibSync from "node:zlib";
import path from "node:path";
import { fileURLToPath } from "node:url";

// 数据目录、用户目录必须在导入任何模块之前指向临时目录（PATHS 在模块加载时确定）
const tmp = await fs.mkdtemp(path.join(os.tmpdir(), "doc-agent-test-"));
process.env.DOC_AGENT_DATA_DIR = path.join(tmp, "data");
process.env.DOC_AGENT_USER_DIR = path.join(tmp, "user");

const here = path.dirname(fileURLToPath(import.meta.url));
const fixture = (n: string) => fs.readFile(path.join(here, "fixtures", n));

const { DocxDocument } = await import("../src/documents/docx/DocxDocument.js");
const { MarkdownDocument } = await import("../src/documents/markdown/MarkdownDocument.js");
const { HtmlDocument } = await import("../src/documents/html/HtmlDocument.js");
const { ZipPackage } = await import("../src/documents/docx/zip.js");
const { computeHunks } = await import("../src/documents/textMatch.js");
const { Session } = await import("../src/session/Session.js");
const { QueryEngine } = await import("../src/QueryEngine.js");
const { bootstrap } = await import("../src/bootstrap.js");
const { normalizeMessagesForAPI } = await import("../src/services/api/normalize.js");
const { microCompact } = await import("../src/services/compact.js");
const { processUserInput } = await import("../src/commands.js");
type ApiMessage = import("../src/services/api/deepseek.js").ApiMessage;
type ModelClient = import("../src/services/api/deepseek.js").ModelClient;
type CompletionResult = import("../src/services/api/deepseek.js").CompletionResult;
type EngineEvent = import("../src/bridge/protocol.js").EngineEvent;
type PermissionRequest = import("../src/bridge/protocol.js").PermissionRequest;
type PermissionResponse = import("../src/bridge/protocol.js").PermissionResponse;

// ---------------------------------------------------------------------------
// 迷你测试框架
// ---------------------------------------------------------------------------

const results: Array<{ name: string; ok: boolean; err?: string }> = [];
async function test(name: string, fn: () => unknown | Promise<unknown>) {
  try {
    await fn();
    results.push({ name, ok: true });
    console.log(`  \x1b[32m✓\x1b[0m ${name}`);
  } catch (e: any) {
    results.push({ name, ok: false, err: e?.stack ?? String(e) });
    console.log(`  \x1b[31m✗ ${name}\x1b[0m\n    ${String(e?.message ?? e).split("\n").join("\n    ")}`);
  }
}
function assert(cond: unknown, msg: string): asserts cond {
  if (!cond) throw new Error(msg);
}
function eq<T>(a: T, b: T, msg: string) {
  if (a !== b) throw new Error(`${msg}\n      期望：${JSON.stringify(b)}\n      实际：${JSON.stringify(a)}`);
}
const count = (s: string, sub: string | RegExp) => (typeof sub === "string" ? s.split(sub).length - 1 : (s.match(new RegExp(sub, "g")) ?? []).length);
const docText = (buf: Buffer) => new DocxDocument(buf).listBlocks().map((b) => b.text).join("\n");
const docXml = (buf: Buffer) => new ZipPackage(buf).readText("word/document.xml");
/** 灰度、无隔行的 PNG（引擎的 encodePng / encodePngBits 写的：8 位或 1 位，每行滤波方式 0）解成每像素一个字节 */
const decodeGrayPng = (png: Buffer) => {
  const { inflateSync } = zlibSync;
  const w = png.readUInt32BE(16), h = png.readUInt32BE(20), depth = png[24];
  assert((depth === 8 || depth === 1) && png[25] === 0, "只解 8 位、1 位灰度 PNG");
  const parts: Buffer[] = [];
  for (let at = 8; at < png.length;) {
    const len = png.readUInt32BE(at), type = png.toString("ascii", at + 4, at + 8);
    if (type === "IDAT") parts.push(png.subarray(at + 8, at + 8 + len));
    at += 12 + len;
  }
  const raw = inflateSync(Buffer.concat(parts));
  const stride = depth === 8 ? w : Math.ceil(w / 8);
  const data = new Uint8Array(w * h);
  for (let y = 0; y < h; y++) {
    const at = y * (stride + 1);
    assert(raw[at] === 0, "只解滤波方式 0 的行");
    if (depth === 8) data.set(raw.subarray(at + 1, at + 1 + w), y * w);
    else for (let x = 0; x < w; x++) data[y * w + x] = raw[at + 1 + (x >> 3)] & (0x80 >> (x & 7)) ? 255 : 0;
  }
  return { w, h, data };
};
const O = (track = false) => ({ track, author: "测试 作者", date: "2026-09-29T00:00:00Z" });

// ---------------------------------------------------------------------------
console.log("\n文本差分");
// ---------------------------------------------------------------------------

await test("最小差分只覆盖真正变化的字符", () => {
  const hunks = computeHunks("First A. Author1, Fellow", "Zhang San1, Fellow");
  assert(hunks.length >= 1, "应产生差分");
  const old = "First A. Author1, Fellow";
  for (const h of hunks) assert(!old.slice(h.start, h.end).includes("1,"), `上标数字不应落入修改区：${JSON.stringify(h)}`);
});

await test("差分位置按旧文本计算（中英混排）", () => {
  const a = "Another paragraph with a link and much more.";
  const b = "Another paragraph with a link and so much more.";
  const hunks = computeHunks(a, b);
  let out = a;
  for (const h of [...hunks].sort((x, y) => y.start - x.start)) out = out.slice(0, h.start) + h.text + out.slice(h.end);
  eq(out, b, "应用差分后应得到新文本");
});

// ---------------------------------------------------------------------------
console.log("\nWord（.docx）");
// ---------------------------------------------------------------------------

const sampleDocx = await fixture("sample.docx");

await test("未修改时字节级完全一致", () => {
  const d = new DocxDocument(sampleDocx);
  assert(Buffer.compare(d.serialize(), sampleDocx) === 0, "序列化结果与原文件不是字节一致");
});

await test("替换文字：只改动一个段落，其余部件字节一致，加粗 run 保留", () => {
  const d = new DocxDocument(sampleDocx);
  const r = d.replaceText({ oldText: "智能代理", newText: "文档代理" }, O());
  eq(r.changedRefs.length, 1, "应只修改一个段落");
  const rep = d.fidelity(sampleDocx);
  assert(rep.ok, `保真检查失败：${rep.problems.join("；")}`);
  eq(rep.modifiedParts.length, 1, "应只有 document.xml 被修改");
  eq(rep.modifiedParts[0].changedBlocks.length, 1, "document.xml 中应只有一个段落变化");
  const xml = docXml(d.serialize());
  // 最小差分只改"智能"→"文档"，"代理"所在的 run 原样保留
  assert(xml.includes("<w:t>文档</w:t>") && !xml.includes("智能"), "文字未替换");
  const block = d.listBlocks().find((b) => b.text.includes("文档代理"))!;
  assert(d.describeFormat(block.ref).includes("加粗"), "同段落中的加粗 run 应保持加粗");
});

await test("直引号可以匹配文档中的弯引号", () => {
  const d = new DocxDocument(sampleDocx);
  d.replaceText({ oldText: "It's a well-known pangram.", newText: "It's a famous pangram." }, O());
  assert(d.listBlocks().some((b) => b.text.includes("famous pangram")), "替换失败");
});

await test("修改相邻文字时上标 run 原样保留", () => {
  const d = new DocxDocument(sampleDocx);
  const before = count(docXml(sampleDocx), 'w:val="superscript"');
  d.replaceText({ oldText: "后面是普通文字", newText: "后面是正文文字" }, O());
  const xml = docXml(d.serialize());
  eq(count(xml, 'w:val="superscript"'), before, "上标数量变化");
  assert(/<w:vertAlign w:val="superscript"\/><\/w:rPr><w:t>2<\/w:t>/.test(xml), "上标 2 丢失");
  assert(/<w:color w:val="C00000"\/>[\s\S]*?<w:t>红色强调文字<\/w:t>/.test(xml), "红色格式丢失");
});

await test("修订模式生成 w:ins / w:del，作者含空格也正确", () => {
  const d = new DocxDocument(sampleDocx);
  d.replaceText({ oldText: "最小化修改", newText: "最小化、可追溯的修改" }, O(true));
  const xml = docXml(d.serialize());
  assert(count(xml, "<w:ins ") >= 1, "缺少 w:ins");
  assert(/w:author="测试 作者"/.test(xml), "作者名错误");
  assert(d.fidelity(sampleDocx).ok, "修订模式下保真检查失败");
});

await test("修订模式下删除文字用 w:delText", () => {
  const d = new DocxDocument(sampleDocx);
  d.replaceText({ oldText: "第一步：读取文档。", newText: "第一步：读取。" }, O(true));
  const xml = docXml(d.serialize());
  assert(/<w:del [^>]*>[\s\S]*?<w:delText[^>]*>文档<\/w:delText>/.test(xml), "删除的文字应在 w:delText 中");
});

await test("文字格式 / 段落格式（修订模式带 rPrChange / pPrChange）", () => {
  const d = new DocxDocument(sampleDocx);
  const ref = d.search("结论段落", {})[0].ref;
  d.formatText({ ref, text: "结论", format: { bold: true, color: "1F4E79" } }, O(true));
  d.setParagraph({ refs: [ref], format: { alignment: "justify", space_after_pt: 6 } }, O(true));
  const xml = docXml(d.serialize());
  assert(xml.includes("w:rPrChange") && xml.includes("w:pPrChange"), "缺少格式修订记录");
  assert(xml.includes('<w:jc w:val="both"/>'), "对齐未生效");
});

await test("插入段落沿用同样式段落格式；插入后旧的序号引用仍指向原段落，段落被删后报过期", () => {
  const d = new DocxDocument(sampleDocx);
  const anchor = d.search("第一步", {})[0].ref;
  const oldRef = d.search("结论段落", {})[0].ref;
  const r = d.insertBlocks({ anchor, position: "after", blocks: [{ text: "第一步半：规划修改。" }, { text: "3. 结果", style: "Heading 1" }] }, O());
  eq(r.changedRefs.length, 2, "应插入两个段落");
  const blocks = d.listBlocks();
  const inserted = blocks.find((b) => b.text === "第一步半：规划修改。")!;
  eq(inserted.style, blocks.find((b) => b.text.startsWith("第一步："))!.style, "新段落应沿用列表样式");
  eq(blocks.find((b) => b.text === "3. 结果")!.kind, "heading", "新标题应识别为标题");
  if (/^P\d+@v\d+$/.test(oldRef)) {
    assert(d.getBlock(oldRef).text.startsWith("结论段落"), "插入后旧引用应仍指向原来的段落");
    d.deleteBlocks({ refs: [d.search("结论段落", {})[0].ref] }, O());
    let code = "";
    try { d.getBlock(oldRef); } catch (e: any) { code = e.code; }
    eq(code, "stale_ref", "段落删除后旧引用应报过期");
  }
});

await test("删除段落 / 表格插行 / 批注", () => {
  const d = new DocxDocument(sampleDocx);
  d.deleteBlocks({ refs: [d.search("The quick brown fox", {})[0].ref] }, O());
  const cell = d.search("速度", {})[0];
  d.insertTableRow({ ref: cell.ref, position: "after", cells: ["a", "加速度", "m/s²"] }, O(true));
  d.addComment({ ref: d.search("深度学习", {})[0].ref, text: "深度学习", comment: "请补充参考文献" }, O());
  const out = d.serialize();
  const pkg = new ZipPackage(out);
  assert(pkg.readText("word/comments.xml").includes("请补充参考文献"), "批注内容缺失");
  assert(pkg.readText("[Content_Types].xml").includes("comments+xml"), "缺少批注的内容类型");
  assert(pkg.readText("word/_rels/document.xml.rels").includes("comments.xml"), "缺少批注关系");
  const xml = docXml(out);
  assert(!xml.includes("The quick brown fox"), "段落未删除");
  assert(xml.includes("加速度"), "表格行未插入");
  const rep = d.fidelity(sampleDocx);
  assert(rep.ok, rep.problems.join("；"));
  // 重新加载能正常解析
  const again = new DocxDocument(out);
  assert(again.listBlocks().some((b) => b.text === "加速度"), "重新加载后找不到新增的行");
});

await test("找不到 / 多处匹配时给出可操作的错误", () => {
  const d = new DocxDocument(sampleDocx);
  let e1: any, e2: any;
  try { d.replaceText({ oldText: "不存在的句子", newText: "x" }, O()); } catch (e) { e1 = e; }
  try { d.replaceText({ oldText: "第", newText: "x" }, O()); } catch (e) { e2 = e; }
  eq(e1?.code, "not_found", "应报 not_found");
  eq(e2?.code, "ambiguous", "应报 ambiguous");
});

if (process.env.DOC_AGENT_TEST_DOCX) {
  await test(`真实文档往返：${path.basename(process.env.DOC_AGENT_TEST_DOCX)}`, async () => {
    const buf = await fs.readFile(process.env.DOC_AGENT_TEST_DOCX!);
    const d = new DocxDocument(buf);
    assert(Buffer.compare(d.serialize(), buf) === 0, "往返不一致");
    const b = d.listBlocks().find((x) => x.text.length > 30 && !x.text.includes("⟨"))!;
    const word = b.text.slice(5, 15);
    d.replaceText({ ref: b.ref, oldText: word, newText: word + "（改）" }, O(true));
    const rep = d.fidelity(buf);
    assert(rep.ok, rep.problems.join("；"));
    console.log(`      ${rep.identicalParts}/${rep.totalParts} 个部件字节一致`);
  });
}

// ---------------------------------------------------------------------------
console.log("\nMarkdown / HTML");
// ---------------------------------------------------------------------------

await test("Markdown：往返一致，修改保留行内标记与 CRLF 换行", async () => {
  const src = (await fixture("sample.md")).toString("utf8").replace(/\r?\n/g, "\r\n");
  const d = new MarkdownDocument(Buffer.from(src));
  eq(d.serialize().toString("utf8"), src, "往返不一致");
  d.replaceText({ oldText: "第一段", newText: "首段" }, O());
  const out = d.serialize().toString("utf8");
  assert(out.includes("**首段**"), "加粗标记丢失");
  assert(out.includes("[链接](https://example.com)"), "链接被破坏");
  eq(count(out, "\r\n"), count(src, "\r\n"), "换行符数量变化");
  assert(!/[^\r]\n/.test(out), "混入了 LF 换行");
});

await test("HTML：实体、属性与未修改部分原样保留", async () => {
  const src = (await fixture("sample.html")).toString("utf8");
  const d = new HtmlDocument(Buffer.from(src));
  eq(d.serialize().toString("utf8"), src, "往返不一致");
  d.replaceText({ oldText: "and much more", newText: "and so much more" }, O());
  d.replaceText({ oldText: "副标题", newText: "小标题" }, O());
  const out = d.serialize().toString("utf8");
  assert(out.includes("and so much more"), `替换结果错误：${out.match(/Another.*<\/p>/)?.[0]}`);
  assert(out.includes("标题 &amp; 小标题"), "实体被破坏");
  assert(out.includes('<p class="note">这是 <b>加粗</b> 的段落，包含&nbsp;实体。</p>'), "未修改段落发生变化");
  assert(out.includes("<style>p.note { color: #555; }</style>"), "样式表发生变化");
});

// ---------------------------------------------------------------------------
console.log("\nPDF → Word");
// ---------------------------------------------------------------------------

const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
const { parseFontName } = await import("../src/services/pdfConvert/extract.js");

await test("字体名解析：子集前缀、粗斜体、替代字体、GBK 编码中文名", () => {
  const a = parseFontName("ABCDEF+TimesNewRomanPS-BoldItalicMT");
  eq(a.family, "Times New Roman", "字体族");
  assert(a.bold && a.italic, "应识别粗斜体");
  eq(parseFontName("BAAAAA+LiberationSerif").family, "Times New Roman", "度量兼容字体应映射回原字体");
  eq(parseFontName("CAAAAA+Carlito-Bold").family, "Calibri", "Carlito → Calibri");
  eq(parseFontName("#CB#CE#CC#E5").family, "宋体", "GBK 编码字体名应解码");
});

await test("Word 字宽：不换行连字符、细空格按同宽字符计，不退回 PDF 字宽", async () => {
  const { measureWord } = await import("../src/services/pdfConvert/fonts.js");
  // HCformer 第 10 页的小标题：U+2011 查不到字宽时整行不做不折行收紧，Word 里折成两行
  const t = "Comparison Between HCformer and U\u2011Shaped Structure";
  eq(measureWord(t, "Arial", true, false, 10), measureWord(t.replace("\u2011", "-"), "Arial", true, false, 10), "U+2011 与连字符同宽");
  eq(measureWord("a\u202fb", "Courier New", false, false, 10), measureWord("a b", "Courier New", false, false, 10), "Courier New 的窄不换行空格按空格计");
  eq(measureWord("ab\u200b", "Times New Roman", false, false, 10), measureWord("ab", "Times New Roman", false, false, 10), "零宽空格不占宽度");
});

for (const [name, expect] of [["form.pdf", { tables: 1, columns: false }], ["columns.pdf", { tables: 0, columns: true }], ["sample.pdf", { tables: 1, columns: false }]] as const) {
  for (const mode of ["exact", "flow"] as const) {
    await test(`${name}（${mode === "exact" ? "保留原排版" : "便于改写"}）：文字 100% 保留，结构还原，可被编辑引擎打开`, async () => {
      const { data, report } = await pdfToDocx(await fixture(name), { mode });
      eq(report.textCoverage, 1, `文字完整性，缺失：${report.missing}`);
      eq(report.tables, expect.tables, "表格数");
      eq(report.columnPages > 0, expect.columns, "分栏检测");
      const d = new DocxDocument(data);
      assert(Buffer.compare(d.serialize(), data) === 0, "生成的 docx 往返不一致");
      const rep = d.fidelity(data);
      assert(rep.ok, rep.problems.join("；"));
      // 能在转换结果上做修订模式的编辑
      const b = d.listBlocks().find((x) => x.text.replace(/\s/g, "").length > 12 && !x.text.includes("⟨"))!;
      const word = b.text.split(/\s+/).find((w) => w.length >= 4)!;
      d.replaceText({ ref: b.ref, oldText: word, newText: word + "X" }, O(true));
      assert(d.fidelity(data).ok, "编辑后结构校验失败");
    });
  }
}

await test("LaTeX 论文：矢量图与行间公式按原样渲染为图片贴回原位，文字计入替代文字；渲染不可用时退回文字重建", async () => {
  const pdf = await fixture("math.pdf");
  const { data, report } = await pdfToDocx(pdf);
  eq(report.figures, 1, "矢量图数量");
  eq(report.equations, 1, "行间公式数量");
  eq(report.textCoverage, 1, `文字完整性，缺失：${report.missing}`);
  const { ZipPackage } = await import("../src/documents/docx/zip.js");
  const zp = new ZipPackage(data);
  const xml = zp.readText("word/document.xml");
  assert(/descr="[^"]*Encoder[^"]*"/.test(xml), "图片替代文字应包含图中文字");
  assert(!/>Encoder</.test(xml), "图中文字不应再以正文形式出现");
  const pngs = zp.names().filter((k) => k.startsWith("word/media/"));
  assert(pngs.length >= 2, "应生成渲染图片");
  assert(new DocxDocument(data).fidelity(data).ok, "结构校验失败");
  // 关闭渲染：按文字重建，文字仍然完整
  process.env.PDF_RASTER = "0";
  try {
    const r2 = await pdfToDocx(pdf);
    eq(r2.report.figures + r2.report.equations, 0, "关闭渲染后不应有渲染区域");
    assert(r2.report.textCoverage > 0.99, `回退后文字完整性 ${r2.report.textCoverage}`);
  } finally {
    delete process.env.PDF_RASTER;
  }
});

await test("公式编号与公式在同一行：渲染为一张图（编号在图内）；不渲染时右端编号用右对齐制表位", async () => {
  {
    const { data } = await pdfToDocx(await fixture("equation-number.pdf"));
    const { ZipPackage: ZP } = await import("../src/documents/docx/zip.js");
    const xml = new ZP(data).readText("word/document.xml");
    assert(/<wp:inline\b(?:(?!<\/wp:inline>).)*descr="[^"]*\(1\)/.test(xml), "公式与编号应渲染为同一张行内图片");
  }
  process.env.PDF_RASTER = "0";
  const { data, report } = await pdfToDocx(await fixture("equation-number.pdf"));
  delete process.env.PDF_RASTER;
  eq(report.textCoverage, 1, `文字完整性，缺失：${report.missing}`);
  const { ZipPackage } = await import("../src/documents/docx/zip.js");
  const xml = new ZipPackage(data).readText("word/document.xml");
  const para = xml.match(/<w:p [^>]*>(?:(?!<\/w:p>).)*mc(?:(?!<\/w:p>).)*<\/w:p>/)?.[0] ?? "";
  assert(para.includes(">(1)<"), "编号 (1) 应与公式在同一段落");
  assert(/<w:tab w:val="right" w:pos="\d+"\/>/.test(para), "编号应使用右对齐制表位");
  assert(!/<w:ind [^>]*w:left="[1-9]/.test(para), "单行公式段落不应使用左缩进（预览器会把制表位算错）");
});

await test("可编辑（流式）转换：不逐页分页、不插分栏符，公式为行内图片，扩写后文档仍合法；版式模式可识别", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const cols = await pdfToDocx(await fixture("columns.pdf"), { mode: "flow" });
  eq(cols.report.textCoverage, 1, `文字完整性，缺失：${cols.report.missing}`);
  const pkg = new ZipPackage(cols.data);
  const xml = pkg.readText("word/document.xml");
  assert(!xml.includes('w:val="PageStart"') && !xml.includes("<w:pageBreakBefore/>"), "流式模式不应逐页强制分页");
  assert(!xml.includes('w:type="column"'), "流式模式不应插入分栏符（文字跨栏连续流动）");
  assert(!/<w:br w:clear="none"\/>/.test(xml), "流式模式段落内不应有排版换行");
  assert(xml.includes("<w:lastRenderedPageBreak/>"), "应记录原 PDF 的分页位置（浏览器预览据此分页）");
  assert(pkg.readText("word/settings.xml").includes("<w:autoHyphenation/>"), "流式模式开启自动断词");
  const d = new DocxDocument(cols.data);
  eq(d.convertedLayout(), "flow", "版式模式");
  // 扩写一段：文档仍可解析，段落数不变
  const p = d.listBlocks().filter((b) => b.text.length > 200)[0];
  d.replaceText({ ref: p.ref, oldText: p.text, newText: p.text + " 扩写的内容。".repeat(30) }, { track: false, author: "t", date: new Date().toISOString() } as any);
  const d2 = new DocxDocument(d.serialize());
  eq(d2.listBlocks().length, d.listBlocks().length, "扩写后段落数");

  // 行间公式：两种模式都是行内图片（随文字流移动，不会与文字重叠）
  for (const mode of ["flow", "exact"] as const) {
    const m = await pdfToDocx(await fixture("math.pdf"), { mode });
    const mx = new ZipPackage(m.data).readText("word/document.xml");
    assert(/<wp:inline\b/.test(mx), `${mode}：公式应为行内图片`);
    assert(!/<wp:anchor\b(?:(?!<\/wp:anchor>).)*descr=/.test(mx), `${mode}：公式/图不应按页面坐标浮动`);
  }
  const ex = await pdfToDocx(await fixture("columns.pdf"), { mode: "exact" });
  eq(new DocxDocument(ex.data).convertedLayout(), "exact", "逐页一致模式可识别");
  assert(new ZipPackage(ex.data).readText("word/document.xml").includes('<w:br w:clear="none"/>'), "逐页一致模式的排版换行带标记");
});

await test("曲线图的网格线不当作表格、组图整体成图、图题末行不被切进分栏（两种模式）", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  for (const mode of ["flow", "exact"] as const) {
    const { data, report } = await pdfToDocx(await fixture("figures.pdf"), { mode });
    eq(report.textCoverage, 1, `${mode} 文字完整性，缺失：${report.missing}`);
    eq(report.tables, 1, `${mode}：只有一个真正的表格（曲线图网格不算表格）`);
    eq(report.figures, 2, `${mode}：七联曲线图合成一幅、2×2 组图合成一幅`);
    const d = new DocxDocument(data);
    const caps = d.listBlocks().filter((b) => /^Figure \d/.test(b.text.trim()));
    eq(caps.length, 2, `${mode}：两个图题`);
    assert(caps.some((b) => b.text.includes("decreases smoothly")), `${mode}：图题末行应与图题在同一段`);
    assert(!d.listBlocks().some((b) => /^(Total loss|Charbonnier|\(a\))$/.test(b.text.trim())), `${mode}：图中文字不应散落为正文`);
  }
});

await test("学术期刊排版：通栏图表单独成节、不跨页、网格对齐、不平衡分栏；可反复运行", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { applyJournalLayout } = await import("../src/services/journalLayout.js");
  const { data } = await pdfToDocx(await fixture("journal.pdf"), { mode: "flow" });
  const r1 = await applyJournalLayout(data, {});
  eq(r1.report.floats.length, 3, "两幅图 + 一张表");
  assert(r1.report.floats.some((f) => f.wide && f.kind === "figure"), "七联曲线图应为通栏");
  assert(r1.report.floats.some((f) => !f.wide && f.kind === "table"), "表格为栏内浮动体");
  assert(r1.report.pitch !== null && r1.report.gridAdjusted > 0, "基线网格");
  const pkg = new ZipPackage(r1.data);
  const xml = pkg.readText("word/document.xml");
  assert(pkg.readText("word/settings.xml").includes("<w:noColumnBalance/>"), "不平衡分栏");
  assert(xml.includes("<w:cantSplit/>") && xml.includes("<w:keepNext/>"), "表格行不跨页、与题注同页");
  // 通栏图在单栏节里：图片段落之后的第一个分节符是单栏
  const figAt = xml.indexOf("<wp:inline");
  const nextSect = xml.slice(figAt).match(/<w:sectPr>.*?<\/w:sectPr>/)?.[0] ?? "";
  assert(!/w:num="2"/.test(nextSect), "通栏图所在的节应为单栏");
  const d1 = new DocxDocument(r1.data);
  const text1 = d1.listBlocks().map((b) => b.text).join("\n").replace(/\s+/g, " ");
  // 再运行一次：还原后重新排，文字不变、书签不重复累积
  const r2 = await applyJournalLayout(r1.data, {});
  eq(r2.report.floats.length, 3, "再次运行仍识别全部图表");
  const d2 = new DocxDocument(r2.data);
  eq(d2.listBlocks().map((b) => b.text).join("\n").replace(/\s+/g, " "), text1, "再次运行文字不变");
  const marks = (new ZipPackage(r2.data).readText("word/document.xml").match(/_JLanchor/g) ?? []).length;
  eq(marks, 3, "引用标记不累积");
  // 工具：会话内运行后文档可继续读取
  process.env.DOC_AGENT_NO_OFFICE = "1";
  const s = await Session.create(data, "论文.docx", { mode: "bypassPermissions", trackChanges: false, author: "测试" });
  const { findTool } = await import("../src/tools.js");
  const tool = findTool("doc_journal_layout")!;
  const res = await tool.call({} as any, { session: s } as any);
  assert(String(res.content).includes("学术期刊排版完成") && (res as any).docChange?.structural, `工具输出异常：${res.content}`);
  assert(s.doc.listBlocks().length > 10, "排版后文档可继续读取");
  delete process.env.DOC_AGENT_NO_OFFICE;
  // 有 LibreOffice 时：按分页结果定位，通栏图在页顶，中间页没有大面积留白
  const { checkExternalTools, toPdfViaOffice } = await import("../src/services/convert.js");
  if ((await checkExternalTools()).soffice) {
    const r3 = await applyJournalLayout(data, { render: (b) => toPdfViaOffice(b, "docx") });
    assert(r3.report.floats.some((f) => f.wide && /页顶部/.test(f.placement)), `通栏图应放到页顶：${JSON.stringify(r3.report.floats)}`);
    eq(r3.report.whitespacePages.join(","), "", "中间页不应有大面积留白");
  }
});

await test("文字被转成矢量轮廓的表格整体渲染为图片（内容不丢失）；重新转换时保留之前的润色修改", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { data, report } = await pdfToDocx(await fixture("outlined-table.pdf"), { mode: "flow" });
  assert(report.figures >= 1, `轮廓文字表格应渲染为图片：${JSON.stringify(report)}`);
  const d = new DocxDocument(data);
  const blocks = d.listBlocks();
  const capIdx = blocks.findIndex((b) => /Table 1/.test(b.text));
  assert(capIdx >= 0 && blocks.slice(capIdx + 1, capIdx + 3).some((b) => b.text.includes("⟨图片⟩")), "表题之后应是表格图片");

  // 重新转换保留修改：会话内转换 → 润色一段 → 从原 PDF 重新转换
  const s = await Session.create(await fixture("columns.pdf"), "论文.pdf", { mode: "bypassPermissions", trackChanges: false, author: "测试" });
  const { convertPdfInPlace } = await import("../src/session/convertPdf.js");
  const r1 = await convertPdfInPlace(s, { mode: "flow" });
  await s.commit(r1.label, []);
  const target = s.doc.listBlocks().find((b) => b.text.length > 120)!;
  const words = target.text.split(" ");
  const oldFrag = words.slice(2, 6).join(" ");
  s.doc.replaceText({ ref: target.ref, oldText: oldFrag, newText: oldFrag + " (polished wording)" }, { track: false, author: "t", date: new Date().toISOString() } as any);
  await s.commit("润色", [target.ref]);
  const r2 = await convertPdfInPlace(s, { mode: "flow" });
  await s.commit(r2.label, []);
  assert(r2.text.includes("段落修改搬到新文档"), `报告应说明搬运了修改：${r2.text}`);
  assert(s.doc.listBlocks().some((b) => b.text.includes("(polished wording)")), "重新转换后应保留润色修改");
});

await test("行尾连字符：排版断词去掉，复合词 / 缩写 / 多段复合词保留", async () => {
  const { collectWords, collectHyphenated, isSoftHyphen, wordCounts } = await import("../src/documents/hyphen.js");
  const text = "The sharpness of edges. A noise-dominated region. attention is gated by a gated unit; attention again. image-to-image";
  const words = collectWords(text), hy = collectHyphenated(text), counts = wordCounts(text);
  const soft = (a: string, b: string) => isSoftHyphen(a, b, words, hy, counts);
  assert(soft("sharp", "ness"), "sharp-ness 是断词");
  assert(soft("convolu", "tional"), "音节断词");
  assert(!soft("noise", "dominated"), "文中出现过带连字符的写法");
  assert(!soft("NDCT", "consistent"), "缩写 + 连字符");
  assert(!soft("attention", "gated"), "两半都是文中的独立单词");
  assert(!soft("image-to", "image"), "多段复合词的中间");
  assert(!soft("CNN", "Transformer"), "大写开头的专有名词复合");
});

await test("逐页一致方式转换的 Word：提示模型先换成可编辑排版；doc_convert_to_word 可从原 PDF 重新转换", async () => {
  const s = await Session.create(await fixture("columns.pdf"), "论文.pdf", { mode: "bypassPermissions", trackChanges: false, author: "测试" });
  const { convertPdfInPlace } = await import("../src/session/convertPdf.js");
  const r = await convertPdfInPlace(s, { mode: "exact" });
  await s.commit(r.label, []);
  const { buildTurnReminder } = await import("../src/context.js");
  assert(buildTurnReminder(s).includes("版式提示") && buildTurnReminder(s).includes("doc_convert_to_word(layout="), "应提示先转换为可编辑排版");
  const { findTool } = await import("../src/tools.js");
  const tool = findTool("doc_convert_to_word")!;
  assert(tool.isEnabled({ session: s } as any), "已转换的 Word 会话中应可重新转换");
  const res = await tool.call({} as any, { session: s } as any);
  assert(String(res.content).includes("100%"), `应报告文字完整性：${res.content}`);
  await s.commit((res as any).docChange.label, []);
  eq(s.doc.convertedLayout?.(), "flow", "默认重新转换为流式排版");
  assert(!buildTurnReminder(s).includes("版式提示"), "流式排版不再提示");
  eq(s.meta.filename, "论文.docx", "文件名");
  await s.rollback(0);
  eq(s.meta.format, "pdf", "仍可回滚到原 PDF");
});

await test("PDF 直接导出为 Word 文件（两种排版方式），导出命令与 Agent 导出工具在 PDF 会话中可用", async () => {
  const { exportDocument } = await import("../src/services/convert.js");
  const pdf = await fixture("form.pdf");
  for (const pdfMode of ["exact", "flow"] as const) {
    const out = await exportDocument(pdf, "pdf", "docx", { pdfMode });
    eq(out.ext, "docx", "扩展名");
    assert(out.note.includes("100%"), `应报告文字完整性：${out.note}`);
    assert(new DocxDocument(out.data).listBlocks().some((b) => b.text.includes("PENGGUNAAN")), "内容缺失");
  }
  const s = await Session.create(pdf, "声明表.pdf", { mode: "default", trackChanges: false, author: "测试" });
  const rt = await bootstrap({ permissionMode: "default" });
  const r = await processUserInput("/export docx", { session: s, runtime: rt, compact: async () => ({ before: 0, after: 0 }) });
  assert(r.kind === "local" && r.output.includes("声明表") && r.output.includes("100%"), `/export 输出异常：${(r as any).output}`);
  const { findTool } = await import("../src/tools.js");
  const tool = findTool("doc_export")!;
  assert(tool.isEnabled({ session: s } as any), "PDF 会话中应可使用导出工具");
  const res = await tool.call({ format: "docx", pdf_layout: "exact" } as any, { session: s } as any);
  const dname = (res.data as any)?.name;
  assert(dname === "声明表.docx", `导出文件名应为 声明表.docx，实际 ${dname}`);
});

await test("PDF 会话转换为新的 Word 会话，原 PDF 会话不变", async () => {
  const { convertPdfSession } = await import("../src/session/convertPdf.js");
  const src = await Session.create(await fixture("form.pdf"), "表单.pdf", { mode: "default", trackChanges: false, author: "测试" });
  const { session, report } = await convertPdfSession(src, { mode: "exact", defaults: { mode: "default", trackChanges: true, author: "测试" } });
  eq(session.meta.format, "docx", "新会话应为 Word");
  eq(session.meta.filename, "表单.docx", "文件名");
  eq(session.meta.origin?.fromSession, src.id, "记录来源会话");
  assert(report.textCoverage === 1, "文字完整");
  eq(src.meta.format, "pdf", "原会话不变");
  const again = await Session.load(session.id);
  assert(again.doc.listBlocks().some((b) => b.text.includes("PENGGUNAAN")), "重新加载后内容完整");
});

await test("只转换部分页：页码范围写法；导出 / 会话内转换只处理这些页，报告与文件名注明页码，重新转换沿用范围；超过单次上限时报告没转换的页", async () => {
  const { parsePageRange, pdfToDocx, describeReport } = await import("../src/services/pdfConvert/index.js");
  eq(parsePageRange("1-20", 611).length, 20, "1-20");
  eq(parsePageRange("第3至5页", 10).join(","), "3,4,5", "中文写法");
  eq(parsePageRange("前2页", 10).join(","), "1,2", "前 N 页");
  eq(parsePageRange("8-, 1，3", 10).join(","), "1,3,8,9,10", "到最后一页、多段、全角逗号");
  eq(parsePageRange("5-30", 10).join(","), "5,6,7,8,9,10", "超出的部分截到最后一页");
  let threw = "";
  try { parsePageRange("700-720", 611); } catch (e: any) { threw = e.message; }
  assert(threw.includes("611"), `超出页码范围应报错并给出总页数：${threw}`);

  const pdf = await fixture("colstart.pdf"); // 3 页
  const whole = await pdfToDocx(pdf, { mode: "exact" });
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode, pages: "2-3" });
    eq(report.pages, 2, `${mode}：转换页数`);
    eq(report.pageRange, "2–3", `${mode}：页码`);
    eq(report.totalPages, 3, `${mode}：原 PDF 总页数`);
    eq(report.textCoverage, 1, `${mode}：这些页文字完整`);
    assert(report.textTotal < whole.report.textTotal, `${mode}：只含第 2–3 页的文字`);
    assert(describeReport(report).includes("第 2–3 页（共 2 页，原 PDF 共 3 页）"), describeReport(report));
    // 逐页保留：第一页（原 PDF 第 2 页）前面不分页，只在原第 3 页前分页
    if (mode === "exact") eq((new ZipPackage(data).readText("word/document.xml").match(/w:val="PageStart"/g) ?? []).length, 1, "逐页保留：只在第二页前分页");
  }
  // 整份超过单次上限：只转换前面的页，报告写明哪些页没有转换
  const cut = await pdfToDocx(pdf, { mode: "exact", maxPages: 2 });
  eq(cut.report.pages, 2, "上限内的页数");
  assert(describeReport(cut.report).includes("共 3 页，超过单次转换上限 2 页：只转换了第 1–2 页，第 3 页没有转换"), describeReport(cut.report));

  // Agent 工具：导出指定页、会话内转换指定页，重新转换沿用范围
  const { findTool } = await import("../src/tools.js");
  const s = await Session.create(pdf, "论文.pdf", { mode: "bypassPermissions", trackChanges: false, author: "测试" });
  const exp = await findTool("doc_export")!.call({ format: "docx", pages: "2-3" } as any, { session: s } as any);
  eq((exp.data as any)?.name, "论文（第2–3页）.docx", "导出文件名注明页码");
  const conv = findTool("doc_convert_to_word")!;
  const r1 = await conv.call({ layout: "flow", pages: "2-3" } as any, { session: s } as any);
  assert(String(r1.content).includes("第 2–3 页"), `报告应注明页码：${r1.content}`);
  await s.commit((r1 as any).docChange.label, []);
  eq(s.meta.filename, "论文（第2–3页）.docx", "会话文件名注明页码");
  eq(s.meta.origin?.pages, "2-3", "记下页码范围");
  const r2 = await conv.call({ layout: "exact" } as any, { session: s } as any);
  assert(String(r2.content).includes("第 2–3 页"), `重新转换应沿用页码范围：${r2.content}`);
});

await test("LaTeX 论文：裁剪图片按 BBox / 裁剪框取可见部分，示意图整体成图，纵轴竖排标题与刻度包进图里，打字机字体的邮箱收紧到原宽度", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pdf = await fixture("texpaper.pdf");
  // 提取：表单 XObject 的 BBox、带多余 moveto 的裁剪路径都要生效
  const [pg] = await extractPdf(pdf);
  const boxes = pg.images.map((im) => [im.x0, im.y0, im.x1, im.y1].map((v) => Math.round(v)));
  assert(boxes.some((b) => b.join() === "312,320,462,520"), `\\includegraphics[clip] 的图只取 BBox 内的 150 × 200：${JSON.stringify(boxes)}`);
  for (const x of [182, 343, 432]) assert(boxes.some((b) => b.join() === `${x},610,${x + 20},630`), `节点旁的小图只取裁剪框内的 20 × 20：${JSON.stringify(boxes)}`);
  assert(boxes.every((b) => b[2] - b[0] <= 201), `没有未裁剪的大图：${JSON.stringify(boxes)}`);
  const EMU = 12700;
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    eq(report.textCoverage, 1, `${mode}：文字完整性`);
    const xml = new ZipPackage(data).readText("word/document.xml");
    const texts = (xml.match(/<w:t[^>]*>[^<]*<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, "")).join("|");
    // 图片尺寸：最宽的是左边 200 pt 的图，裁剪后的图不应比原文大
    const widths = [...xml.matchAll(/<wp:extent cx="(\d+)"/g)].map((m) => Number(m[1]) / EMU);
    assert(widths.every((w) => w <= 400), `${mode}：图片宽度 ${widths.map((w) => w.toFixed(0)).join(",")}`);
    // 示意图整体渲染成一幅图：节点之间的省略号、节点里的字母不再散落成文字
    assert(!texts.includes("· · ·"), `${mode}：示意图的省略号不应成为正文文字`);
    // 曲线图：刻度数字不散落到图外
    assert(!/\|(?:2|4|6|8)\|/.test(texts) && !texts.includes("|200|"), `${mode}：刻度数字应在图里：${texts.slice(-200)}`);
    // 打字机字体：Courier New 收紧到原宽度（-0.75 pt/字），不能被加宽
    const mono = (xml.match(/<w:r>(?:(?!<\/w:r>)[\s\S])*Courier New(?:(?!<\/w:r>)[\s\S])*<\/w:r>/g) ?? []).filter((r) => /<w:t[^>]*>[^<]*[@/][^<]*<\/w:t>/.test(r));
    assert(mono.length >= 4, `${mode}：邮箱与网址应是 Courier New：${mono.length}`);
    for (const r of mono) {
      const sp = Number(r.match(/<w:spacing w:val="(-?\d+)"/)?.[1] ?? 0);
      assert(sp <= -12 && sp >= -18, `${mode}：等宽文字的字符间距应约为 -15（-0.75 pt）：${sp} ${r.replace(/<[^>]+>/g, "")}`);
    }
    if (mode === "exact") {
      // 三个邮箱在同一段、以制表位分隔（不折行）
      const para = (xml.match(/<w:p [^>]*>(?:(?!<\/w:p>)[\s\S])*alicezhang@(?:(?!<\/w:p>)[\s\S])*<\/w:p>/) ?? [""])[0];
      assert(para.includes("boli@") && para.includes("carols@") && !para.includes("<w:br"), "exact：三个邮箱在同一行");
      // 曲线图的图片包含左侧竖排的纵轴标题（x ≈ 148 pt）
      const anchors = [...xml.matchAll(/<wp:anchor[\s\S]*?<\/wp:anchor>/g)].map((m) => m[0]).filter((a) => /descr="[^"]*200[^"]*400/.test(a));
      assert(anchors.length === 1, `exact：曲线图应是一幅图：${anchors.length}`);
      const h = Number(anchors[0].match(/<wp:positionH relativeFrom="page"><wp:posOffset>(-?\d+)</)?.[1] ?? NaN) / EMU;
      assert(h <= 149, `exact：曲线图左边缘应包含纵轴标题：${h.toFixed(1)}`);
    }
  }
});

await test("期刊里蓝色的引用编号：只有编号是蓝色，同一文字项里后面的黑色正文不被染蓝（两种模式）", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("citecolor.pdf");
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    eq(report.textCoverage, 1, `${mode}：文字完整性`);
    const xml = new ZipPackage(data).readText("word/document.xml");
    const runs = (xml.match(/<w:r>[\s\S]*?<\/w:r>/g) ?? []).map((r) => ({ text: (r.match(/<w:t[^>]*>([^<]*)<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, "")).join(""), blue: /<w:color w:val="0000FF"\/>/.test(r) }));
    const blue = runs.filter((r) => r.blue && r.text.trim()).map((r) => r.text.trim());
    assert(blue.length >= 6 && blue.every((t) => /^[[\]\d,\s]+$/.test(t)), `${mode}：蓝色的只应是引用编号：${JSON.stringify(blue)}`);
    for (const t of ["[18]", "[23]", "[29]", "[27], [28]"]) assert(blue.includes(t), `${mode}：${t} 应是蓝色：${JSON.stringify(blue)}`);
    assert(runs.filter((r) => /While the transformer method|In particular, TransUNet and TransFuse/.test(r.text)).every((r) => !r.blue), `${mode}：引用后面的正文不应是蓝色`);
    assert(/<w:t[^>]*>\[23\]<\/w:t><\/w:r><w:r>(?:(?!<\/w:r>)[\s\S])*<w:t[^>]*>\. While/.test(xml), `${mode}：[23] 与后面的正文紧挨着，中间不多出空格`);
  }
});

// ---------------------------------------------------------------------------
console.log("\n代理主循环（模拟模型）");
// ---------------------------------------------------------------------------

type Step = (req: { system: string; messages: ApiMessage[]; tools: Array<{ function: { name: string } }> }) => Partial<CompletionResult>;
let callSeq = 0;
const tc = (name: string, args: unknown) => ({ id: `call_${++callSeq}`, type: "function" as const, function: { name, arguments: JSON.stringify(args) } });

/** 脚本化模型：主代理按脚本逐步回答；子代理（工具列表里没有 agent）统一返回一段审校意见 */
class MockClient implements ModelClient {
  model = "deepseek-flash";
  thinking = true;
  requests: Array<{ messages: ApiMessage[]; tools: string[] }> = [];
  subActive = 0;
  subMaxConcurrent = 0;
  constructor(private steps: Step[]) {}
  async complete(req: any, opts: any): Promise<CompletionResult> {
    const tools = req.tools.map((t: any) => t.function.name);
    this.requests.push({ messages: structuredClone(req.messages), tools });
    const base = { content: "", reasoning: "（思考）", toolCalls: [], finishReason: "stop", usage: { promptTokens: 1000, cachedTokens: 800, completionTokens: 50 } };
    if (!tools.includes("agent") && !tools.includes("todo_write")) {
      // 子代理
      this.subActive++;
      this.subMaxConcurrent = Math.max(this.subMaxConcurrent, this.subActive);
      await new Promise((r) => setTimeout(r, 30));
      this.subActive--;
      return { ...base, content: "审校完成：未发现问题。" };
    }
    const step = this.steps.shift();
    if (!step) return { ...base, content: "完成。" };
    const r = step(req);
    if (r.content) opts.onChunk?.({ kind: "text", text: r.content });
    return { ...base, ...r } as CompletionResult;
  }
}

const runtime = await bootstrap({ permissionMode: "default" });

async function newSession(name = "sample.docx") {
  return Session.create(await fixture(name), name, { mode: "default", trackChanges: false, author: "测试" });
}

async function drive(session: Awaited<ReturnType<typeof Session.create>>, client: ModelClient, prompt: string, decide: (r: PermissionRequest) => PermissionResponse) {
  const events: EngineEvent[] = [];
  const asked: PermissionRequest[] = [];
  const engine = new QueryEngine(session, {
    client, settings: runtime.settings, skills: runtime.skills, agents: runtime.agents, memory: "",
    canUseTool: async (req) => { asked.push(req); return decide(req); },
  });
  for await (const e of engine.submitMessage(prompt, new AbortController().signal)) events.push(e);
  return { events, asked, engine };
}

/** 历史中每个 tool_call 都有且只有一个对应结果，且紧随其后 */
function assertPaired(history: ApiMessage[]) {
  for (let i = 0; i < history.length; i++) {
    const m = history[i];
    if (m.role !== "assistant" || !m.tool_calls?.length) continue;
    const ids = m.tool_calls.map((t) => t.id);
    const following = history.slice(i + 1, i + 1 + ids.length);
    for (const id of ids) assert(following.some((f) => f.role === "tool" && f.tool_call_id === id), `tool_call ${id} 缺少紧随的结果`);
  }
}

await test("完整流程：并行读取 → 预览确认 → 修改 → 并行子代理审校", async () => {
  const s = await newSession();
  let findRef = "";
  const client = new MockClient([
    () => ({ toolCalls: [tc("doc_outline", {}), tc("doc_search", { query: "智能代理" })] }),
    (req) => {
      const last = req.messages[req.messages.length - 1] as any;
      findRef = /(#[0-9A-F]{8}|P\d+@v\d+)/.exec(last.content)?.[1] ?? "";
      return { toolCalls: [tc("doc_replace_text", { ref: findRef, old_text: "智能代理", new_text: "文档代理", reason: "术语统一" })] };
    },
    () => ({ toolCalls: [tc("agent", { subagent_type: "reviewer", description: "审前半", prompt: "审校前半部分" }), tc("agent", { subagent_type: "reviewer", description: "审后半", prompt: "审校后半部分" })] }),
    () => ({ content: "已把“智能代理”改为“文档代理”，审校未发现问题。" }),
  ]);
  const { events, asked } = await drive(s, client, "把智能代理改成文档代理，然后审校", () => ({ decision: "allow", remember: "session" }));
  assert(findRef, "模型应从搜索结果拿到段落引用");
  eq(asked.length, 1, "应只请求一次确认");
  assert(asked[0].preview?.[0]?.after.includes("文档代理"), "确认请求应带有干跑预览");
  eq(s.meta.currentVersion, 1, "应提交一个新版本");
  assert(s.meta.sessionRules.some((r) => r.startsWith("doc_replace_text")), "“本次会话都允许”应记录会话规则");
  assert(docText(s.current()).includes("文档代理"), "文档未修改");
  assert(events.some((e) => e.type === "doc_changed"), "缺少 doc_changed 事件");
  eq(events.filter((e) => e.type === "subagent" && e.status === "start").length, 2, "应启动两个子代理");
  eq(client.subMaxConcurrent, 2, "两个只读子代理应并行执行");
  eq(events[events.length - 1].type, "done", "最后一个事件应是 done");
  assertPaired(s.history);
  // 带思考模式时每个 assistant 消息都回传了 reasoning_content
  for (const r of client.requests) for (const m of r.messages) if (m.role === "assistant") assert(typeof (m as any).reasoning_content === "string", "assistant 消息缺少 reasoning_content");
  // 系统提醒只出现在用户消息里，系统提示词保持稳定（利于前缀缓存）
  assert((s.history[0] as any).content.includes("<system-reminder>"), "用户消息应附带 system-reminder");
});

await test("会话规则生效：同类修改不再询问；/undo 回到上一版本", async () => {
  const s = await newSession();
  s.meta.sessionRules.push("doc_replace_text");
  const client = new MockClient([
    () => ({ toolCalls: [tc("doc_read", { offset: 0, limit: 50 })] }),
    () => ({ toolCalls: [tc("doc_replace_text", { old_text: "最小化修改", new_text: "精确修改" })] }),
    () => ({ content: "好了" }),
  ]);
  const { asked } = await drive(s, client, "改一下", () => ({ decision: "deny" }));
  eq(asked.length, 0, "已有会话规则时不应再询问");
  eq(s.meta.currentVersion, 1, "应生成版本 1");
  const out = await processUserInput("/undo", { session: s, runtime, compact: async () => ({ before: 0, after: 0 }) });
  eq(out.kind, "local", "/undo 应是本地命令");
  assert(!docText(s.current()).includes("精确修改") && docText(s.current()).includes("最小化修改"), "/undo 后文档应回到修改前");
});

await test("拒绝并反馈：文档不变，反馈回传给模型", async () => {
  const s = await newSession();
  const client = new MockClient([
    () => ({ toolCalls: [tc("doc_read", {})] }),
    () => ({ toolCalls: [tc("doc_replace_text", { old_text: "深度学习", new_text: "机器学习" })] }),
    () => ({ content: "明白，不改了。" }),
  ]);
  await drive(s, client, "改术语", () => ({ decision: "deny", feedback: "保留原术语" }));
  eq(s.meta.currentVersion, 0, "被拒绝时不应产生新版本");
  const toolMsgs = s.history.filter((m) => m.role === "tool").map((m) => (m as any).content as string);
  assert(toolMsgs.some((c) => c.includes("保留原术语")), "用户反馈应回传给模型");
  assertPaired(s.history);
});

await test("先读后改：未读取文档时写工具被拒绝", async () => {
  const s = await newSession();
  const client = new MockClient([
    () => ({ toolCalls: [tc("doc_replace_text", { old_text: "深度学习", new_text: "机器学习" })] }),
    () => ({ content: "好" }),
  ]);
  const { asked } = await drive(s, client, "直接改", () => ({ decision: "allow" }));
  eq(asked.length, 0, "未读取时不应走到确认环节");
  eq(s.meta.currentVersion, 0, "不应修改");
});

await test("plan 模式：写工具被拦截，exit_plan_mode 经确认后切换模式", async () => {
  const s = await newSession();
  s.meta.mode = "plan";
  const client = new MockClient([
    (req) => {
      assert(req.tools.some((t) => t.function.name === "exit_plan_mode"), "plan 模式下应提供 exit_plan_mode");
      return { toolCalls: [tc("doc_read", {}), tc("doc_replace_text", { old_text: "深度学习", new_text: "机器学习" })] };
    },
    () => ({ toolCalls: [tc("exit_plan_mode", { plan: "1. 把深度学习改为机器学习" })] }),
    () => ({ content: "计划已确认" }),
  ]);
  const { asked, events } = await drive(s, client, "先出计划", () => ({ decision: "allow" }));
  eq(s.meta.currentVersion, 0, "plan 模式下不应修改文档");
  eq(asked.length, 1, "只有 exit_plan_mode 需要确认");
  eq(asked[0].tool, "exit_plan_mode", "确认的应是计划");
  eq(s.meta.mode, "default", "确认计划后应退出 plan 模式");
  assert(events.some((e) => e.type === "mode_changed"), "缺少 mode_changed 事件");
});

await test("acceptEdits 模式：非破坏性修改自动放行，删除仍需确认", async () => {
  const s = await newSession();
  s.meta.mode = "acceptEdits";
  let ref = "";
  const client = new MockClient([
    () => ({ toolCalls: [tc("doc_search", { query: "pangram" })] }),
    (req) => {
      ref = /(#[0-9A-F]{8}|P\d+@v\d+)/.exec((req.messages[req.messages.length - 1] as any).content)![1];
      return { toolCalls: [tc("doc_replace_text", { old_text: "lazy dog", new_text: "sleepy dog" }), tc("doc_delete_blocks", { refs: [ref] })] };
    },
    () => ({ content: "ok" }),
  ]);
  const { asked } = await drive(s, client, "改", () => ({ decision: "deny" }));
  eq(asked.length, 1, "只有删除需要确认");
  eq(asked[0].tool, "doc_delete_blocks", "应确认删除操作");
  eq(s.meta.currentVersion, 1, "替换应自动生效");
});

await test("工具报错时文档回滚、错误信息回传模型继续", async () => {
  const s = await newSession();
  s.meta.mode = "bypassPermissions";
  const client = new MockClient([
    () => ({ toolCalls: [tc("doc_read", {})] }),
    () => ({ toolCalls: [tc("doc_replace_text", { old_text: "第", new_text: "X" }), tc("doc_replace_text", { old_text: "结论段落", new_text: "总结段落" })] }),
    () => ({ content: "ok" }),
  ]);
  await drive(s, client, "改", () => ({ decision: "allow" }));
  const toolMsgs = s.history.filter((m) => m.role === "tool").map((m) => (m as any).content as string);
  assert(toolMsgs.some((c) => c.startsWith("错误：") && c.includes("处")), "多处匹配的错误应回传");
  eq(s.meta.currentVersion, 1, "第二个修改应成功");
  const text = docText(s.current());
  assert(!text.includes("X") && text.includes("总结段落"), "失败的修改不应残留");
});

await test("干跑预览不会因为结构版本被误判为过期引用", async () => {
  const s = await newSession();
  s.meta.mode = "bypassPermissions";
  // 先插入段落让结构版本递增，再在 default 模式下用新引用修改（需要干跑预览）
  const client = new MockClient([
    () => ({ toolCalls: [tc("doc_read", {})] }),
    (req) => {
      const anchor = /(#[0-9A-F]{8}|P\d+@v\d+)\]?[^\n]*第一步/.exec((req.messages[req.messages.length - 1] as any).content)?.[1];
      return { toolCalls: [tc("doc_insert_blocks", { anchor, position: "after", blocks: [{ text: "新增一步。" }] })] };
    },
    () => { s.meta.mode = "default"; return { toolCalls: [tc("doc_search", { query: "结论段落" })] }; },
    (req) => {
      const ref = /(#[0-9A-F]{8}|P\d+@v\d+)/.exec((req.messages[req.messages.length - 1] as any).content)![1];
      return { toolCalls: [tc("doc_replace_text", { ref, old_text: "结论", new_text: "总结" })] };
    },
    () => ({ content: "ok" }),
  ]);
  const { asked } = await drive(s, client, "改", () => ({ decision: "allow" }));
  eq(s.doc.structureVersion >= 1, true, "插入后结构版本应递增");
  eq(asked.length, 1, "修改应请求确认（而不是在干跑时报错）");
  assert(asked[0].preview?.length, "应有预览");
  assert(docText(s.current()).includes("总结段落"), "修改未生效");
  // 重新加载会话，结构版本保持
  const again = await Session.load(s.id);
  eq(again.doc.structureVersion, s.doc.structureVersion, "重新加载后结构版本应保持");
});

await test("消息规范化：补齐缺失的工具结果、丢弃孤立结果", () => {
  const broken: ApiMessage[] = [
    { role: "user", content: "hi" },
    { role: "assistant", content: null, tool_calls: [{ id: "a", type: "function", function: { name: "doc_read", arguments: "{}" } }] },
    { role: "user", content: "again" },
    { role: "tool", tool_call_id: "zzz", content: "orphan" },
  ];
  const n = normalizeMessagesForAPI(broken, true);
  assertPaired(n);
  assert(!n.some((m) => m.role === "tool" && m.tool_call_id === "zzz"), "孤立的工具结果应被丢弃");
  assert(n.filter((m) => m.role === "assistant").every((m) => (m as any).reasoning_content !== undefined), "思考模式下应补 reasoning_content");
});

await test("微压缩：只折叠较早的大段工具输出", () => {
  const h: ApiMessage[] = [];
  for (let i = 0; i < 10; i++) {
    h.push({ role: "assistant", content: null, tool_calls: [{ id: `t${i}`, type: "function", function: { name: "doc_read", arguments: "{}" } }] });
    h.push({ role: "tool", tool_call_id: `t${i}`, content: "x".repeat(3000) });
  }
  const saved = microCompact(h, 6);
  assert(saved > 0, "应节省上下文");
  eq(h.filter((m) => m.role === "tool" && m.content.length > 2000).length, 6, "最近 6 个结果应保留");
});

await test("本地斜杠命令不调用模型", async () => {
  const s = await newSession();
  for (const cmd of ["/help", "/cost", "/mode acceptEdits", "/history", "/verify", "/skills", "/agents"]) {
    const r = await processUserInput(cmd, { session: s, runtime, compact: async () => ({ before: 0, after: 0 }) });
    eq(r.kind, "local", `${cmd} 应为本地命令`);
  }
  eq(s.meta.mode, "acceptEdits", "/mode 应切换模式");
  const r = await processUserInput("/proofread 第二节", { session: s, runtime, compact: async () => ({ before: 0, after: 0 }) });
  eq(r.kind, "prompt", "技能命令应转成提示词");
});

// ---------------------------------------------------------------------------
console.log("\n编辑 / 排版 / 绘图工具");
// ---------------------------------------------------------------------------

const allow = () => ({ decision: "allow" as const });
const lastRefOf = (r: { messages: ApiMessage[] }) => {
  const tool = [...r.messages].reverse().find((m) => m.role === "tool") as { content: string } | undefined;
  return [...(tool?.content ?? "").matchAll(/\[((?:#[0-9A-F]{8})|(?:P\d+@v\d+))\]/g)].map((m) => m[1]);
};

await test("PDF 会话内转换：Agent 调用 doc_convert_to_word 后写工具立即可用，并能接着修改；可回滚到 PDF", async () => {
  const s = await Session.create(await fixture("form.pdf"), "表单.pdf", { mode: "bypassPermissions", trackChanges: false, author: "测试" });
  let toolsAfter: string[] = [];
  const client = new MockClient([
    (req) => { assert(!req.tools.some((t) => t.function.name === "doc_replace_text"), "PDF 中不应有写工具"); return { toolCalls: [tc("doc_convert_to_word", { layout: "exact" })] }; },
    (req) => { toolsAfter = req.tools.map((t) => t.function.name); return { toolCalls: [tc("doc_search", { query: "PENGGUNAAN", case_sensitive: true })] }; },
    (req) => ({ toolCalls: [tc("doc_replace_text", { ref: lastRefOf(req)[0], old_text: "PENGGUNAAN", new_text: "PENGGUNAAN（已修改）" })] }),
    () => ({ content: "已完成。" }),
  ]);
  const { events } = await drive(s, client, "把 PENGGUNAAN 改一下", allow);
  const errs = events.filter((e) => e.type === "tool_result" && !e.ok).map((e: any) => `${e.name}: ${e.content}`);
  assert(!errs.length, errs.join("\n"));
  assert(toolsAfter.includes("doc_replace_text") && toolsAfter.includes("doc_insert_table"), "转换后应出现写工具与编辑工具");
  eq(s.meta.format, "docx", "会话格式应变为 Word");
  eq(s.meta.sourceFormat, "pdf", "记录原始格式");
  assert(s.doc.listBlocks().some((b) => b.text.includes("PENGGUNAAN（已修改）")), "转换后的修改应生效");
  assert(s.doc.fidelity(await s.original()).ok, "保真校验（以转换结果为基准）");
  eq((await s.uploaded()).ext, "pdf", "原始文件仍是上传的 PDF");
  await s.rollback(0);
  eq(s.meta.format, "pdf", "回滚到 v0 后恢复为 PDF");
  eq(s.meta.filename, "表单.pdf", "文件名随之恢复");
});

await test("Word 编辑工具：表格 / 图表 / 流程图 / 绘图 / 公式 / 编号 / 脚注 / 链接 / 目录 / 分节 / 页面设置 / 页眉页脚 / 样式，结构合法", async () => {
  const s = await newSession();
  s.meta.mode = "bypassPermissions";
  const name = await s.saveAsset("测试 图片.png", Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP4z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg==", "base64"));
  let refs: string[] = [];
  const client = new MockClient([
    () => ({ toolCalls: [tc("doc_read", { limit: 60 })] }),
    (req) => {
      refs = lastRefOf(req);
      const a = refs[3], b = refs[refs.length - 1];
      return { toolCalls: [
        tc("doc_insert_table", { anchor: a, position: "after", rows: [["指标", "数值"], ["A", "1"], ["B", "2"]], style: "three_line", caption: "表 1 测试" }),
        tc("doc_insert_chart", { anchor: b, position: "after", type: "line", title: "趋势", categories: ["1月", "2月", "3月"], series: [{ name: "销量", values: [3, 5, 4] }] }),
        tc("doc_insert_diagram", { anchor: b, position: "after", nodes: [{ id: "a", text: "开始", shape: "ellipse" }, { id: "b", text: "处理" }, { id: "c", text: "结束", shape: "ellipse" }], edges: [{ from: "a", to: "b" }, { from: "b", to: "c" }], caption: "图 1 流程" }),
        tc("doc_draw", { anchor: b, position: "after", width_pt: 200, height_pt: 60, shapes: [{ type: "rect", x: 0, y: 0, w: 80, h: 40, text: "A" }, { type: "arrow", x: 80, y: 20, x2: 140, y2: 20 }] }),
        tc("doc_insert_image", { anchor: b, position: "after", asset: name, width_pt: 60, caption: "图 2 素材" }),
        tc("doc_insert_equation", { anchor: b, position: "after", latex: "\\frac{a}{b} = \\sqrt{c}", number: "(1)" }),
        tc("doc_header_footer", { kind: "footer", text: "第 {PAGE} 页" }),
        tc("doc_page_setup", { orientation: "landscape", paper: "A4" }),
        tc("doc_modify_style", { style: "Normal", font: "宋体", size_pt: 12, line_spacing: 1.5 }),
      ] };
    },
    () => ({ toolCalls: [tc("doc_read", { limit: 80 })] }),
    (req) => {
      const r = lastRefOf(req);
      return { toolCalls: [
        tc("doc_set_list", { refs: [r[r.length - 1]], kind: "number" }),
        tc("doc_insert_toc", { anchor: r[0], position: "after", levels: 2 }),
        tc("doc_insert_break", { anchor: r[0], position: "after", kind: "section_next_page" }),
      ] };
    },
    () => ({ toolCalls: [tc("doc_search", { query: "quick brown" })] }),
    (req) => ({ toolCalls: [
      tc("doc_insert_footnote", { ref: lastRefOf(req)[0], after_text: "pangram", text: "全字母句" }),
      tc("doc_insert_link", { ref: lastRefOf(req)[0], text: "lazy dog", url: "https://example.com" }),
    ] }),
    () => ({ content: "完成。" }),
  ]);
  const { events } = await drive(s, client, "排版", allow);
  const errors = events.filter((e) => e.type === "tool_result" && !e.ok).map((e: any) => `${e.name}: ${e.content}`);
  assert(!errors.length, errors.join("\n"));
  const data = s.current();
  const d = new DocxDocument(data);
  const rep = d.fidelity(await s.original());
  assert(rep.ok, rep.problems.join("；"));
  const { ZipPackage } = await import("../src/documents/docx/zip.js");
  const z = new ZipPackage(data);
  const xml = z.readText("word/document.xml");
  for (const [what, ok] of [
    ["表格", (xml.match(/<w:tbl>/g) ?? []).length >= 2], ["图表", z.names().some((n) => /charts\/chart\d+\.xml$/.test(n)) && z.names().some((n) => n.endsWith(".xlsx"))],
    ["形状组合", xml.includes("wordprocessingGroup")], ["图片", z.names().some((n) => n.startsWith("word/media/"))], ["公式", xml.includes("<m:f>") && xml.includes("<m:rad>")],
    ["页脚页码", z.names().some((n) => /footer\d+\.xml/.test(n))], ["横向", xml.includes('w:orient="landscape"')], ["编号", z.has("word/numbering.xml") || xml.includes("<w:numPr>")],
    ["目录", xml.includes("TOC \\o")], ["分节", (xml.match(/<w:sectPr/g) ?? []).length >= 2], ["脚注", xml.includes("footnoteReference")], ["链接", xml.includes("<w:hyperlink")],
  ] as const) assert(ok, `缺少${what}`);
  // 每次修改都生成了版本
  assert(s.meta.versions.length >= 14, `版本数 ${s.meta.versions.length}`);
});

await test("Markdown / HTML：表格、图表（SVG）、流程图、公式、分页符以源码形式插入，其余内容不变", async () => {
  for (const name of ["sample.md", "sample.html"]) {
    const s = await newSession(name);
    s.meta.mode = "bypassPermissions";
    const before = (await s.original()).toString("utf8");
    const client = new MockClient([
      () => ({ toolCalls: [tc("doc_read", {})] }),
      (req) => {
        const r = lastRefOf(req).length ? lastRefOf(req) : [...((req.messages.at(-1) as any).content as string).matchAll(/\[(B\d+@v\d+|H\d+@v\d+|[A-Z]\d+@v\d+)\]/g)].map((m) => m[1]);
        const a = r[r.length - 1];
        return { toolCalls: [
          tc("doc_insert_table", { anchor: a, position: "after", rows: [["a", "b"], ["1", "2"]] }),
        ] };
      },
      () => ({ toolCalls: [tc("doc_read", {})] }),
      (req) => {
        const r = [...((req.messages.at(-1) as any).content as string).matchAll(/\[([A-Z]\d+@v\d+)\]/g)].map((m) => m[1]);
        return { toolCalls: [tc("doc_insert_chart", { anchor: r[r.length - 1], position: "after", type: "column", categories: ["x", "y"], series: [{ name: "s", values: [1, 2] }] })] };
      },
      () => ({ toolCalls: [tc("doc_read", {})] }),
      (req) => {
        const r = [...((req.messages.at(-1) as any).content as string).matchAll(/\[([A-Z]\d+@v\d+)\]/g)].map((m) => m[1]);
        return { toolCalls: [tc("doc_insert_equation", { anchor: r[r.length - 1], position: "before", latex: "E = mc^2" })] };
      },
      () => ({ content: "完成。" }),
    ]);
    const { events } = await drive(s, client, "插入", allow);
    const errors = events.filter((e) => e.type === "tool_result" && !e.ok).map((e: any) => `${e.name}: ${e.content}`);
    assert(!errors.length, `${name}：${errors.join("\n")}`);
    const after = s.current().toString("utf8");
    assert(name.endsWith(".md") ? after.includes("| a | b |") && after.includes("$$") : after.includes("<table") && after.includes("\\["), `${name} 未插入预期标记`);
    assert(after.includes("<svg") || after.includes("data:image/svg+xml"), `${name} 缺少 SVG 图表`);
    // 原文的每一行都还在
    for (const line of before.split(/\r?\n/).filter((l) => l.trim())) assert(after.includes(line), `${name} 原文被改动：${line}`);
  }
});

await test("修订模式下插入的表格 / 图片 / 公式可整体拒绝，恢复原文", async () => {
  const s = await newSession();
  s.meta.trackChanges = true;
  const o = { track: true, author: "测试", date: "2026-01-01T00:00:00Z" };
  const doc = s.doc as import("../src/documents/types.js").DocumentAdapter;
  const orig = doc.listBlocks().map((b) => b.text).join("|");
  const a = doc.listBlocks().find((b) => b.text.includes("quick brown"))!.ref;
  doc.insertTable!({ anchor: a, position: "after", rows: [["x", "y"], ["1", "2"]], caption: "表 X" }, o);
  doc.insertEquation!({ anchor: doc.listBlocks().find((b) => b.text.includes("quick brown"))!.ref, position: "after", latex: "a^2", number: "(9)" }, o);
  doc.reviewChanges!({ action: "reject" }, o);
  eq(doc.listBlocks().map((b) => b.text).join("|"), orig, "拒绝全部修订后应与原文一致");
});

await test("思考模式开关：会话级设置覆盖全局，关闭后请求不带思考", async () => {
  const s = await newSession();
  const seen: Array<boolean | undefined> = [];
  const client = new MockClient([() => ({ content: "好的。" })]);
  const orig = client.complete.bind(client);
  client.complete = async (req: any, opts: any) => { seen.push(req.thinking); return orig(req, opts); };
  s.meta.thinking = false;
  await drive(s, client, "你好", allow);
  eq(seen[0], false, "关闭思考模式后请求应带 thinking=false");
  s.meta.thinking = true;
  await drive(s, new (class extends MockClient {})([() => ({ content: "好" })]), "再来", allow);
  const { buildTranscript } = await import("../src/session/transcript.js");
  const t = buildTranscript(s.history);
  assert(t.some((x) => x.kind === "assistant" && (x as any).reasoning), "对话记录应保留思考过程（刷新后可展开）");
});

await test("位图切片拼成的组图（图题以 (a) 开头）合并为一张图，图题仍是正文", async () => {
  const { detectImageGrids } = await import("../src/services/pdfConvert/raster.js");
  const png = Buffer.alloc(0);
  const tile = (x0: number, y0: number, x1: number, y1: number) => ({ x0, y0, x1, y1, png, pxW: 10, pxH: 10 });
  const span = (text: string, x0: number, x1: number, top: number) => ({ text, x0, x1, top, bottom: top + 8, baseline: top + 6.5, size: 8, font: "Arial", bold: false, italic: false, color: "000000" });
  const pg: any = {
    index: 0, width: 576, height: 783, segs: [], fills: [], paths: [], vectorShapes: 0, rotatedText: 0,
    // Figure 1：7 张相邻的位图切片，另有页眉里的 logo
    images: [tile(461, 18, 538, 32), tile(36, 66, 144, 135), tile(144, 66, 251, 135), tile(251, 66, 359, 135), tile(359, 66, 467, 135), tile(467, 66, 538, 170), tile(36, 135, 287, 170), tile(287, 135, 467, 170)],
    spans: [
      // 图题第一行里就有 "(a)"：不能把它当成子图编号，否则范围会扩进图题
      span("FIGURE 1.", 36, 80, 176), span("The proposed convolution-free network for 3D medical image segmentation. Left: An overall schematic of the method:", 82, 480, 176),
      span("(a)", 482, 494, 176), span("an", 496, 536, 176),
      span("image block is divided into patches, (b) each patch is reshaped into a vector and embedded into a lower dimension, (c) positional", 36, 536, 187),
    ],
  };
  const grids = detectImageGrids(pg, 10);
  eq(grids.length, 1, "7 张切片应合并成一张图");
  assert(grids[0].y0 > 60 && grids[0].y1 < 175 && grids[0].x0 < 40 && grids[0].x1 > 534, `组图范围应是切片的外接矩形，不含图题：${JSON.stringify([grids[0].x0, grids[0].y0, grids[0].x1, grids[0].y1])}`);
  assert(pg.spans.some((x: any) => x.text === "FIGURE 1."), "图题仍保留为正文");
});

await test("作者简介页：方形照片被取景框裁成竖幅，只取可见部分；相邻两位作者的照片不合并，正文不被盖住", async () => {
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("bios.pdf");
  const [pg] = await extractPdf(pdf);
  const photos = pg.images.filter((im) => im.y0 > 50);
  eq(photos.length, 5, "5 位作者的照片");
  for (const im of photos) {
    assert(Math.abs(im.x1 - im.x0 - 72) < 1.5 && Math.abs(im.y1 - im.y0 - 90) < 1.5, `照片应是取景框内的 72 × 90：${JSON.stringify([im.x0, im.y0, im.x1, im.y1])}`);
    assert(Math.abs(im.pxW / im.pxH - 72 / 90) < 0.05, `像素也应按取景框裁剪：${im.pxW}×${im.pxH}`);
  }
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    eq(report.figures, 0, `${mode}：两张相邻的照片不应被合并成一张图`);
    eq(report.textCoverage, 1, `${mode}：文字完整性`);
    const xml = new ZipPackage(data).readText("word/document.xml");
    const sizes = [...xml.matchAll(/<wp:extent cx="(\d+)" cy="(\d+)"\/>/g)].map((m) => [+m[1] / 12700, +m[2] / 12700]).filter(([w, h]) => w > 50 && h > 50 && h < 200);
    eq(sizes.length, 5, `${mode}：5 张照片`);
    for (const [w, h] of sizes) assert(Math.abs(w - 72) < 1.5 && Math.abs(h - 90) < 1.5, `${mode}：照片应是 72 × 90 pt：${w} × ${h}`);
  }
});

await test("图页：通栏大图与图题之后页面下方只剩几行双栏正文，沿用全文的分栏，不把左右两栏拼成一行", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("colstart.pdf");
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    eq(report.textCoverage, 1, `${mode}：文字完整性`);
    const xml = new ZipPackage(data).readText("word/document.xml");
    const paras = (xml.match(/<w:p [^>]*>[\s\S]*?<\/w:p>/g) ?? []).map((p) => p.replace(/<w:tab\/>/g, "\t").replace(/<[^>]+>/g, ""));
    const joined = paras.filter((t) => t.includes("medical images with transformer") && t.includes("\t"));
    eq(joined.length, 0, `${mode}：左右两栏不应被制表符拼成一行：${JSON.stringify(joined)}`);
    assert(!paras.some((t) => /size of\s+transformer encoders reduces/.test(t)), `${mode}：左栏末与右栏首不应在同一段`);
  }
});

await test("字形单位为 1/2048 em 的字体（Elsevier 的 Charis SIL）：按字体矩阵计算字宽，不把字符间距压成负值、文字不挤在一起", async () => {
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("fontmatrix.pdf");
  const [pg] = await extractPdf(pdf);
  eq(pg.spans.length, 3, "3 行文字");
  for (const sp of pg.spans) assert(sp.natural && Math.abs(sp.natural / (sp.x1 - sp.x0) - 1) < 0.03, `自然字宽应与实际宽度一致：${sp.text} ${sp.natural} / ${sp.x1 - sp.x0}`);
  for (const mode of ["exact", "flow"] as const) {
    const { data } = await pdfToDocx(pdf, { mode });
    const xml = new ZipPackage(data).readText("word/document.xml");
    const tight = [...xml.matchAll(/<w:spacing w:val="(-?\d+)"\/>/g)].map((m) => +m[1]).filter((v) => v < -10);
    eq(tight.length, 0, `${mode}：不应出现每字紧缩超过 0.5 磅的字符间距：${tight.join(",")}`);
  }
});

await test("期刊首页：文章信息 / 摘要左右并排、字距加宽的标题、作者名后的小图标、上下相邻的两张三线表、页码上方带分式的公式", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("journal-front.pdf");
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    eq(report.textCoverage, 1, `${mode}：文字完整性`);
    const xml = new ZipPackage(data).readText("word/document.xml");
    const tables = xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/g) ?? [];
    const textOf = (x: string) => x.replace(/<[^>]+>/g, "");
    // 并排的两块各成一格，摘要不被关键词的行切碎
    const side = tables.find((t) => textOf(t).includes("Keywords:"));
    assert(side && /tomography reduces/.test(textOf(side)), `${mode}：关键词与摘要应在同一张无边框表格的两格里`);
    const cells = side!.match(/<w:tc>[\s\S]*?<\/w:tc>/g) ?? [];
    assert(!cells.some((c) => textOf(c).includes("Keywords:") && textOf(c).includes("tomography")), `${mode}：关键词与摘要不应在同一格`);
    // 两张三线表分开识别，不退回成散落的文字
    eq(tables.filter((t) => textOf(t).includes("SSIM")).length, 2, `${mode}：两张表都应识别成表格`);
    // 字距加宽：字符间距写进 Word
    assert(/<w:spacing w:val="([4-9]\d)"\/>(?:(?!<\/w:rPr>).)*<\/w:rPr><w:t[^>]*>ARTICLE/.test(xml), `${mode}：加宽的字距应写成字符间距`);
    assert(/<w:spacing w:val="([4-9]\d)"\/>(?:(?!<\/w:rPr>).)*<\/w:rPr><w:t[^>]*>ABSTRACT/.test(xml), `${mode}：逐字母定位的标题应合成一个词并带字符间距`);
    // 作者名后的小图标是该行的行内图片，不单独成段
    const authors = (xml.match(/<w:p [^>]*>(?:(?!<\/w:p>)[\s\S])*Zihui Zhao[\s\S]*?<\/w:p>/) ?? [""])[0];
    eq((authors.match(/<wp:inline/g) ?? []).length, 4, `${mode}：4 个图标都应在作者行里`);
    eq(report.images, 4, `${mode}：图标计入图片数`);
    // 分数线不被当成破折号；带分式的公式整体成图；页码上方的正文与公式不被卷进页脚
    assert(!textOf(xml).includes("\u2014"), `${mode}：分数线不应变成破折号`);
    assert(report.equations >= 1, `${mode}：带分式的公式应整体成图`);
    const boxes = (xml.match(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g) ?? []).map(textOf);
    assert(!boxes.some((t) => /radiation|frequency/.test(t)), `${mode}：正文不应被当成页脚放进文本框：${boxes.join(" | ")}`);
  }
});

await test("期刊刊头灰底（粗描边线）、自定义字体回退、逐字母字距标题、奇偶页版心偏移、分数线公式、字母上方的重音", async () => {
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { isSafeFamily } = await import("../src/services/pdfConvert/fonts.js");
  const pdf = await fixture("journal-eq.pdf");
  const pages = await extractPdf(pdf);
  // 60 多磅宽的描边线是色块，不是线：不进线段（否则被识别成穿过刊名的删除线），而是底色
  assert(!pages[0].segs.some((g) => g.horizontal && g.width > 20), "粗描边线不应作为线段");
  assert(pages[0].fills.some((f) => f.y1 - f.y0 > 50 && f.x1 - f.x0 > 300), "粗描边线应成为底色块");
  // 自定义字体（族名不在 Word 常见字体里）回退到同类的常见字体
  for (const p of pages) for (const sp of p.spans) assert(sp.math || isSafeFamily(sp.font), `字体应是 Word 里常见的：${sp.font}`);
  // 逐字母定位的标题合成一个词、带字符间距
  assert(pages[0].spans.some((sp) => sp.text === "ARTICLE" && (sp.tracking ?? 0) > 2), `逐字母标题应合成 ARTICLE：${pages[0].spans.filter((sp) => sp.baseline > 150 && sp.baseline < 170).map((sp) => sp.text).join("|")}`);
  // 公式里隔着上下标的同字母（R₁¹, R₂¹, …）各自独立，不能被并成加宽字距的词 "RRRR"
  assert(!pages[2].spans.some((sp) => sp.text === "RRRR"), "隔着上下标的 R 不应被并成一个词");
  eq(pages[2].spans.filter((sp) => /(^|\s)R$/.test(sp.text)).length, 4, "四个 R 各自独立");
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    eq(report.textCoverage, 1, `${mode}：文字完整性`);
    const xml = new ZipPackage(data).readText("word/document.xml");
    // 刊头灰底：写成底纹 / 色块，而不是画在刊名上的线
    assert(!/<a:ln w="\d{6,}"/.test(xml), `${mode}：不应有 60 磅宽的线`);
    // 分数线公式整体成图（page 2 两条：分式、重音在内；page 3 一条）
    assert(report.equations >= 2, `${mode}：栏内的分式公式应整体成图：${report.equations}`);
    const text = xml.replace(/<wp:inline[\s\S]*?<\/wp:inline>/g, "[IMG]").replace(/<[^>]+>/g, "");
    assert(!/\u2014/.test(text), `${mode}：分数线不应变成破折号`);
    // 公式编号并进公式图片，不单独留下一行 "(10)"、"(8)"
    assert(!/(^|\s)\(10\)(\s|$)/.test(text) || report.equations >= 3, `${mode}：公式编号应并进公式图片`);
  }
});

await test("上下叠放的两幅图（各由左右两张位图拼成）：图题夹在中间时不并成一组；矢量小图标嵌回作者行；多行公式续行带编号", async () => {
  const { detectImageGrids, detectIconPaths } = await import("../src/services/pdfConvert/raster.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("journal-fig.pdf");
  const pages = await extractPdf(pdf);
  // 第 2 页：4 张位图一行两张，上下两幅；图题夹在两幅之间 → 两个组，且组的范围不含任何一幅图的图题
  const grids = detectImageGrids({ ...pages[1], images: [...pages[1].images], spans: [...pages[1].spans] } as any, 10);
  eq(grids.length, 2, `两幅图各自成组：${JSON.stringify(grids.map((g) => [g.y0, g.y1]))}`);
  assert(grids[0].y1 < grids[1].y0, "两组上下分开，不重叠");
  // 第 1 页：矢量小图标（4 个）
  const icons = detectIconPaths({ ...pages[0] } as any, []);
  eq(icons.length, 4, `作者名后的矢量小图标：${icons.length}`);
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    eq(report.textCoverage, 1, `${mode}：文字完整性`);
    const xml = new ZipPackage(data).readText("word/document.xml");
    const author = (xml.match(/<w:p [^>]*>(?:(?!<\/w:p>)[\s\S])*Bo Su[\s\S]*?<\/w:p>/) ?? [""])[0];
    eq((author.match(/<wp:inline/g) ?? []).length, 4, `${mode}：4 个小图标都应在作者行里`);
    eq(report.figures >= 2, true, `${mode}：两幅图整体成图：${report.figures}`);
    // 第 3 页：带编号的续行并进公式图片，不单独留下一行 "(10)"
    const text = xml.replace(/<wp:inline[\s\S]*?<\/wp:inline>/g, "[IMG]").replace(/<[^>]+>/g, "");
    assert(!/(^|\s)\(10\)(\s|$)/.test(text), `${mode}：公式编号应并进公式图片：${text.match(/.{20}\(10\).{20}/)?.[0]}`);
  }
});

await test("所有夹具 PDF：两种排版方式都不报错、文字完整；LibreOffice 渲染的页数与原 PDF 一致（不出现留白 / 溢页）", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const { execFile } = await import("node:child_process");
  const { promisify } = await import("node:util");
  const run = promisify(execFile);
  const soffice = process.env.SOFFICE_PATH || "soffice";
  const hasSoffice = await run(soffice, ["--version"]).then(() => true, () => false);
  const names = ["columns", "journal", "figures", "math", "journal-front", "journal-eq", "journal-fig", "bios", "colstart", "signature", "citecolor", "texpaper", "contract-cn", "scan-letter", "furniture-cn", "bates", "agreement-front", "scan-turned", "relation-chart"];
  const dir = await fs.mkdtemp(path.join(tmp, "pages-"));
  const bad: string[] = [];
  for (const name of names) {
    const pdf = await fixture(`${name}.pdf`);
    const pdfPages = (await extractPdf(pdf)).length;
    for (const mode of ["exact", "flow"] as const) {
      const { data, report } = await pdfToDocx(pdf, { mode });
      if (report.textCoverage < 1) bad.push(`${name}/${mode}：文字缺失 ${report.missing}`);
      if (!hasSoffice) continue;
      const f = path.join(dir, `${name}-${mode}.docx`);
      await fs.writeFile(f, data);
      await run(soffice, ["--headless", "--convert-to", "pdf", "--outdir", dir, f], { timeout: 120000 }).catch(() => {});
      const out = await fs.readFile(path.join(dir, `${name}-${mode}.pdf`)).catch(() => null);
      if (!out) continue;
      const n = (await extractPdf(out)).length;
      // 逐页保留方式页数必须与原件一致；可编辑排版允许多 / 少一页（重新换行）
      if (mode === "exact" ? n !== pdfPages : Math.abs(n - pdfPages) > 1) bad.push(`${name}/${mode}：原 ${pdfPages} 页，转换后 ${n} 页`);
    }
  }
  eq(bad.length, 0, bad.join("；"));
});

await test("Type 3 字形（位图蒙版 / 乱码编码）的公式与符号：行内的作为行内图片插回原行，独立的成图（含编号），不出现 Type3 字体、文字不丢", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { rasterAvailable } = await import("../src/services/pdfConvert/render.js");
  const pdf = await fixture("type3-math.pdf");
  const paraText = (p: string) => p.replace(/<wp:inline[\s\S]*?<\/wp:inline>/g, "[IMG]").replace(/<[^>]+>/g, "");
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    const xml = new ZipPackage(data).readText("word/document.xml");
    eq(report.textCoverage, 1, `${mode}：文字完整性`);
    assert(!/w:ascii="Type3"/.test(xml), `${mode}：Word 中没有 "Type3" 这个字体，不应写进文档`);
    assert(report.equations >= 1, `${mode}：独立成行的位图公式应成图：${JSON.stringify(report)}`);
    const paras = (xml.match(/<w:p [^>]*>[\s\S]*?<\/w:p>/g) ?? []).map(paraText);
    // 行内的位图字形：图片在原来那一行的文字之间
    assert(paras.some((t) => /loss of transaction\s*\[IMG\]\s*, which is computed below/.test(t)), `${mode}：行内位图字形应插回原行：${paras.join(" | ")}`);
    // 公式编号并进公式图片，不单独成段
    assert(!paras.some((t) => t.trim() === "(1)"), `${mode}：公式编号应并进公式图片`);
    // 固定行距的行不能被行内图片撑高（逐行一致模式按页面排满，一行变高就会把栏底的行挤到下一页）
    if (mode === "exact") assert(!/<w:p [^>]*>(?:(?!<\/w:p>)[\s\S])*w:lineRule="atLeast"(?:(?!<\/w:p>)[\s\S])*loss of transaction/.test(xml), "行内图片应放进固定行距");
    if (await rasterAvailable()) {
      // Type 3 矢量字形（编码为控制字符）按原样渲染成行内图片
      assert(paras.some((t) => /equals the total loss\s*\[IMG\]\s*of the system/.test(t)), `${mode}：Type 3 矢量字形应渲染成行内图片：${paras.join(" | ")}`);
    }
  }
  // 没有画布时：位图字形由蒙版直接合成，公式与符号仍以图片保留
  const prev = process.env.PDF_RASTER;
  process.env.PDF_RASTER = "0";
  try {
    const { data, report } = await pdfToDocx(pdf, { mode: "flow" });
    const pkg = new ZipPackage(data);
    const xml = pkg.readText("word/document.xml");
    eq(report.textCoverage, 1, "无画布：文字完整性");
    assert(!/w:ascii="Type3"/.test(xml), "无画布：不出现 Type3 字体");
    const paras = (xml.match(/<w:p [^>]*>[\s\S]*?<\/w:p>/g) ?? []).map(paraText);
    assert(paras.some((t) => /loss of transaction\s*\[IMG\]/.test(t)), "无画布：行内位图字形仍以图片插回原行");
    assert(report.equations >= 1, "无画布：独立公式仍由蒙版合成成图");
  } finally {
    if (prev === undefined) delete process.env.PDF_RASTER; else process.env.PDF_RASTER = prev;
  }
});

await test("中英左右对照 PDF（中文用浏览器嵌入的 Type 3 字体）：中文栏保留为文字，不当公式成图；表格单元格里的整行删除线保留", async () => {
  // 2026-11-26 LTB-v1 LTB-03（合成测试文件的第 1、4 页）：一页上中文的字数远少于英文的字母数，Type 3 文字占比低于 0.3，
  // 整栏中文被当成公式成图；附件一表内带删除线的一行丢了删除线（删除线检测原来只看表格以外的文字）
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("bilingual-type3.pdf");
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    const xml = new ZipPackage(data).readText("word/document.xml");
    eq(report.textCoverage, 1, `${mode}：文字完整性`);
    eq(report.equations, 0, `${mode}：中文正文不应成公式图：${JSON.stringify(report)}`);
    // 行内图片的个数不在 report 里（只在引擎内部统计），report 用一条说明告诉调用方
    assert(!report.notes.some((n) => n.includes("行内公式")), `${mode}：中文正文不应成行内图片：${report.notes.join(" | ")}`);
    const text = xml.replace(/<[^>]+>/g, "");
    assert(text.includes("供应商委任经销商为产品在区域内的独家经销商"), `${mode}：中文栏应是文字`);
    assert(text.includes("The Supplier appoints the Distributor"), `${mode}：英文栏应是文字`);
    const row = (xml.match(/<w:tr[ >](?:(?!<\/w:tr>)[\s\S])*LY-SP60A[\s\S]*?<\/w:tr>/) ?? [""])[0];
    const runs = row.match(/<w:r[ >][\s\S]*?<\/w:r>/g) ?? [];
    const struck = runs.filter((r) => /<w:strike\/>/.test(r)).map((r) => r.replace(/<[^>]+>/g, "")).join("");
    for (const cell of ["LY-SP60A", "7.35", "6.90"]) assert(struck.includes(cell), `${mode}：删除线那一行的 ${cell} 应带删除线：${struck}`);
    assert(!runs.some((r) => /同意删除/.test(r.replace(/<[^>]+>/g, "")) && /<w:strike\/>/.test(r)), `${mode}：行末的手写备注没有删除线`);
  }
});

await test("首字下沉与正文同基线时仍识别为首字下沉；多行居中的标题不被误判为两端对齐；画成短横线的破折号还原为文字", async () => {
  const { detectDropCaps } = await import("../src/services/pdfConvert/raster.js");
  const sp = (text: string, x0: number, x1: number, baseline: number, size: number) => ({ text, x0, x1, top: baseline - 0.75 * size, bottom: baseline + 0.22 * size, baseline, size, font: "Times New Roman", bold: false, italic: false, color: "000000" });
  const line = (spans: any[]) => ({ spans, x0: Math.min(...spans.map((s) => s.x0)), x1: Math.max(...spans.map((s) => s.x1)), top: Math.min(...spans.map((s) => s.top)), bottom: Math.max(...spans.map((s) => s.bottom)), baseline: spans[spans.length - 1].baseline, size: spans[spans.length - 1].size });
  // "T" 的基线与第二行正文对齐，被并进第二行："T rapid disintegration…"
  const l1 = line([sp("HE open access transmission regime is spearheading the", 60, 290, 410, 10)]);
  const l2 = line([sp("T", 40, 57, 422, 30), sp("rapid disintegration of the well-entrenched vertically inte-", 60, 290, 422, 10)]);
  const l3 = line([sp("grated structure of the electric power industry. The entry of a", 40, 290, 434, 10)]);
  const caps = detectDropCaps([l1, l2, l3] as any, { bodySize: 10, bodyBase: "TIMES", bodyIsTeX: false });
  eq(caps.length, 1, "应识别出首字下沉");
  assert(caps[0].rest && caps[0].rest.spans.length === 1 && caps[0].rest.spans[0].text.startsWith("rapid"), "其余正文应放回原行");

  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  for (const mode of ["exact", "flow"] as const) {
    const { data } = await pdfToDocx(await fixture("type3-math.pdf"), { mode });
    const xml = new ZipPackage(data).readText("word/document.xml");
    const title = (xml.match(/<w:p [^>]*>(?:(?!<\/w:p>)[\s\S])*?A Physical-Flow-Based Approach(?:(?!<\/w:p>)[\s\S])*?<\/w:p>/) ?? [""])[0];
    assert(/<w:jc w:val="center"\/>/.test(title), `${mode}：两行居中的标题应居中（版心被页码撑宽也不影响）`);
    // 参考文献编号 "[2]" 与正文之间是制表符（悬挂缩进的列表）：编号与破折号之间可以隔着制表符所在的 run
    assert(/\[2\](\s|<[^>]+>)*——/.test(xml.replace(/<w:tab\/>/g, " ")), `${mode}：画成短横线的破折号应还原为 "——"`);
  }
});

await test("合同签字页：左右并排的签字标签、无框表头不当成双栏；描边的小方框还原为 ☐ / ☒；比表头文字长的填写线不当成下划线；两行页脚、主动换页、连着的填写线（可编辑排版）", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("signature.pdf");
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    eq(report.textCoverage, 1, `${mode}：文字完整性，缺失：${report.missing}`);
    eq(report.columnPages, 0, `${mode}：签字区、表头不应被当成双栏`);
    const xml = new ZipPackage(data).readText("word/document.xml");
    const paras = (xml.match(/<w:p [^>]*>[\s\S]*?<\/w:p>/g) ?? []).map((p) => p.replace(/<w:tab\/>/g, "\t").replace(/<[^>]+>/g, ""));
    // 左右两个签字标签在同一段里，用制表位定位（误判成分栏时左侧标签被挤进只有编号宽的左栏，折成好几行）
    for (const pair of ["(Signature)\t(Signature)", "(Printed Name)\t(Printed Name)", "(Title)\t(Date Signed)"]) {
      assert(paras.some((t) => t.replace(/^\t/, "") === pair), `${mode}：签字标签 ${pair} 应在同一行：${paras.join(" | ")}`);
    }
    // 复选框：3 个空框、1 个打了叉的框，与选项文字同段；字体与 Word 的复选框控件相同；方框的竖边不再单独画出（"| |"）
    eq((xml.match(/☐/g) ?? []).length, 3, `${mode}：空复选框个数`);
    eq((xml.match(/☒/g) ?? []).length, 1, `${mode}：已勾选的复选框个数`);
    assert(paras.some((t) => /^\t?☒\tNo prior works\.$/.test(t)) && paras.filter((t) => /^\t?☐\tAdditional sheets attached\.$/.test(t)).length === 2, `${mode}：复选框应与选项文字在同一段：${paras.join(" | ")}`);
    assert(/<w:rFonts w:ascii="MS Gothic"[^>]*\/>(?:(?!<\/w:r>)[\s\S])*☐/.test(xml), `${mode}：复选框应使用 MS Gothic`);
    // 表头下的填写线比表头文字长：是线，不是下划线（否则伸出文字的部分丢失，表头前的制表符也会带上下划线）；
    // 框住字母的方框，底边也不是字母的下划线
    assert(!xml.includes("<w:u "), `${mode}：表头、框内字母不应带下划线`);
    assert(paras.some((t) => t === "See Exhibit A"), `${mode}：框里的字母是正文`);
    // 逐页保留：线条 = 签字线 6 + 分隔线 1 + 填写行 3 + 表格填写线 12 + 框住字母的方框 4 条边；
    // 竖线只有那个方框的两条边（复选框的竖边不再单独留下，"| |"）
    if (mode === "exact") {
      eq((xml.match(/name="直线 /g) ?? []).length, 26, "逐页保留：线条数");
      eq((xml.match(/<wp:extent cx="0" /g) ?? []).length, 2, "逐页保留：竖线数");
    }
    // 紧挨着的两行页脚（"Consulting Agreement" / "Page N"）：是页脚，不留在正文里
    // （逐页保留：页面绝对坐标的文本框；可编辑排版：真正的页脚，正文里不再夹着页脚和它上方的大段空白）
    const pkg = new ZipPackage(data);
    assert(!xml.replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, "").includes("Consulting Agreement"), `${mode}：页脚不应留在正文里`);
    if (mode === "flow") {
      assert(pkg.names().some((n) => /^word\/footer\d*\.xml$/.test(n) && pkg.readText(n).includes("Consulting Agreement")), "可编辑排版：页脚应写进页脚部件");
      // 原文在 "[Signatures to follow on next page]" 之后主动换页：保留分页符，签字页不被提到上一页
      const brk = xml.indexOf('w:val="PageStart"');
      assert(brk > xml.indexOf("[Signatures to follow on next page]") && brk < xml.indexOf("This Agreement takes effect"), "可编辑排版：签字页之前应保留分页符");
      eq((xml.match(/w:val="PageStart"/g) ?? []).length, 1, "可编辑排版：只在主动换页处分页");
      // 连着的三条相同的填写线（段落下边框）：相邻两段边框、缩进都相同会被 Word / LibreOffice 并成一条，中间要隔开
      const blocks = (xml.match(/<w:p [^>]*>[\s\S]*?<\/w:p>/g) ?? []).map((p) => ({ bdr: p.includes("<w:pBdr>"), ind: p.match(/<w:ind [^>]*\/>/)?.[0] ?? "" }));
      assert(!blocks.some((b, i) => i > 0 && b.bdr && blocks[i - 1].bdr && b.ind === blocks[i - 1].ind), "可编辑排版：相同的填写线不应相邻（会被合并成一条）");
      const sameInd = new Map<string, number>();
      for (const b of blocks) if (b.bdr) sameInd.set(b.ind, (sameInd.get(b.ind) ?? 0) + 1);
      assert([...sameInd.values()].some((n) => n >= 3), "可编辑排版：三条相同的填写线都应保留");
    }
  }
});

await test("中文合同（律所草稿）：1.5 倍行距的条款合成一段、多级编号悬挂缩进；高亮的方括号占位符是可编辑文字；紧贴正文的左右两行页脚；跨页条款", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("contract-cn.pdf");
  const truth: string[] = JSON.parse(await fs.readFile(path.join(here, "fixtures", "contract-cn.truth.json"), "utf8"));
  const norm = (s: string) => s.replace(/[\s\u3000\u00a0]/g, "");
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    eq(report.textCoverage, 1, `${mode}：文字完整性，缺失：${report.missing}`);
    // 占位符背后的高亮矩形不是图形：不截成图片
    eq(report.images + report.figures, 0, `${mode}：占位符不应变成图片`);
    const pkg = new ZipPackage(data);
    const xml = pkg.readText("word/document.xml");
    assert(!xml.includes("<pic:pic>"), `${mode}：文档里不应有图片`);
    const body = xml.replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, "");
    const paras = (body.match(/<w:p [^>]*>[\s\S]*?<\/w:p>/g) ?? []).map((p) => norm(p.replace(/<[^>]+>/g, ""))).filter(Boolean);
    // 条款完整：每个条款恰好是一段。逐页保留模式每页独立，跨页的条款（1.5 跨第 1、2 页，第 2、3 页之间还有一条）按页分成两段
    const left = new Map<string, number>();
    for (const p of paras) left.set(p, (left.get(p) ?? 0) + 1);
    const split = truth.filter((t) => { const k = norm(t), n = left.get(k) ?? 0; if (n) left.set(k, n - 1); return !n; });
    assert(split.length <= (mode === "flow" ? 0 : 2), `${mode}：${split.length} 个条款被切开：${split.map((t) => t.slice(0, 12)).join(" | ")}`);
    // 占位符是文字（个数与原文一致），并保留黄色突出显示
    const all = paras.join("");
    for (const ph of ["[30日]", "[]", "[●]"]) eq(all.split(ph).length - 1, truth.join("").replace(/\s/g, "").split(ph).length - 1, `${mode}：占位符 ${ph} 的个数`);
    assert((xml.match(/<w:highlight w:val="yellow"\/>/g) ?? []).length >= 8, `${mode}：占位符应保留黄色突出显示`);
    // 两行页脚（左 "保密文件 · 律师工作草稿"、右 "第 N 页 / 共 3 页"）紧挨着正文末行：是页脚，不留在正文里、不截断跨页的条款
    assert(!paras.some((p) => p.includes("保密文件") || /第\d页\/共3页/.test(p)), `${mode}：页脚不应留在正文里`);
    if (mode === "flow") {
      const foot = pkg.names().filter((n) => /^word\/footer\d*\.xml$/.test(n)).map((n) => pkg.readText(n)).find((t) => t.includes("保密文件")) ?? "";
      assert(foot, "可编辑排版：页脚应写进页脚部件");
      // "第 N 页 / 共 3 页"：页码与总页数都是域，重新分页、增删内容后仍然正确
      assert(/instr=" PAGE "/.test(foot) && /instr=" NUMPAGES "/.test(foot), "可编辑排版：页脚的页码、总页数应为 PAGE / NUMPAGES 域");
      // 悬挂缩进：编号后是制表符，续行与正文对齐
      const p11 = (xml.match(/<w:p [^>]*>[\s\S]*?<\/w:p>/g) ?? []).find((p) => />1\.1<\/w:t>/.test(p)) ?? "";
      assert(/w:hanging="\d+"/.test(p11) && p11.includes("<w:tab/>"), "可编辑排版：条款 1.1 应为悬挂缩进、编号后接制表符");
    }
  }
});
await test("日文专利说明书：编号在左边距、首行空一字的段落合成一段；满行左右留白与版心相近时不当成居中", async () => {
  // 2026-11-26 WO2017038541A1：每段首行单独成段（全书 169 段），余下的行居中（57 段），译文换行后整段居中
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("patent-para.pdf");
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    eq(report.textCoverage, 1, `${mode}：文字完整性，缺失：${report.missing}`);
    const xml = new ZipPackage(data).readText("word/document.xml").replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, "");
    const paras = (xml.match(/<w:p [^>]*>[\s\S]*?<\/w:p>/g) ?? []).map((p) => ({ xml: p, text: p.replace(/<[^>]+>/g, "").replace(/\s/g, "") }));
    for (const [label, end] of [["[0006]", "映像処理装置である。"], ["[0007]", "出力画像フレームを出力する。"], ["[0008]", "効果であってもよい。"]]) {
      const p = paras.find((x) => x.text.startsWith(label));
      assert(p && p.text.endsWith(end), `${mode}：${label} 应为一整段：${p?.text.slice(0, 30)}`);
      assert(!/<w:jc w:val="center"\/>/.test(p!.xml), `${mode}：${label} 不应居中`);
    }
    assert(!paras.some((x) => x.text.length > 40 && /<w:jc w:val="center"\/>/.test(x.xml)), `${mode}：正文段落不应居中`);
  }
});


await test("页眉页脚只收 Word 能逐页再现的行：页首的条款标题、附件标题留在正文；页眉里的版本号不写成页码域；Bates 号不写成固定号码", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const norm = (s: string) => s.replace(/[\s\u3000\u00a0]/g, "");
  const parts = (pkg: InstanceType<typeof ZipPackage>, re: RegExp) => pkg.names().filter((n) => re.test(n)).map((n) => pkg.readText(n));
  const textOf = (xml: string) => norm(xml.replace(/<w:instrText[^>]*>[^<]*<\/w:instrText>/g, "").replace(/<[^>]+>/g, ""));
  // 第 2、3 页页首 "第4条"、"第5条"，第 4–6 页页首 "附件1"–"附件3"：数字逐页加一，但只在一页出现，是正文
  {
    const { data, report } = await pdfToDocx(await fixture("furniture-cn.pdf"), { mode: "flow" });
    eq(report.textCoverage, 1, `文字完整性，缺失：${report.missing}`);
    eq(report.notes.length, 0, `不应有页眉页脚说明：${report.notes.join(" | ")}`);
    const pkg = new ZipPackage(data);
    const paras = (pkg.readText("word/document.xml").match(/<w:p [^>]*>[\s\S]*?<\/w:p>/g) ?? []).map(textOf);
    for (const h of ["第4条", "第5条", "附件1", "附件2", "附件3"]) eq(paras.filter((p) => p === h).length, 1, `正文里应有单独成段的 "${h}"`);
    const heads = parts(pkg, /^word\/header\d*\.xml$/), feet = parts(pkg, /^word\/footer\d*\.xml$/);
    assert(heads.length && heads.every((h) => !/第\d条|附件/.test(textOf(h))), `页眉里不应有条款或附件标题：${heads.map(textOf).join(" | ")}`);
    // "第3版" 是版本号：恰好等于第 3 页的页码，也不写成 PAGE 域
    assert(heads.some((h) => textOf(h).includes("设备采购合同（第3版）")) && heads.every((h) => !/instr=" ?PAGE/.test(h)), "页眉应原样是 设备采购合同（第3版），不含页码域");
    assert(feet.some((f) => /instr=" PAGE "/.test(f) && /instr=" NUMPAGES "/.test(f)), "页脚的页码、总页数应为 PAGE / NUMPAGES 域");
  }
  // Bates 号逐页加一、却不是页码：Word 页脚只能写一个固定号码——不写进页脚、不回正文，notes 里说明
  {
    const { data, report } = await pdfToDocx(await fixture("bates.pdf"), { mode: "flow" });
    eq(report.textCoverage, 1, `文字完整性，缺失：${report.missing}`);
    const pkg = new ZipPackage(data);
    assert(!textOf(pkg.readText("word/document.xml")).includes("ABC000"), "Bates 号不应回到正文");
    assert(parts(pkg, /^word\/(header|footer)\d*\.xml$/).every((x) => !textOf(x).includes("ABC000")), "Bates 号不应写成固定号码的页脚");
    assert(parts(pkg, /^word\/header\d*\.xml$/).some((h) => textOf(h).includes("ProductionVolume1")), "页眉应保留");
    assert(report.notes.some((n) => n.includes("ABC0001234") && n.includes("没有写进页脚")), `notes 应说明 Bates 号没有写进页脚：${report.notes.join(" | ")}`);
  }
});

await test("页眉页脚取舍（settleFurniture）：另一节的页眉三页以上不回正文并说明、两页时留在正文；完整性校验只认 Word 实际显示的页眉页脚", async () => {
  const { settleFurniture } = await import("../src/services/pdfConvert/furniture.js");
  const line = (text: string, top: number) => ({ spans: [{ text, x0: 72, x1: 72 + 5 * text.length, size: 9 }], x0: 72, x1: 72 + 5 * text.length, top, bottom: top + 9, baseline: top + 7, size: 9 }) as any;
  const doc = (n: number, sched: number[]) => Array.from({ length: n }, (_, i) => [
    line(sched.includes(i) ? "Schedule 1 — Pricing" : "Master Services Agreement", 30),
    line(`Page ${i + 1}`, 780),
  ]);
  const three = settleFurniture(doc(8, [5, 6, 7]), Array(8).fill(396), [1, 2, 3, 4, 5, 6, 7, 8]);
  eq(three.hidden.flat().map((l: any) => l.spans[0].text).join("|"), "Schedule 1 — Pricing|Schedule 1 — Pricing|Schedule 1 — Pricing", "另一节的页眉（三页）：写不进去，不回正文");
  assert(three.notes.length === 1 && three.notes[0].includes("第 6–8 页的页眉"), `应说明第 6–8 页的页眉没有写进去：${three.notes.join(" | ")}`);
  eq(three.keep.flat().length, 8 + 5, "其余页的页眉与全部页码写进页眉页脚");
  eq([...three.pageNumberLines].length, 8, "只有页码行带页码位");
  const two = settleFurniture(doc(8, [6, 7]), Array(8).fill(396), [1, 2, 3, 4, 5, 6, 7, 8]);
  eq(two.hidden.flat().length, 0, "只有两页的不同页眉：证据不足，留在正文");
  eq(two.keep.flat().length, 6 + 8, "两页的不同页眉既不写进页眉，也不隐藏");
  eq(two.notes.length, 0, "留在正文的不需要说明");
});

await test("扫描件：整页扫描图按页面坐标铺满原页（不再 3 页变 6 页）；OCR 隐藏文字层不转成正文；上下两条拼成的整页", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("scan-letter.pdf");
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    const xml = new ZipPackage(data).readText("word/document.xml");
    eq((xml.match(/<wp:inline/g) ?? []).length, 0, `${mode}：整页扫描图不应作为行内图片（比版心高，会被挤到下一页）`);
    eq((xml.match(/<pic:pic>/g) ?? []).length, 4, `${mode}：4 张扫描图（第 3 页上下两条）都保留`);
    eq((xml.match(/<wp:positionV relativeFrom="page">/g) ?? []).length, 4, `${mode}：扫描图按页面坐标定位`);
    // 第 2、3 页各从新的一页开始（可编辑排版下扫描页没有文字流，不强制分页会叠在同一页上）
    eq((xml.match(/w:val="PageStart"/g) ?? []).length, 2, `${mode}：每页扫描图各占一页`);
    // OCR 识别层看不见：不转成正文（否则与图里的字重叠成两层）
    eq((xml.match(/<w:t(?: [^>]*)?>[^<]*<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, "")).join("").trim(), "", `${mode}：OCR 识别层不应转成正文`);
    assert(report.notes.some((n) => n.includes("OCR")), `${mode}：报告应说明 OCR 识别层未转换：${report.notes.join(" | ")}`);
  }
});

await test("扫描件首页（看得见的 OCR 文字层）：著录项目的两栏不被栏内空隙、网格对齐的代码清单搅乱；大号公开号不吞并两侧小字；与左栏同高、跨过栏间的徽标碎字按原位置成文本框；OCR 标点字框压住下一个字、同字号的字框首尾相压都不拆行", async () => {
  const { buildLines, detectGutter, buildDocModel } = await import("../src/services/pdfConvert/layout.js");
  // OCR 文字的字框偏高（上沿约一个字号）
  const sp = (text: string, x0: number, x1: number, bl: number, size: number) => ({ text, x0, x1, top: bl - size, bottom: bl + 0.27 * size, baseline: bl, size, font: "MS-Mincho", bold: false, italic: false, color: "000000" });
  const text = (p: any) => p.runs.map((r: any) => (r.tab ? "\t" : r.br ? "\n" : r.text)).join("");

  // 标点的字框压住下一个字（"（" 压在 "S" 上、"：" 压在 "frame" 上）仍是同一行：拆成两行时 Word 里只能一上一下，
  // 后面的内容整块下移；同一个标点叠在自己的副本上（重复绘制的文字层）仍要拆开
  eq(buildLines([sp("ステップ", 115, 160, 605, 10), sp("（", 165.2, 175.4, 605, 10), sp("S", 171.7, 178.5, 605, 10), sp("1 0 8", 185.4, 213.6, 605, 10), sp("）", 215, 225, 605, 10)] as any).length, 1, "（S108）应在同一行");
  eq(buildLines([sp("input image", 335.5, 375, 616, 6.5), sp("：", 381, 389.3, 616, 6.5), sp("frame so that the subject", 381.6, 470, 616, 6.5)] as any).length, 1, "input image ：frame … 应在同一行");
  // 识别字框偏宽："肯" 的字框伸进后面的 "巨" 3pt（重叠超过 "巨" 宽度的 0.3），字号相同、"巨" 伸出 "肯" 的右端：同一行接着写
  eq(buildLines([sp("護が可肯", 339.6, 381.4, 326.9, 8.5), sp("巨", 378.2, 386.6, 326.9, 8.5), sp("）", 384, 392.4, 326.9, 8.5), sp("：", 387.6, 396, 326.9, 8.5), sp("ARIPO", 392.6, 412.9, 327.9, 6.5)] as any).length, 1, "護が可肯巨）：ARIPO 应在同一行");
  const dup = buildLines([sp("abc", 50, 70, 100, 10), sp("abc", 50.2, 70.2, 100, 10), sp("，", 70, 76, 100, 10), sp("，", 70.2, 76.2, 100, 10)] as any);
  assert(dup.length === 2 && dup.every((l) => l.spans.filter((s) => s.text === "，").length === 1), `重复绘制的两层文字各成一行、各带一个逗号：${dup.map((l) => l.spans.map((s) => s.text).join("")).join(" | ")}`);

  // 栏间距：右栏是按网格对齐的国家代码清单（第一个代码与后面的代码之间连成一条竖向空白，两侧都有文字的行比真正的
  // 栏间距还多），左右两栏基线不对齐。真正的栏间距只被个别行跨过；网格空白则被每一个标题行跨过、且左侧只有一个代码
  const codes = "AE AG AL AM AO AT AU AZ BA BB BG BH BN BR BW BY BZ CA CH CL CN CO CR CU CZ DE DK DM DO DZ EC EE EG ES FI GB GD GE".split(" ");
  const gs: any[] = [];
  for (let i = 0; i < 10; i++) gs.push(sp(`(${21 + i})`, 74.2, 90, 160 + 16.3 * i, 6.5), sp("国際出願番号：", 96, 160, 160 + 16.3 * i, 8.5), sp("PCT/JP2099/012345", 240, 309.6, 160 + 16.3 * i, 6.5));
  for (let i = 0, c = 0; i < 24; i++) {
    const bl = 164.5 + 10.2 * i;
    if (i % 6 === 0) gs.push(sp(`(8${i % 10})`, 318.5, 336, bl, 6.5), sp("指定国（表示のない限り、全ての種類の国内保", 340, 552, bl, 8.5));
    else for (let k = 0; k < 12; k++) gs.push(sp(codes[c++ % codes.length] + ",", 339 + 18 * k, 350 + 18 * k, bl, 6.5));
  }
  const g = detectGutter(buildLines(gs), { x0: 74.2, x1: 552 });
  assert(g && Math.abs(g.x - 314) < 3, `栏间距应在两栏之间（x≈314），实际：${JSON.stringify(g)}`);

  // 整页：页首左栏两行小字、右栏大号公开号（纵跨左边两行）；徽标下的 "W 画"（栏间左侧）与 "P O | P C T"（跨过栏间距）
  // 与左栏的日期同高；下面是左右两栏的著录项目。正文行从 x = 72 起，标签行从 74.2 起（编号前有 2pt 的缩进）
  const spans: any[] = [
    sp("(43)", 128.2, 143, 116.6, 8.5), sp("国際公開日", 147, 197.3, 116.6, 8.5),
    sp("2099", 95.5, 120, 128.9, 9.5), sp("年", 124, 133.5, 128.9, 9.5), sp("3", 137, 142, 128.9, 9.5), sp("月", 146, 155.5, 128.9, 9.5), sp("日", 170, 179.5, 128.9, 9.5), sp("（09.03.2099)", 183, 226.4, 128.9, 9.5),
    sp("(10)", 406.8, 422, 109, 8.5), sp("国際公開番号", 426, 484.6, 109, 8.5), sp("W O 2099/012345 A 1", 376.1, 517.1, 125.5, 14),
    sp("W", 251.8, 258.4, 134.6, 8.5), sp("画", 262.6, 275.8, 134.6, 8.5), sp("P", 272.9, 279.6, 134.6, 9.5), sp("O", 282.5, 289.5, 134.6, 9.5), sp("|", 296, 298, 134.6, 9.5), sp("P C T", 305.3, 331.9, 134.6, 9.5),
  ];
  for (let i = 0; i < 12; i++) spans.push(sp(`(${21 + i})`, 74.2, 89, 161.1 + 16.4 * i, 6.5), sp("国際出願番号：", 96, 160, 161.1 + 16.4 * i, 8.5), sp("PCT/JP2099/012345", 240, 309.6, 161.1 + 16.4 * i, 6.5));
  for (let i = 0; i < 18; i++) spans.push(...(i % 6 === 0 ? [sp(`(7${i % 10})`, 318.5, 334, 160.6 + 10.3 * i, 6.5)] : []), sp("東京都新宿区西新宿 7 丁目 5 番 25 号 西新宿木村屋ビル 9 階", 339.4, 552.7, 160.6 + 10.3 * i, 8.5));
  // 右栏一行里 OCR 多认出的一个字，与 "区" 叠在一起（同一高度、不同的行）
  spans.push(sp("巨", 405, 413, 160.6 + 10.3 * 3 + 0.4, 8.5));
  for (let i = 0; i < 7; i++) spans.push(sp("東京都港区港南 1 丁目 7 番 1 号 ソニー株式会社内 Tokyo (JP).", 72, 300, 365 + 10.2 * i, 8.5));
  const page = { index: 0, width: 595, height: 842, spans, segs: [], fills: [], images: [], vectorShapes: 0, paths: [], masks: [], rotatedText: 0 };
  const model = buildDocModel([page as any], { mode: "exact" });
  eq(model.stats.columnPages, 1, "著录项目应识别为两栏");
  const paras = model.blocks.filter((b: any) => b.kind === "p") as any[];
  const flow = paras.map(text);
  const boxes = paras.flatMap((p) => (p.textBoxes ?? []).map((t: any) => text(t.para)));
  assert(flow.includes("(43) 国際公開日") && flow.includes("W O 2099/012345 A 1"), `大号公开号与左边的小字各自成行：${flow.slice(0, 8).join(" | ")}`);
  for (let i = 21; i <= 32; i++) assert(flow.some((t) => t.includes(`(${i})`) && t.includes("国際出願番号：") && t.includes("PCT/JP2099/012345")), `(${i}) 的标签与值在左栏同一段：${flow.filter((t) => t.includes(`(${i})`)).join(" | ")}`);
  assert(!flow.some((t) => t.includes("PCT/JP") && t.includes("東京都新宿区")), "左栏的值不应混进右栏");
  // 与左栏同高的碎字按原位置成文本框；排进文字流只能一前一后，后面的两栏整块下移，压到底图里的横线上
  assert(boxes.includes("W 画") && boxes.includes("P O | P C T") && !flow.some((t) => /画|P C T/.test(t)), `徽标碎字应是文本框：框 ${boxes.join(" | ")}；正文 ${flow.filter((t) => /画|P C T/.test(t)).join(" | ")}`);
  assert(boxes.includes("巨") && !flow.some((t) => t.includes("巨")), `栏内与正文行叠在一起的碎字应是文本框：框 ${boxes.join(" | ")}`);
  // 编号 6.5 pt、标签 8.5 pt 混排的单行：行高按最大的字号，不能写成"最小值"行距（排版时按字体实际高度撑开、逐行下移）
  for (const p of paras.filter((p) => !p.tiny && p.runs.length && !p.runs.some((r: any) => r.br))) {
    const big = Math.max(...p.runs.filter((r: any) => !r.tab && r.text?.trim()).map((r: any) => r.size ?? 0));
    assert(big <= 1.08 * p.lineHeight, `单行段落的行高放得下最大的字：${JSON.stringify(text(p))} 行高 ${p.lineHeight} 字号 ${big}`);
  }
  // 编号行（单行、编号后接制表符）：缩进改写成制表位后，编号后的制表位也要保留，否则 "国際出願番号：" 跳到行尾的右对齐制表位上
  for (const p of paras.filter((p) => text(p).includes("国際出願番号：") && !text(p).includes("\n") && p.indLeft === 0 && p.firstLine === 0)) {
    const tabRuns = p.runs.filter((r: any) => r.tab).length;
    assert(tabRuns <= p.tabs.length, `每个制表符都有制表位：${JSON.stringify(text(p))} 制表位 ${JSON.stringify(p.tabs)}`);
  }
});

// ---------------------------------------------------------------------------
console.log("\n旧版 Word（.doc）");
// ---------------------------------------------------------------------------

const legacyDoc = await fixture("contract-features-cn.doc");
/** 粗略的良构检查：标签成对、嵌套正确 */
function wellFormed(xml: string): string | null {
  const stack: string[] = [];
  for (const m of xml.replace(/<\?[\s\S]*?\?>|<!--[\s\S]*?-->/g, "").matchAll(/<(\/?)([\w:.-]+)(?:\s[^>]*?)?(\/?)>/g)) {
    if (m[3]) continue;
    if (!m[1]) stack.push(m[2]);
    else if (stack.pop() !== m[2]) return `</${m[2]}> 不匹配`;
  }
  return stack.length ? `<${stack[stack.length - 1]}> 未闭合` : null;
}

await test(".doc 内置引擎：正文文字一字不差；自动编号、表格合并与底纹、脚注、批注、修订、行内 / 浮动图片、页眉页脚域、横向第二节都转成 Word 原生结构", async () => {
  const { docToDocx } = await import("../src/services/docConvert/index.js");
  const { data, report } = await docToDocx(legacyDoc, { engine: "builtin" });
  eq(report.engine, "builtin", "引擎");
  assert(report.chars > 1000 && report.written === report.chars, `文字完整性：${report.written}/${report.chars}`);
  eq(report.notes.join("；"), "", "不应有未转换的内容");
  const pkg = new ZipPackage(data);
  for (const n of pkg.names().filter((x) => /\.(xml|rels)$/.test(x))) {
    const bad = wellFormed(pkg.readText(n));
    assert(!bad, `${n} 不是良构的 XML：${bad}`);
  }
  const xml = docXml(data);
  const text = docText(data);
  for (const t of ["设备采购合同", "合同总价款为人民币[ ]元（大写：[ ]）", "本合同一式肆份，甲乙双方各执贰份，具有同等法律效力。", "附件二：交货进度表（横向页面）", "三坐标测量机"]) {
    assert(text.includes(t), `正文应包含「${t}」`);
  }
  // 自动编号：第一条 / 1.1 / (a)，仍是 Word 编号（不是写死的文字）
  const numbering = pkg.readText("word/numbering.xml");
  for (const lvl of ["第%1条", "%1.%2", "(%3)"]) assert(numbering.includes(`<w:lvlText w:val="${lvl}"/>`), `编号格式 ${lvl}`);
  assert(count(xml, "<w:numPr>") >= 30, `编号段落：${count(xml, "<w:numPr>")}`);
  assert(!/>第[一二三四五六]条</.test(xml), "条款编号不应写成文字");
  // 黄色高亮的方括号占位符
  eq(count(xml, '<w:highlight w:val="yellow"/>'), 2, "占位符高亮");
  // 表格：表头底纹、合计行横向合并、纵向合并
  eq(count(xml, "<w:tbl>"), 2, "表格个数");
  eq(count(xml, 'w:fill="D9D9D9"'), 4, "表头底纹");
  assert(xml.includes('<w:gridSpan w:val="3"/>'), "合计行横向合并三列");
  assert(xml.includes('<w:vMerge w:val="restart"/>') && /<w:vMerge\/>/.test(xml), "纵向合并");
  // 脚注、批注、修订
  assert(pkg.readText("word/footnotes.xml").includes("含增值税，税率按开票时适用的法定税率计算。"), "脚注内容");
  eq(count(xml, "<w:footnoteReference "), 1, "脚注引用");
  const comments = pkg.readText("word/comments.xml");
  assert(comments.includes("请客户确认份数。") && comments.includes('w:author="李律师"'), "批注内容与作者");
  assert(xml.includes("<w:commentRangeStart ") && xml.includes("<w:commentReference "), "批注范围");
  assert(/<w:del [^>]*w:author="张律师"[^>]*>[\s\S]*?<w:delText[^>]*>有效期一年。<\/w:delText>/.test(xml), "删除修订");
  assert(/<w:ins [^>]*w:author="张律师"[^>]*>[\s\S]*?有效期至双方义务履行完毕之日止。/.test(xml), "插入修订");
  // 图片：行内一张，浮动（盖章，压在文字上）一张
  eq(count(xml, "<pic:pic"), 2, "图片个数");
  eq(count(xml, "<wp:inline"), 1, "行内图片");
  eq(count(xml, "<wp:anchor "), 1, "浮动图片");
  assert(/<wp:anchor [^>]*behindDoc="0"[\s\S]*?<wp:wrapNone\/>/.test(xml), "盖章浮于文字上方、不绕排");
  // 页眉（下边框）与页脚（第 PAGE 页 共 NUMPAGES 页）
  const parts = pkg.names();
  const header = parts.filter((n) => /^word\/header\d+\.xml$/.test(n)).map((n) => pkg.readText(n)).find((t) => t.includes("北京某某律师事务所")) ?? "";
  assert(header && /<w:pBdr>.*<w:bottom w:val="single"/.test(header), "页眉文字与下边框");
  const footer = parts.filter((n) => /^word\/footer\d+\.xml$/.test(n)).map((n) => pkg.readText(n)).find((t) => t.includes(" PAGE ")) ?? "";
  assert(footer.includes(" NUMPAGES "), "页脚的页码与总页数是域");
  // 两节：第二节横向
  eq(count(xml, "<w:sectPr"), 2, "节数");
  assert(/<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"\/>/.test(xml), `第二节横向 A4：${xml.match(/<w:pgSz [^>]*>/g)}`);
  // 中文字体；语言标记与原文一致（影响中文断行，与原文不同会导致换行位置、页数变化）
  assert(xml.includes('w:eastAsia="宋体"') && pkg.readText("word/styles.xml").includes("宋体"), "中文字体");
  assert(/<w:lang w:val="en-US" w:eastAsia="en-US"/.test(xml + pkg.readText("word/styles.xml")), "语言标记");
});

await test("上传 .doc：自动转换为 Word 会话，上传的原件逐字节保留；编辑、保真校验、回滚、重新加载与普通 Word 一致", async () => {
  const prev = process.env.DOC_ENGINE;
  process.env.DOC_ENGINE = "builtin";
  try {
    const s = await Session.create(legacyDoc, "设备采购合同.doc", { mode: "bypassPermissions", trackChanges: false, author: "测试" });
    eq(s.meta.format, "docx", "会话格式");
    eq(s.meta.filename, "设备采购合同.docx", "文件名");
    eq(s.meta.sourceFile, "设备采购合同.doc", "原文件名");
    eq(s.meta.sourceExt, "doc", "原件格式");
    eq(s.meta.origin?.engine, "builtin", "转换引擎");
    eq(s.meta.origin?.coverage, 1, "文字完整性");
    assert(/Word 97-2003/.test(s.meta.origin!.report) && s.meta.origin!.report.includes("文字完整性 100.0%"), `转换报告：${s.meta.origin!.report}`);
    assert(s.meta.versions[0].label.includes("设备采购合同.doc"), "v0 标注来源");
    const up = await s.uploaded();
    eq(up.ext, "doc", "原始文件扩展名");
    eq(up.filename, "设备采购合同.doc", "原始文件名");
    assert(up.data.equals(legacyDoc), "上传的 .doc 应逐字节保留");
    // 模型知道文件来源
    const { buildTurnReminder } = await import("../src/context.js");
    assert(buildTurnReminder(s).includes("旧版 Word 97-2003"), "当轮提醒应说明文件由 .doc 转换而来");
    // 编辑：与普通 .docx 一样，未修改的部件保持不变
    s.doc.replaceText({ oldText: "本合同一式肆份", newText: "本合同一式陆份" }, O(true));
    const fid = s.doc.fidelity(await s.original());
    assert(fid.ok, `保真校验：${fid.problems.join("；")}`);
    assert(fid.modifiedParts.every((p) => p.name === "word/document.xml"), `只应改动正文：${fid.modifiedParts.map((p) => p.name)}`);
    await s.commit("改份数", []);
    const re = await Session.load(s.id);
    assert(docText(re.current()).includes("本合同一式陆份"), "重新加载后保留修改");
    assert((await re.uploaded()).data.equals(legacyDoc), "重新加载后原件仍可下载");
    await re.rollback(0);
    assert(docText(re.current()).includes("本合同一式肆份"), "回滚到转换结果");
    eq(re.meta.format, "docx", "回滚后仍是 Word");
  } finally {
    if (prev === undefined) delete process.env.DOC_ENGINE; else process.env.DOC_ENGINE = prev;
  }
});

await test(".doc 异常情况：加密、Word 6 / 95、不是 Word 的文件给出明确提示；扩展名写错的 .docx 直接打开；有 LibreOffice 时可导出 .doc", async () => {
  const { convertUploadedDoc, DocFileError } = await import("../src/services/docConvert/index.js");
  const rejects = async (fn: () => Promise<unknown>, re: RegExp, what: string) => {
    let err: any;
    try { await fn(); } catch (e) { err = e; }
    assert(err instanceof DocFileError && re.test(err.message), `${what}：${err?.message ?? "没有报错"}`);
  };
  // FIB 在 WordDocument 流开头（扇区边界上）
  let fib = -1;
  for (let o = 512; o + 12 < legacyDoc.length; o += 512) if (legacyDoc.readUInt16LE(o) === 0xa5ec && legacyDoc.readUInt16LE(o + 2) >= 0xc1) { fib = o; break; }
  assert(fib > 0, "应找到 FIB");
  const encrypted = Buffer.from(legacyDoc);
  encrypted.writeUInt16LE(encrypted.readUInt16LE(fib + 0x0a) | 0x0100, fib + 0x0a);
  await rejects(() => convertUploadedDoc(encrypted, "a.doc", { engine: "builtin" }), /密码/, "加密文档");
  const word95 = Buffer.from(legacyDoc);
  word95.writeUInt16LE(0x65, fib + 2);
  await rejects(() => convertUploadedDoc(word95, "a.doc", { engine: "builtin" }), /Word 6\.0 \/ 95/, "Word 95 文档");
  await rejects(() => convertUploadedDoc(Buffer.from("{\\rtf1\\ansi hello}"), "a.doc", { engine: "builtin" }), /不是 Word 97-2003 文档/, "不是 Word 文件");
  // 其实是 .docx：不转换，原样打开
  const s = await Session.create(sampleDocx, "论文.doc", { mode: "default", trackChanges: false, author: "测试" });
  eq(s.meta.filename, "论文.docx", "按 .docx 打开");
  assert(s.current().equals(sampleDocx), "内容不经转换");
  assert(s.meta.origin!.report.includes("扩展名写成了 .doc"), `报告：${s.meta.origin!.report}`);
  // 导出为 .doc（LibreOffice 另存为 Word 97-2003），导出的文件内置引擎能读回、文字不丢
  const { checkExternalTools, exportDocument } = await import("../src/services/convert.js");
  if ((await checkExternalTools()).soffice) {
    const { docToDocx } = await import("../src/services/docConvert/index.js");
    const src = (await docToDocx(legacyDoc, { engine: "builtin" })).data;
    const out = await exportDocument(src, "docx", "doc");
    eq(out.ext, "doc", "扩展名");
    eq(out.data.readUInt32LE(0), 0xe011cfd0, "导出的是 OLE2 复合文档");
    const back = await docToDocx(out.data, { engine: "builtin" });
    eq(back.report.written, back.report.chars, "导出的 .doc 文字完整");
    assert(docText(back.data).includes("本合同一式肆份"), "导出的 .doc 能读回");
  }
});

await test(".doc 版面细节：图文框（页脚里定位的页码）、东亚排版开关、字体提示、字距调整、兼容性选项与 Word 自己的转换一致", async () => {
  const { paraXml, charXml } = await import("../src/services/docConvert/props.js");
  const { S } = await import("../src/services/docConvert/sprm.js");
  const { readCompat } = await import("../src/services/docConvert/parse.js");
  const sp = (op: number, hex: string) => ({ op, arg: Buffer.from(hex, "hex") });
  // 一份真实合同页脚里的页码段落：右侧定位的图文框，文字环绕（Word 另存为 .docx 的结果是同样的 framePr）
  const ppr = paraXml([sp(S.PDxaAbs, "3e23"), sp(S.PDyaAbs, "6100"), sp(S.PDxaWidth, "b005"), sp(S.PPc, "a0"), sp(S.PWr, "02"),
    sp(S.PFOverflowPunct, "00"), sp(S.PFAdjustRight, "00"), sp(S.PWAlignFont, "0200")], { styleIds: new Map(), numId: () => undefined });
  assert(ppr.includes('<w:framePr w:w="1456" w:wrap="around" w:hAnchor="page" w:vAnchor="text" w:x="9022" w:y="97"/>'), `图文框：${ppr}`);
  assert(/<w:framePr [^>]*\/><w:overflowPunct w:val="0"\/><w:adjustRightInd w:val="0"\/><w:textAlignment w:val="baseline"\/>/.test(ppr), `东亚排版开关与元素顺序：${ppr}`);
  // 对齐方式：XAS / YAS 的负数
  const centered = paraXml([sp(S.PDxaAbs, "fcff"), sp(S.PDyaAbs, "f4ff"), sp(S.PPc, "50")], { styleIds: new Map(), numId: () => undefined });
  assert(centered.includes('w:hAnchor="margin" w:vAnchor="page" w:xAlign="center" w:yAlign="bottom"'), `对齐方式：${centered}`);
  const rpr = charXml([sp(S.CRgFtc0, "0000"), sp(S.CIdctHint, "01"), sp(S.CHpsKern, "0200")], { fonts: ["Times New Roman"], styleIds: new Map(), styleToggle: () => false });
  assert(rpr.includes('<w:rFonts w:ascii="Times New Roman" w:hint="eastAsia"/>') && rpr.includes('<w:kern w:val="2"/>'), `字体提示与字距：${rpr}`);
  // 兼容性选项：同一份合同的 Dop（Word 2007 写的），Word 另存为 .docx 时输出的就是这些开关
  const dop = Buffer.alloc(674);
  dop.writeUInt32LE(0x0010f000, 84); dop.writeUInt32LE(0x0010f000, 508); dop.writeUInt32LE(0xfdfc0008, 512); dop.writeUInt32LE(1, 516);
  eq(readCompat(dop).join(","), "useNormalStyleForList,doNotUseIndentAsNumberingTabStop,useAltKinsokuLineBreakRules,allowSpaceOfSameStyleInTable," +
    "doNotSuppressIndentation,doNotAutofitConstrainedTables,autofitToFirstFixedWidthCell,displayHangulFixedWidth,splitPgBreakAndParaMark," +
    "doNotVertAlignCellWithSp,doNotBreakConstrainedForcedTable,doNotVertAlignInTxbx,useAnsiKerningPairs,cachedColBalance", "兼容性选项");
  dop.writeUInt32LE(0, 508);
  eq(readCompat(dop).length, 0, "copts80 对不上时不读（不是 Word 2000 以后的 Dop）");
});

await test(".doc 形状组合：矩形、带箭头的连接线、自由曲线都转成 Word 的组合图形，组内坐标换算成 EMU", async () => {
  const { docToDocx } = await import("../src/services/docConvert/index.js");
  const { data, report } = await docToDocx(await fixture("shapes-group.doc"), { engine: "builtin" });
  const xml = docXml(data);
  eq(count(xml, "<wpg:wgp>"), 1, "形状组合");
  const group = xml.slice(xml.indexOf("<wpg:wgp>"), xml.indexOf("</wpg:wgp>"));
  eq(count(group, "<wps:wsp>"), 3, "组内三个形状");
  assert(/<a:chOff x="0" y="0"\/><a:chExt cx="(\d+)" cy="(\d+)"\/>/.test(group), "组的坐标系与外框一致（EMU）");
  assert(/<a:custGeom>.*<a:moveTo><a:pt x="0" y="100"\/><\/a:moveTo><a:lnTo><a:pt x="50" y="0"\/><\/a:lnTo><a:lnTo><a:pt x="100" y="100"\/><\/a:lnTo>/.test(group), "自由曲线三角形的路径");
  assert(group.includes('<a:prstGeom prst="line">') && group.includes('<a:tailEnd type="triangle"'), "带箭头的连接线");
  assert(group.includes('<a:srgbClr val="00FF00">'), "填充色");
  assert(report.shapes >= 4 && !report.notes.some((n) => n.includes("未转换")), `报告：${report.shapes} 个图形；${report.notes.join("；")}`);
  for (const t of ["示意图如下。", "图后的正文。"]) assert(docText(data).includes(t), `正文：${t}`);
});

await test("PWB 回归（pwb-cases.py）：左对齐正文不在短行处断段、跨页段落合并；补零的 Bates 号写成页码域；表格竖线两侧的文字不并格；/Rotate 页按文字方向转换；首页带引用号的脚注留在正文", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const plain = (xml: string) => (xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? [])
    .map((p) => p.replace(/<w:instrText[^>]*>[^<]*<\/w:instrText>/g, "").replace(/<w:tab\/>/g, "\t").replace(/<[^>]+>/g, "").replace(/\s+/g, " ").trim()).filter(Boolean);
  const footers = (pkg: InstanceType<typeof ZipPackage>) => pkg.names().filter((n) => /^word\/footer\d*\.xml$/.test(n)).map((n) => pkg.readText(n));
  // 左对齐正文排在留有内边距的文本框里，页眉横线、页脚伸到页边：区域右边界比折行处靠右；第 7 段跨页
  {
    const { data, report } = await pdfToDocx(await fixture("ragged.pdf"), { mode: "flow" });
    eq(report.textCoverage, 1, `文字完整性，缺失：${report.missing}`);
    const pkg = new ZipPackage(data);
    const paras = plain(pkg.readText("word/document.xml"));
    const body = paras.filter((p) => p.length > 200);
    eq(body.length, 12, `12 段正文各成一段：${paras.map((p) => p.slice(-24)).join(" | ")}`);
    assert(body.every((p) => /\.$/.test(p)), "每段都以句号结束（没有在句子中间断开）");
    assert(footers(pkg).some((f) => /ALX<\/w:t>[\s\S]*?00000<\/w:t>[\s\S]*?instr=" PAGE "/.test(f)), "Bates 号写成 ALX00000 + PAGE 域");
    assert(!paras.some((p) => p.includes("ALX00000")), "Bates 号不回正文");
  }
  // 说明列的文字离右边框线很近，pdf.js 把它和日期当作词间空格合成一项
  {
    const { data } = await pdfToDocx(await fixture("cells.pdf"), { mode: "flow" });
    const rows = (docXml(data).match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) ?? []).map((r) => (r.match(/<w:tc[ >][\s\S]*?<\/w:tc>/g) ?? []).map((c) => c.replace(/<[^>]+>/g, "").trim()));
    for (let i = 1; i <= 5; i++) {
      assert(rows.some((r) => r[1] === `Delivery of work package ${i} and acceptance testing` && r[2] === `2027-0${i}-14`), `第 ${i} 行：说明与日期应各在一格：${JSON.stringify(rows[i])}`);
    }
  }
  // 第 2 页带 /Rotate 90：按文字自己的方向读，正文不当成旋转文字丢掉，也不按第一页（横向）的版心判断折行
  {
    const { data, report } = await pdfToDocx(await fixture("rotated.pdf"), { mode: "flow" });
    eq(report.textCoverage, 1, `文字完整性，缺失：${report.missing}`);
    assert(!report.notes.some((n) => n.includes("旋转文字")), `不应有旋转文字未转换：${report.notes.join(" | ")}`);
    eq(plain(docXml(data)).filter((p) => p.length > 200).length, 4, "第 2 页 4 段正文各成一段");
  }
  // 各页页底的脚注都留在本页正文末尾，不只把第一页的移进首页页脚
  {
    const { data } = await pdfToDocx(await fixture("footnotes.pdf"), { mode: "flow" });
    const pkg = new ZipPackage(data);
    assert(footers(pkg).every((f) => !f.includes("See clause")), "脚注不进页脚");
    const paras = plain(pkg.readText("word/document.xml"));
    for (let k = 1; k <= 9; k++) eq(paras.filter((p) => p.startsWith(`${k} See clause`)).length, 1, `脚注 ${k} 在正文里单独成段`);
  }
});

await test("按制表位对齐的清单（附图标记说明：每行几组“部件名，编号”）不是分栏：隔几行才有两行的空隙上下对齐，不切成左右两栏；通栏内容多于双栏内容、但双栏成片时仍是分栏", async () => {
  const { buildLines, detectGutter } = await import("../src/services/pdfConvert/layout.js");
  const sp = (text: string, x0: number, x1: number, bl: number, size = 10) => ({ text, x0, x1, top: bl - size, bottom: bl + 0.27 * size, baseline: bl, size, font: "MS-Mincho", bold: false, italic: false, color: "000000" });
  // 12 行清单：每 4 行里有 2 行在 x≈324 处留空（两侧都有文字），另外 2 行有一组“部件名”横跨这里。
  // 当成分栏后这两行被拆成左右两栏，读成“理装置，13 统合…｜ラ装置，30…｜20，20_1…カメ｜雲台，40…”，行序错乱
  const list: any[] = [];
  for (let r = 0; r < 12; r++) {
    const bl = 101.3 + 24 * r;
    if (r % 4 < 2) list.push(sp("理装置，", 113.8, 160.4, bl), sp("1 3", 177.4, 193.4, bl), sp("統合映像処理装置，", 210, 316.4, bl), sp("2 0 ， 2 0 _ 1乃至2 0 — N", 332.2, 483.1, bl), sp("カ メ", 498.7, 520, bl));
    else list.push(sp("映像処理サーバ，", 126.2, 219.5, bl), sp("6 0", 236.2, 253.4, bl), sp("情報端末装置，", 269.8, 352.4, bl), sp("7 0", 368.4, 385.4, bl), sp("ネ ッ トワ ー ク ，", 402.7, 483.5, bl), sp("8 0", 499.9, 517.4, bl));
  }
  eq(detectGutter(buildLines(list as any), { x0: 113.8, x1: 520 }), null, "清单不是分栏");
  // 通栏的摘要 14 行 + 下面双栏正文 8 行：横跨栏间的行比双栏的行多，但双栏的 8 行上下相连
  const mixed: any[] = [];
  for (let r = 0; r < 14; r++) mixed.push(sp("この技術は映像処理装置に関するものであり入力画像フレームを処理する方法を提供する", 72, 523, 100 + 14 * r));
  for (let r = 0; r < 8; r++) mixed.push(sp("左の段の本文がここに続いて書かれている行", 72, 288, 320 + 14 * r), sp("右の段の本文がここに続いて書かれている行", 307, 523, 320 + 14 * r));
  const g = detectGutter(buildLines(mixed as any), { x0: 72, x1: 523 });
  assert(g && g.g0 <= 289 && g.g1 >= 306, `成片的双栏仍应识别：${JSON.stringify(g)}`);
});

await test("文字替换式扫描件（scan-text.pdf，WIPO 专利小册子的做法）：整页扫描图拆开，附图成图、只在图里的字留在原来的句子里、每页相同的页眉写进 Word 页眉；表单页格线垫底、文字放进原位文本框；没有文字层的页分清是附图还是没做识别的文字，并给调用方标出来", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("scan-text.pdf");
  const paraText = (p: string) => p.replace(/<wp:inline[\s\S]*?<\/wp:inline>/g, "[IMG]").replace(/<[^>]+>/g, "");
  const read = async (mode: "exact" | "flow") => {
    const { data, report } = await pdfToDocx(pdf, { mode });
    const pkg = new ZipPackage(data);
    const xml = pkg.readText("word/document.xml");
    const headers = pkg.names().filter((n) => /^word\/header\d*\.xml$/.test(n)).map((n) => pkg.readText(n)).join("");
    return { report, xml, headers, pkg, paras: (xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).map(paraText), media: pkg.names().filter((n) => n.startsWith("word/media/")).length };
  };
  const flow = await read("flow");
  eq(flow.report.textCoverage, 1, "文字完整性");
  // 表单页（第 6 页）的文字仍是文字：算文字页，不算整页成图
  eq(JSON.stringify(flow.report.scanPages), JSON.stringify({ text: [1, 2, 3, 6], picture: [4], unread: [5] }), "各页的归类");
  // 文字页不再把整页扫描图垫在文字下面；只有表单页的格线图垫在文字下面
  eq((flow.xml.match(/behindDoc="1"/g) ?? []).length, 1, "只有表单页垫底");
  // 只在图里的字：小图片插在原来那句话的中间，前后文字不断开，并标上 pdf2word-glyph
  assert(flow.paras.some((t) => /document number\s*\[IMG\]\s*of the series/.test(t)), `第 1 页句中的字应留在原行：${flow.paras.join(" | ").slice(0, 600)}`);
  assert(flow.paras.some((t) => /according to claim\s*\[IMG\]\s*, wherein the frames are stored/.test(t)), "第 2 页第一处权利要求编号应留在原行");
  assert(flow.paras.some((t) => /according to claim\s*\[IMG\]\s*, wherein the angle is corrected/.test(t)), "第 2 页第二处权利要求编号应留在原行");
  eq((flow.xml.match(/name="pdf2word-glyph \d+"/g) ?? []).length, 5, "句中的字、表单格里的两个词标成 pdf2word-glyph");
  // 没有文字层、看得出是文字的第 5 页：整页图标成 pdf2word-page 5，调用方识别后可以替换
  eq((flow.xml.match(/name="pdf2word-page 5"/g) ?? []).length, 1, "没读出来的页标成 pdf2word-page 5");
  assert(!/pdf2word-page 4/.test(flow.xml), "附图页不标");
  // 表单页：每行文字一个原位文本框；垫底的格线图标成 pdf2word-form 6（格里的字已是文字，图不必再翻译）
  eq((flow.xml.match(/name="pdf2word-form 6"/g) ?? []).length, 1, "表单页的格线图标成 pdf2word-form 6");
  for (const line of ["Box No. 1", "Box No. 12", "The applicant confirms the statement made in this box of the form"]) {
    assert(new RegExp(`<w:txbxContent>(?:(?!</w:txbxContent>)[\\s\\S])*${line.replace(/\./g, "\\.")}`).test(flow.xml), `表单文字应在文本框里：${line}`);
  }
  // 表单格里只在扫描图里的词：从格线图上取出来，作为小图片放回原位的文本框（夹在一行文字中间的仍在那一行里），格线图上抹掉
  const boxes = (flow.xml.match(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g) ?? []).map((t) => ({ text: paraText(t), glyph: /name="pdf2word-glyph \d+"/.test(t) }));
  assert(boxes.some((b) => b.glyph && /listed in the\s*\[IMG\]\s*to it/.test(b.text)), `夹在一行中间的词应留在那一行的文本框里：${boxes.filter((b) => b.glyph).map((b) => b.text).join(" | ")}`);
  assert(boxes.some((b) => b.glyph && b.text.trim() === "[IMG]"), "独占一处的词应自成一个文本框");
  eq(boxes.filter((b) => b.glyph).length, 2, "表单格里的两个词各在一个文本框里");
  const glyphRun = flow.xml.match(/<w:r><w:rPr>((?:(?!<\/w:rPr>).)*)<\/w:rPr><w:drawing><wp:inline[^>]*>(?:(?!<\/wp:inline>)[\s\S])*?name="pdf2word-glyph/);
  assert(glyphRun && /<w:rFonts /.test(glyphRun[1]) && /<w:sz w:val="\d+"\/>/.test(glyphRun[1]), `只以图片存在的字带着那一行的字体、字号：${glyphRun?.[1]}`);
  {
    // 格线图：两个词的位置上没有墨迹了（原扫描图上有）
    const pkg = flow.pkg;
    const rels = pkg.readText("word/_rels/document.xml.rels");
    const at = flow.xml.indexOf('name="pdf2word-form 6"');
    const rid = flow.xml.slice(at).match(/r:embed="([^"]+)"/)![1];
    const target = rels.match(new RegExp(`Id="${rid}"[^>]*Target="([^"]+)"`))![1];
    const gray = decodeGrayPng(pkg.read(`word/${target}`));
    const K = gray.w / 595;
    const darkIn = (x0: number, y0: number, x1: number, y1: number) => {
      let n = 0;
      for (let y = Math.round(y0 * K); y < Math.round(y1 * K); y++) for (let x = Math.round(x0 * K); x < Math.round(x1 * K); x++) if (gray.data[y * gray.w + x] < 128) n++;
      return n;
    };
    eq(darkIn(66, 664 - 8, 114, 664 + 2.5), 0, "独占一处的词（Category）已从格线图上抹掉");
    assert(darkIn(60, 80, 535, 81) > 100, "格线还在");
  }
  // 每页相同的页眉块（公开号条）写进 Word 页眉，不在正文里重复
  assert(/<w:drawing>/.test(flow.headers), "页眉里应有公开号条的图片");
  eq(flow.media, 12, "图片数：1 幅附图 + 3 个字 + 表单格里 2 个词 + 页眉 3 块（WO、2099/000001、PCT 号）+ 第 4、5、6 页各一张整页图");
  const notes = flow.report.notes.join("\n");
  assert(/第 1–3 页的文字画在整页扫描图上面/.test(notes) && /可能有识别错误/.test(notes), `应说明正文来自 PDF 已有的识别文字：${notes}`);
  assert(/写进了 Word 页眉页脚/.test(notes), "应说明页眉块写进了页眉");
  assert(/第 6 页是带表格线的表单：格线保留为垫底的图片，文字按原位置放在文本框里/.test(notes), "应说明表单页的做法");
  assert(/格里 2 处没被识别成文字的词从格线图里取出/.test(notes), `应说明表单格里取出的词：${notes}`);
  assert(/第 4 页没有文字层/.test(notes), "应说明哪些页是整页附图");
  assert(/第 5 页是没有做过文字识别的扫描页/.test(notes), "应说明哪些页的文字没有转成正文");
  // 逐行一致模式与可编辑排版一样拆开整页图（2026-12-16 WO2017038541A1 首页 "(57) Abstract: [Th]e present"）：原来整页扫描图垫在
  // 识别文字下面，Word 里文字与图上没认出的字（"Th"）对不齐，"Th" 压在 "e present" 上方；现在没认出的字作为小图片插回那一行，
  // 只有表单页的格线图垫底。没有文字层的页同样要归类、标出
  const exact = await read("exact");
  eq(exact.report.textCoverage, 1, "exact：文字完整性");
  eq(JSON.stringify(exact.report.scanPages), JSON.stringify({ text: [1, 2, 3, 6], picture: [4], unread: [5] }), "exact：各页的归类");
  eq((exact.xml.match(/behindDoc="1"/g) ?? []).length, 1, "exact：只有表单页垫底");
  assert(exact.paras.some((t) => /document number\s*\[IMG\]\s*of the series/.test(t)), "exact：句中的字留在原行");
  eq((exact.xml.match(/name="pdf2word-page 5"/g) ?? []).length, 1, "exact：没读出来的页也标出");
  // 没有画布时结果相同（表单页不再靠渲染）
  const prev = process.env.PDF_RASTER;
  process.env.PDF_RASTER = "0";
  try {
    const plain = await read("flow");
    eq(plain.report.textCoverage, 1, "无画布：文字完整性");
    eq(JSON.stringify(plain.report.scanPages), JSON.stringify({ text: [1, 2, 3, 6], picture: [4], unread: [5] }), "无画布：各页的归类");
    assert(plain.paras.some((t) => /according to claim\s*\[IMG\]\s*, wherein the frames/.test(t)), "无画布：句中的字仍留在原行");
  } finally {
    if (prev === undefined) delete process.env.PDF_RASTER; else process.env.PDF_RASTER = prev;
  }
});

await test("扫描页页顶只在一两页出现的公开号条（scan-strip.pdf，WIPO 小册子的节选）：落在正文区域时这一页从新的一页开始，不接在上一页正文的末尾", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { data, report } = await pdfToDocx(await fixture("scan-strip.pdf"), { mode: "flow" });
  eq(report.textCoverage, 1, "文字完整性");
  const xml = new ZipPackage(data).readText("word/document.xml");
  const strip = xml.search(/<wp:docPr id="\d+" name="图片 \d+"/);
  assert(strip > 0, "第 2 页的公开号条应作为图片留在正文里");
  const before = xml.slice(0, strip);
  const lastText = Math.max(before.lastIndexOf("<w:t>"), before.lastIndexOf("<w:t "));
  assert(lastText > 0 && before.lastIndexOf('w:val="PageStart"') > lastText, "第 1 页正文之后、第 2 页的公开号条之前应换页");
  // 第 3 页页顶没有公开号条，第 2 页排满：不另外换页
  eq((xml.match(/w:val="PageStart"/g) ?? []).length, 1, "只在第 2 页之前换页");
});

await test("扫描件首页（scan-front.pdf，WIPO 小册子首页的版式）：附图略微越过栏间距的中线仍在左栏，右栏的摘要整段在它旁边（分栏符隔开），不被附图切成上下两段", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { data, report } = await pdfToDocx(await fixture("scan-front.pdf"), { mode: "flow" });
  eq(report.textCoverage, 1, "文字完整性");
  const xml = new ZipPackage(data).readText("word/document.xml");
  const paras = (xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? [])
    .map((p) => (p.includes('w:type="column"') ? "[COLBR]" : "") + (/<wp:inline/.test(p) ? "[IMG]" : "") + p.replace(/<[^>]+>/g, ""))
    .filter((t) => t.trim());
  const figure = paras.findIndex((t) => t.startsWith("[IMG]"));
  assert(figure > 0, `附图应是独占一段的图：${paras.join(" | ").slice(0, 400)}`);
  eq(paras[figure + 1], "[COLBR]", "附图之后是分栏符，摘要排在右栏");
  const abstract = paras[figure + 2] ?? "";
  assert(abstract.startsWith("(57) Abstract: The present technology") && abstract.endsWith("bullet-time video."), `摘要整段在附图旁边：${abstract.slice(0, 120)}`);
  assert(!paras.slice(0, figure).some((t) => t.includes("Abstract")), "摘要的开头不排在附图上面");
  const last = xml.slice(xml.lastIndexOf("<w:sectPr"));
  assert(/<w:cols w:num="2"/.test(last), "附图与摘要在两栏的一节里");
});

await test("扫描件首页的识别文字按词摆放（scan-front-words.pdf）：两端对齐被拉开的词距不当制表位——摘要、(72)(74) 各成一段，发明名称一行不切开；真正的对齐字段仍用制表位；右栏以 (74) 起头时加分栏符", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { data, report } = await pdfToDocx(await fixture("scan-front-words.pdf"), { mode: "flow" });
  eq(report.textCoverage, 1, "文字完整性");
  const xml = new ZipPackage(data).readText("word/document.xml");
  const paras = (xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? [])
    .map((p) => (p.includes('w:type="column"') ? "[COLBR]" : "") + p.replace(/<w:tab\/>/g, "⇥").replace(/<[^>]+>/g, ""))
    .filter((t) => t.trim());
  const find = (start: string) => paras.findIndex((t) => t.replace(/⇥/g, " ").replace(/\s+/g, " ").trim().startsWith(start));
  const all = paras.join(" | ");
  // 摘要：十一行一段，行内没有制表符
  const abstract = paras[find("(57) Abstract:")] ?? "";
  assert(abstract.endsWith("for a bullet-time video.") && !abstract.includes("⇥"), `摘要应整段、不含制表符：${all.slice(0, 600)}`);
  // 发明名称：一行，"Title:" 之后不切开
  const title = paras[find("(54) Title:")] ?? "";
  assert(/Title: VIDEO PROCESSING DEVICE, VIDEO PROCESSING METHOD, AND PROGRAM$/.test(title), `发明名称一行、词间不是制表符：${title}`);
  // (72)：三行一段（编号后的悬挂制表符除外，没有别的制表符）
  const inventors = paras[find("(72) Inventors:")] ?? "";
  assert(inventors.includes("SAMPLE Jiro; 1-7-1 Konan, Minato-ku, Tokyo (ZZ).") && inventors.split("⇥").length <= 2, `(72) 应整段：${inventors}`);
  // (74)：右栏第一段，前面是分栏符，地址并进同一段
  const agent = find("(74) Agent:");
  assert(agent > 0 && paras[agent - 1] === "[COLBR]", `(74) 之前应有分栏符：${all.slice(0, 600)}`);
  assert(paras[agent].includes("Nishi-Shinjuku, 7-5-25 Shinjuku-ku, Tokyo 160-0023 (ZZ).") && paras[agent].split("⇥").length <= 2, `(74) 应整段：${paras[agent]}`);
  // 真正的对齐字段：IPC 两列、申请号靠右，仍用制表位
  assert(/\(2006\.01\)⇥H04N/.test(paras[find("H04N 5/232")] ?? ""), "IPC 两列之间应是制表符");
  assert(/Number:⇥PCT\/ZZ2099\/000001$/.test(paras[find("(21)")] ?? ""), "申请号前应是制表符");
  // 识别文字的编号比同一行的标题小、基线低 0.7pt：不是下标（2026-11-28 WO2017038541A1 首页 28 处下标）
  assert(!xml.includes('w:vertAlign w:val="subscript"'), "识别文字层的编号不应写成下标");
  // 右栏 (74)(81) 的编号比正文靠左：栏的左边界包住编号，首行缩进不为负（负值在 Word / WPS 里被栏边界截掉）
  for (const head of ["(74)", "(81)"]) {
    const p = (xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).find((x) => x.replace(/<[^>]+>/g, "").startsWith(head)) ?? "";
    const left = Number(/<w:ind [^>]*w:left="(-?\d+)"/.exec(p)?.[1] ?? 0), hang = Number(/w:hanging="(\d+)"/.exec(p)?.[1] ?? 0);
    assert(p && left - hang >= 0, `${head} 的首行不应伸出栏外：left=${left} hanging=${hang}`);
  }
});

await test("扫描表单（scan-form.pdf，WIPO 检索报告的做法）：文字层漏掉的单个数字取出放回原句；同一格里排开的词一个框、词间普通空格，格与格之间（竖线、留在图里的复选框、成列的资料、栏间的空白）才分框，成列的证据只在同一格里找；类别字母、复选框留在格线图里", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const { ruleXAt, ruleYAt } = await import("../src/services/pdfConvert/scanLayer.js");
  const pdf = await fixture("scan-form.pdf");
  const [pg] = await extractPdf(pdf, { scanBlocks: true });
  const words = pg.scan?.formWords?.pieces ?? [];
  // 日期里只在图里的 "6" "4" "6"：取出来、带上这一行的基线
  const inDate = words.filter((w) => w.y0 > 260 && w.y1 < 280 && w.x0 < 300);
  eq(inDate.length, 3, `日期行取出 3 个漏认的数字：${JSON.stringify(words.map((w) => [Math.round(w.x0), Math.round(w.y0)]))}`);
  assert(inDate.every((w) => w.line && Math.abs(w.line.baseline - 274) < 1.5), "取出的数字带着这一行的基线");
  // 类别栏的 "A"（不挨着文字）、两个复选框（空心方框）留在格线图里
  assert(!words.some((w) => w.x0 > 480 && w.y0 > 260 && w.y1 < 280), "类别栏的 A 不取出");
  assert(!words.some((w) => w.y0 > 400 && w.y1 < 416), `复选框不取出：${JSON.stringify(words.map((w) => [Math.round(w.x0), Math.round(w.y0)]))}`);
  const vrules = pg.scan?.formRules ?? [];
  assert([380, 450].every((x) => vrules.some((r) => Math.abs(ruleXAt(r, (r.y0 + r.y1) / 2) - x) < 2)), "测出格与格之间的竖线");
  const hrules = pg.scan?.formHRules ?? [];
  const showH = JSON.stringify(hrules.map((r) => [r.x0, r.y0, r.x1, r.y1].map(Math.round)));
  assert([110, 430, 500, 620].every((y) => hrules.some((r) => Math.abs(r.y0 - y) < 2 && Math.abs(r.y1 - y) < 2 && r.x0 < 60 && r.x1 > 540)), `测出格与格之间的横线：${showH}`);
  // 日期格下面那条扫斜了 0.5°（右端低 4.3 pt）：仍是一条横线，两端的高度都对（原来按"太粗"丢掉）
  assert(hrules.some((r) => Math.abs(r.y0 - 560) < 1.5 && Math.abs(r.y1 - 564.3) < 1.5 && r.x0 < 60 && r.x1 > 540), `扫斜 0.5° 的横线：${showH}`);
  assert(!hrules.some((r) => ruleYAt(r, 300) > 440 && ruleYAt(r, 300) < 490), `成列资料那一格里没有横线（字的横笔、下划线不算）：${showH}`);

  const { data, report } = await pdfToDocx(pdf, { mode: "flow", scanBlocks: true });
  eq(report.textCoverage, 1, "文字完整性");
  const xml = new ZipPackage(data).readText("word/document.xml");
  // 每个文本框：位置（pt）、框宽与文字
  const boxes = [...xml.matchAll(/<wp:anchor (?:(?!<wp:anchor )[\s\S])*?<wp:positionH relativeFrom="page"><wp:posOffset>(-?\d+)<\/wp:posOffset>(?:(?!<wp:anchor )[\s\S])*?<wp:positionV relativeFrom="page"><wp:posOffset>(-?\d+)<\/wp:posOffset>(?:(?!<wp:anchor )[\s\S])*?<wp:extent cx="(\d+)"(?:(?!<wp:anchor )[\s\S])*?<w:txbxContent>([\s\S]*?)<\/w:txbxContent>/g)]
    .map((m) => ({ x: +m[1] / 12700, y: +m[2] / 12700, w: +m[3] / 12700, inner: m[4], text: m[4].replace(/<w:tab\/>/g, "⇥").replace(/<[^>]+>/g, "") }));
  assert(boxes.length > 0, "表单页的文字在文本框里");
  assert(!boxes.some((b) => b.inner.includes("<w:tab/>")), `框里不应有制表符：${boxes.filter((b) => b.inner.includes("<w:tab/>")).map((b) => b.text).join(" | ")}`);
  const find = (t: string) => boxes.filter((b) => b.text.includes(t));
  // 同一格里被排开的一句话：一个框
  eq(find("Mit").length, 1, "引用文献一行一个框");
  assert(/^JP 2003-244728 A \(Mit subi shi Heavy Industries, Ltd\.\),$/.test(find("Mit")[0]?.text ?? ""), `引用文献一行，词间普通空格：${find("Mit")[0]?.text}`);
  // 竖线两侧：两个框
  assert(find("INTERNATIONAL")[0] && find("International application")[0] && find("INTERNATIONAL")[0] !== find("International application")[0], "标题和国际申请号在竖线两侧，各自一个框");
  assert(find("1-17")[0] && !find("1-17")[0].text.includes("Mit"), "相关的权利要求另成一框");
  // 复选框后面的文字留在原位
  const annex = find("See patent family annex.")[0];
  assert(annex && Math.abs(annex.x - 318) < 1.5 && !annex.text.includes("Further"), `复选框后的文字不并进前一个框、不移位：${JSON.stringify(annex)}`);
  // 日期一个框，里面是三个 pdf2word-glyph 小图
  const date = find("Date of mailing")[0];
  eq((date?.inner.match(/name="pdf2word-glyph/g) ?? []).length, 3, "日期框里放回 3 个漏认的数字");
  // 只在图里的逗号：取出来放在它跟着的词后面，同一格的字仍是一个框（日期不断开）
  const yahoo = find("Yahoo");
  eq(yahoo.length, 1, "引用文献一行一个框");
  eq((yahoo[0]?.inner.match(/name="pdf2word-glyph/g) ?? []).length, 1, `"Corp.)" 后面的逗号取出放回：${yahoo[0]?.text}`);
  assert(/Corp\.\)$/.test(yahoo[0]?.text ?? ""), `逗号是框里最后一样东西：${yahoo[0]?.text}`);
  const dated = find("2003.");
  eq(dated.length, 1, `日期不断成两个框：${boxes.filter((b) => /2003|08\.|29/.test(b.text)).map((b) => b.text).join(" | ")}`);
  assert(/2003\. 08\. 29$/.test(dated[0].text) && (dated[0].inner.match(/name="pdf2word-glyph/g) ?? []).length === 1, `"29" 后面的逗号取出放回：${dated[0].text}`);
  assert(words.filter((w) => w.y0 > 320 && w.y1 < 356).length === 2, `两个逗号取出：${JSON.stringify(words.map((w) => [Math.round(w.x0), Math.round(w.y0)]))}`);
  // 以 "[0011]"、"*" 开头的框：不按悬挂编号加制表符
  const para11 = find("[0011]").filter((b) => !b.text.includes("2003"))[0];
  assert(/^\[0011\] to \[0025\]$/.test(para11?.text ?? ""), `"[0011]" 后面是普通空格：${para11?.text}`);
  assert(/^\* Special categories/.test(find("Special categories")[0]?.text ?? ""), `"*" 后面是普通空格：${find("Special categories")[0]?.text}`);
  // 成列的资料：每行按列分四框（文献名称 | 年份 | 文献名称 | 年份）。JPO 把词排得很开，列间距只比一般词距宽三四成：年份前后
  // 都是栏界（同一位置、同样格式的年份成列）；末列的年份 "1996-2016" / "1994-2016" 从 464.9 起独立成框（1.2.3 并在文献名称后面）
  eq(find("1922-1996").length, 1, "第一列年份单独一框");
  assert(!find("1922-1996")[0].text.includes("Jitsuyo"), `成列的资料按列分框：${find("1922-1996")[0].text}`);
  const dataRows = boxes.filter((b) => b.y > 445 && b.y < 470).sort((a, b) => a.y - b.y || a.x - b.x);
  eq(dataRows.map((b) => b.text).join(" | "), "Jitsuyo Shinan Koho | 1922-1996 | Jitsuyo Shinan Toroku Koho | 1996-2016 | Kokai Jitsuyo Shinan Koho | 1971-2016 | Toroku Jitsuyo Shinan Koho | 1994-2016", "两行资料各分四框");
  eq(dataRows.map((b) => b.x.toFixed(1)).join(" "), "68.2 234.5 299.5 464.9 67.9 234.5 299.0 464.9", "每一框从原文这一列的起点起");
  // 日期格：下一格（隔着横线）"Japan Patent Office" 的词距右端正好在 "2016" 的起点，不作成列的证据，日期一个框
  const done = boxes.filter((b) => /September|\.09\.1/.test(b.text));
  eq(done.length, 1, `完成日期一个框：${done.map((b) => b.text).join(" | ")}`);
  assert(/^2 7 September 2 0 1/.test(done[0].text), `日期从 "2 7 September" 接到年份：${done[0].text}`);
  eq((done[0].inner.match(/name="pdf2word-glyph/g) ?? []).length, 2, "日期框里放回 2 个漏认的 6");
  eq(find("Office").map((b) => b.text).join(" | "), "Japan Patent Office", "地址格里排开的一句话一个框");
  // 两栏的类别说明：左栏排到栏边的三行（与右栏的条目只隔 14 pt），按上下几行都空着的栏间空白切开；右栏的框在原位
  const plain = (t: string) => t.replace(/&quot;/g, '"').replace(/&amp;/g, "&");
  for (const [l, r] of [["of the art which", '"T" later document'], ["publication date of", '"Y" document'], ["international filing", '"&" document member']]) {
    const lb = boxes.find((b) => plain(b.text).endsWith(l)), rb = boxes.find((b) => plain(b.text).startsWith(r));
    assert(lb && rb && lb !== rb && Math.abs(rb.x - 308) < 1, `左右两栏的说明各自一框：${lb?.text} | ${rb?.text}`);
  }
  // 9 行逐行核对：每行左右两框，左框从 60 起、是左栏这一行的全文（两端排开的一行不拆），右框从 308（条目）或 331（续行）起
  const truth = JSON.parse(await fs.readFile(path.join(here, "fixtures", "scan-form.truth.json"), "utf8"));
  for (const want of truth.boxes.filter((b: any) => b.baseline > 630)) {
    const got = boxes.filter((b) => Math.abs(b.x - want.x) < 1 && want.baseline - b.y > 0 && want.baseline - b.y < 9);
    eq(got.map((b) => plain(b.text)).join(" | "), want.text, `类别说明第 ${(want.baseline - 635) / 13 + 1} 行从 ${want.x} 起的框`);
  }
  eq(boxes.filter((b) => b.y > 625 && b.y < 740).length, 18, "类别说明没有多出来的框");
  // 框宽伸到这一格的右边（下一个框或竖线），不贴着原文的字宽：换字体、译文变长也不折行
  const head = find("INTERNATIONAL")[0];
  assert(head.x + head.w > 370 && head.x + head.w < 381, `标题框伸到竖线为止：${head.x + head.w}`);
});

await test("扫描表单按标准答案逐项核对（scan-form.truth.json，生成脚本按版面写出，不拿转换结果当答案）：PDF 就是脚本写出的那一份；文字层的词、只在图里的字、画进图里的线与答案一致；每个文本框的位置、文字、放回的字形数与答案一致，没有多出来的框", async () => {
  const { createHash } = await import("node:crypto");
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const { pdfjsDataOptions } = await import("../src/services/pdfConvert/render.js");
  const pdf = await fixture("scan-form.pdf");
  const truth = JSON.parse(await fs.readFile(path.join(here, "fixtures", "scan-form.truth.json"), "utf8"));
  eq(createHash("sha256").update(pdf).digest("hex"), truth.sha256, "scan-form.pdf 就是 scan-form.py 写出的那一份（改了脚本要一起重新生成 PDF 与答案）");
  // 文字层：用 pdf.js 直接读，不经过版面分析
  const pdfjs: any = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const doc = await pdfjs.getDocument({ data: new Uint8Array(pdf), isOffscreenCanvasSupported: false, disableFontFace: true, useSystemFonts: false, verbosity: 0, ...pdfjsDataOptions() }).promise;
  const items = ((await (await doc.getPage(1)).getTextContent()).items as any[]).filter((it) => it.str.trim())
    .map((it) => ({ text: it.str as string, x: it.transform[4] as number, baseline: truth.page[1] - it.transform[5] }));
  await doc.destroy();
  // pdf.js 会把挨得近的两个词并成一项（"2 7" + "September"）：逐行比字（去掉空白、按 x 排），每一项的起点都是答案里某个词的起点
  const byLine = (ws: Array<{ text: string; x: number; baseline: number }>) => {
    const m = new Map<number, Array<{ text: string; x: number }>>();
    for (const w of ws) { const k = Math.round(w.baseline * 2) / 2; m.set(k, [...(m.get(k) ?? []), w]); }
    return [...m].sort((a, b) => a[0] - b[0]).map(([y, row]) => `${y}: ${row.sort((a, b) => a.x - b.x).map((w) => w.text).join("").replace(/\s+/g, "")}`);
  };
  eq(byLine(items).join("\n      "), byLine(truth.text).join("\n      "), "文字层逐行的字与答案一致");
  const stray = items.filter((it) => !truth.text.some((w: any) => Math.abs(it.x - w.x) < 0.5 && Math.abs(it.baseline - w.baseline) < 0.5));
  eq(JSON.stringify(stray), "[]", "文字层每一项都从答案里某个词的位置起");
  // 格线图：画进去的每条线都测出来（两端 ±1.5 pt），没有多测出的线（复选框的边、字的笔画不算）
  const [pg] = await extractPdf(pdf, { scanBlocks: true });
  const traced: Record<string, Array<{ x0: number; y0: number; x1: number; y1: number }>> = { h: pg.scan?.formHRules ?? [], v: pg.scan?.formRules ?? [] };
  const show = (rs: any[]) => JSON.stringify(rs.map((r) => [r.x0, r.y0, r.x1, r.y1].map((v: number) => Math.round(v * 10) / 10)));
  for (const r of truth.rules) {
    assert(traced[r.dir].some((t) => Math.abs(t.x0 - r.x0) < 1.5 && Math.abs(t.y0 - r.y0) < 1.5 && Math.abs(t.x1 - r.x1) < 1.5 && Math.abs(t.y1 - r.y1) < 1.5), `测出 ${r.dir === "h" ? "横" : "竖"}线 ${show([r])}：${show(traced[r.dir])}`);
  }
  eq(traced.h.length + traced.v.length, truth.rules.length, `没有多测出的线：${show(traced.h)} ${show(traced.v)}`);
  // 只在图里的字：挨着文字的取出来（日期里的数字、逗号），类别栏孤零零的 "A" 留在图里
  const pieces = pg.scan?.formWords?.pieces ?? [];
  const near = (g: any) => pieces.some((p) => Math.abs(p.x0 - g.x) < 1.5 && p.y1 > g.baseline - 2 && p.y0 < g.baseline);
  eq(truth.ink.filter(near).map((g: any) => g.text).join(""), "646,,66", "取出挨着文字的数字和逗号");
  eq(pieces.length, 7, "只取出这 7 个");
  // 文本框
  const { data } = await pdfToDocx(pdf, { mode: "flow", scanBlocks: true });
  const xml = new ZipPackage(data).readText("word/document.xml");
  const unxml = (t: string) => t.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");
  const boxes = [...xml.matchAll(/<wp:anchor (?:(?!<wp:anchor )[\s\S])*?<wp:positionH relativeFrom="page"><wp:posOffset>(-?\d+)<\/wp:posOffset>(?:(?!<wp:anchor )[\s\S])*?<wp:positionV relativeFrom="page"><wp:posOffset>(-?\d+)<\/wp:posOffset>(?:(?!<wp:anchor )[\s\S])*?<w:txbxContent>([\s\S]*?)<\/w:txbxContent>/g)]
    .map((m) => ({ x: +m[1] / 12700, y: +m[2] / 12700, text: unxml(m[3].replace(/<[^>]+>/g, "")), glyphs: (m[3].match(/name="pdf2word-glyph/g) ?? []).length }));
  const flat = (t: string) => t.replace(/\s+/g, "");
  const bad: string[] = [], used = new Set<object>();
  for (const want of truth.boxes) {
    const got = boxes.filter((b) => Math.abs(b.x - want.x) < 1 && want.baseline - b.y > 0 && want.baseline - b.y < 12);
    got.forEach((b) => used.add(b));
    if (got.length !== 1 || flat(got[0].text) !== flat(want.text) || got[0].glyphs !== want.glyphs)
      bad.push(`基线 ${want.baseline}、从 ${want.x} 起：要 "${want.text}"（放回 ${want.glyphs} 个字形），得到 ${JSON.stringify(got.map((b) => [b.text, b.glyphs]))}`);
  }
  const extra = boxes.filter((b) => !used.has(b));
  eq(bad.join("\n      "), "", "每个框与答案一致");
  eq(JSON.stringify(extra.map((b) => [Math.round(b.x * 10) / 10, Math.round(b.y * 10) / 10, b.text])), "[]", "没有多出来的框");
});

await test("扫描表单的栏（scan-form-columns.pdf，2026-12-10 会话 f0c400b3 WO2017038541A1 检索报告）：C 栏上下对齐、各自独占一格的类别 \"A\"（文字层没有）取出来；电话号码里挨着取出的词的数字接进这个词，\"1—1101\" 取成一个，不再散落在格线图里；只有一个的独占一格的字形留在图里", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pdf = await fixture("scan-form-columns.pdf");
  const [pg] = await extractPdf(pdf, { scanBlocks: true });
  const words = pg.scan?.formWords?.pieces ?? [];
  const show = JSON.stringify(words.map((w) => [w.x0, w.y0, w.x1, w.glyphs].map((v) => Math.round(v))));
  const category = words.filter((w) => w.x0 > 60 && w.x1 < 80);
  eq(category.length, 3, `类别栏的三个 A 都取出：${show}`);
  assert(category.every((w, i) => w.line && Math.abs(w.line.baseline - [165, 225, 285][i]) < 1), "各带着同一行文献名的基线");
  const phone = words.filter((w) => w.y0 > 400 && w.y1 < 412 && w.x0 > 180 && w.x1 < 260);
  eq(phone.length, 1, `"1—1" 与 "1 0 1" 取成一个词：${show}`);
  assert(phone[0].glyphs === 6 && phone[0].x0 < 192 && phone[0].x1 > 240, `一直接到最后一个 "1"：${show}`);
  assert(words.some((w) => w.y0 > 400 && w.x0 > 300 && w.x0 < 312), `分机号后面的 "1" 照旧取出：${show}`);
  assert(!words.some((w) => w.x0 > 495 && w.x1 < 510), `右边一栏孤零零的 "X" 留在图里：${show}`);
  const { data, report } = await pdfToDocx(pdf, { mode: "flow", scanBlocks: true });
  eq(report.textCoverage, 1, "文字完整性");
  const xml = new ZipPackage(data).readText("word/document.xml");
  const boxes = [...xml.matchAll(/<w:txbxContent>([\s\S]*?)<\/w:txbxContent>/g)].map((m) => ({ text: m[1].replace(/<[^>]+>/g, ""), glyphs: (m[1].match(/name="pdf2word-glyph/g) ?? []).length }));
  const tel = boxes.filter((b) => b.text.includes("Telephone"));
  eq(tel.length, 1, "电话号码一行");
  eq(tel[0].glyphs, 1, `号码后半段 "1—1101" 是框里的一个字形：${JSON.stringify(tel)}`);
  assert(/^Telephone No\. 03—358\s+Ext\. 3 5 8$/.test(tel[0].text), `字形放在 "358" 与 "Ext." 之间：${tel[0].text}`);
  eq(boxes.filter((b) => !b.text.trim() && b.glyphs === 1).length, 4, "三个类别字母、分机号的末位各自一个框");
});

// ---- 表单分框（formCutMap）的函数级测试：行由下面的小工具搭出来，与 pdf2word 交给它的行同样的字段 ----
type FormW = [number, string, number];
const formSpan = (x0: number, x1: number, text: string, y: number, size: number) =>
  ({ text, x0, x1, top: y - 0.8 * size, bottom: y + 0.2 * size, baseline: y, size, font: "Helvetica", bold: false, italic: false, color: "000000" });
/** 一行：size 是这一行的字号（pdf2word 取这一行主要的字号），sizes 是各段自己的字号（「」、标号可能大一号） */
const formLine = (y: number, size: number, words: FormW[], sizes?: number[]) => {
  const spans = words.map(([x0, t, x1], i) => formSpan(x0, x1, t, y, sizes?.[i] ?? size));
  return { spans, x0: spans[0].x0, x1: spans[spans.length - 1].x1, top: Math.min(...spans.map((s) => s.top)), bottom: Math.max(...spans.map((s) => s.bottom)), baseline: y, size } as any;
};
const noGrid = { rules: [], hrules: [], marks: [], right: 577 };
/** 每行切出来的框：[起点 x, 框里的字] */
const formBoxes = async (lines: any[], grid: any = noGrid) => {
  const { formCutMap } = await import("../src/services/pdfConvert/layout.js");
  const m = formCutMap(lines, grid);
  return lines.map((l) => {
    const cuts = m.get(l) ?? new Set<number>(), out: Array<[number, string]> = [];
    l.spans.forEach((s: any, k: number) => { if (!k || cuts.has(k)) out.push([s.x0, s.text]); else out[out.length - 1][1] += " " + s.text; });
    return out;
  });
};

await test("表单分框：审查意见的反例（2026-11-29）——排开的一句话里两边都对齐的 30 pt 词距不切；隔开 210 pt 的另一句话不按上面的栏界切；11、12、14 pt 的栏间距都切；JPO 资料每行四框", async () => {
  const text = (bs: Array<Array<[number, string]>>) => bs.map((b) => b.map(([, t]) => t).join(" ‖ "));
  // H1：单栏正文排开约 30 pt，"beta | gamma" 的词距与下一行两边都对齐
  eq(JSON.stringify(text(await formBoxes([
    formLine(100, 7, [[60, "alpha", 80], [110, "beta", 126], [156, "gamma", 178], [208, "delta", 228]]),
    formLine(111.7, 7, [[70, "consectetur", 126], [156, "adipis", 190], [220, "elit", 240]]),
  ]))), JSON.stringify(["alpha beta gamma delta", "consectetur adipis elit"]), "排开的正文一行一个框");
  eq(JSON.stringify(text(await formBoxes([
    formLine(100, 7, [[60, "first part of a sentence", 120], [150, "and its second part", 240]]),
    formLine(111.7, 7, [[70, "another sentence", 120], [150, "goes on here", 230]]),
  ]))), JSON.stringify(["first part of a sentence and its second part", "another sentence goes on here"]), "每行只有一道 30 pt 的空隙、两行同起同止，也不切");
  // H2：两栏的两行、一行只有左栏，再往下 210 pt 是另一句话
  const h2 = text(await formBoxes([
    formLine(100, 7, [[60, "left column item one", 240], [300, "right column item one", 520]]),
    formLine(111.7, 7, [[60, "left column item two", 235], [300, "right column item two", 500]]),
    formLine(123.4, 7, [[60, "left only", 200]]),
    formLine(333.4, 7, [[60, "an independent sentence much lower", 250], [266, "that goes on", 400]]),
  ]));
  eq(h2[3], "an independent sentence much lower that goes on", "隔开 210 pt 的一句话不按上面的栏界切");
  eq(h2[0], "left column item one ‖ right column item one", "两栏的行仍切开");
  // M1：两栏说明，右栏的条目从 308 起、续行从 331 起；最后一行左栏的字排到离右栏只有 14 / 12 / 11 pt
  for (const narrow of [14, 12, 11]) {
    const got = await formBoxes([
      formLine(584, 7.5, [[60, '"A" document defining the general state', 294], [308, '"T" later document published', 470]]),
      formLine(596, 7.5, [[60, "of the art", 86], [331, "after the filing date", 480]]),
      formLine(608, 7.5, [[60, '"E" earlier application published on or', 297], [331, "to understand the principle", 490]]),
      formLine(620, 7.5, [[60, "after the filing date", 163], [308, '"X" document of particular relevance', 500]]),
      formLine(632, 7.5, [[60, '"L" document which may throw doubts', 308 - narrow], [308, '"Y" document of particular relevance', 500]]),
    ]);
    eq(JSON.stringify(got.map((b) => b.map(([x]) => x))), JSON.stringify([[60, 308], [60, 331], [60, 331], [60, 308], [60, 308]]), `栏间距 ${narrow} pt：每行左右两框，右框从 308 / 331 起`);
  }
  // JPO 资料（检索报告原件的词位置）：四列
  const jpo = await formBoxes([
    formLine(255.9, 7, [[68.2, "Jitsuyo", 89.4], [114.2, "Shinan", 135.5], [154.3, "Koho", 170.3], [234.5, "1922-1996", 267.1], [299.5, "Jitsuyo", 320.8], [345.6, "Shinan", 366.9], [385.4, "Toroku", 406.7], [426, "Koho", 441.9], [464.9, "1996-2016", 497.5]]),
    formLine(267.6, 7, [[67.9, "Kokai", 85], [102.7, "Jitsuyo", 124], [148.8, "Shinan", 170.1], [188.9, "Koho", 204.8], [234.5, "1971-2016", 267.1], [299, "Toroku", 320.3], [339.8, "Jitsuyo", 361.1], [385.9, "Shinan", 407.2], [426, "Koho", 441.9], [464.9, "1994-2016", 497.5]]),
  ]);
  eq(JSON.stringify(text(jpo)), JSON.stringify(["Jitsuyo Shinan Koho ‖ 1922-1996 ‖ Jitsuyo Shinan Toroku Koho ‖ 1996-2016", "Kokai Jitsuyo Shinan Koho ‖ 1971-2016 ‖ Toroku Jitsuyo Shinan Koho ‖ 1994-2016"]), "资料每行四框");
});

await test("表单分框：真实检索报告的行（WO2017038541A1，日文版、英文版，scan-form-jpo-lines.json）——两栏说明每行左右两框（「」是单独的字、字距不匀）；右栏悬挂的标号不与正文拆开；右栏往左挪到只隔一个字宽、右栏换大一号的字，仍按栏切", async () => {
  const sample = JSON.parse(await fs.readFile(path.join(here, "fixtures", "scan-form-jpo-lines.json"), "utf8"));
  /** 样本的行；右栏（x ≥ 300）往左挪 dx、字放大 k 倍（以 300 为起点缩放：字宽、字距一起变） */
  const rows = (part: any, dx = 0, k = 1) => part.lines.map((l: any) => formLine(l.baseline, l.size,
    l.spans.map(([t, x0, x1]: [string, number, number]) => (x0 >= 300 ? [300 - dx + (x0 - 300) * k, t, 300 - dx + (x1 - 300) * k] : [x0, t, x1]) as FormW),
    l.spans.map(([, x0, , size]: [string, number, number, number]) => (x0 >= 300 ? size * k : size))));
  const grid = (part: any) => ({ rules: part.rules, hrules: part.hrules, marks: part.marks, right: part.right });
  const starts = async (part: any, dx = 0, k = 1) => {
    const ls = rows(part, dx, k), bs = await formBoxes(ls, grid(part));
    return new Map<number, number[]>(ls.map((l: any, i: number) => [Math.round(l.baseline * 10) / 10, bs[i].map(([x]) => Math.round(x * 10) / 10)]));
  };
  // 日文版的类别说明：左栏 「A」「E」「L」「0」「P」 从 47.3 起、续行从 70 左右起；右栏 「T」「X」「Y」「&」 从 308.2 起、续行从 331 起
  const legend: Array<[number, number, number]> = [[584.2, 47.3, 308.2], [596.4, 70.8, 331.2], [608.2, 47.3, 331], [620.4, 69.8, 308.2], [632.6, 47.3, 331],
    [644.4, 71.8, 308.2], [656.4, 70.8, 330.7], [668.2, 47.3, 331.7], [680.2, 47.3, 308.2]];
  for (const [dx, k, what] of [[0, 1, "原样"], [4, 1, "右栏往左挪 4 pt（栏间距 9.8 pt）"], [6, 1, "右栏往左挪 6 pt（7.8 pt，约一个字宽）"], [7, 1, "右栏往左挪 7 pt（6.8 pt）"], [0, 8.5 / 7.5, "右栏换 8.5 pt 的字"], [6, 8.5 / 7.5, "右栏换 8.5 pt 的字、往左挪 6 pt"]] as Array<[number, number, string]>) {
    const got = await starts(sample.ja, dx, k);
    const want = (x: number) => Math.round((x >= 300 ? 300 - dx + (x - 300) * k : x) * 10) / 10;
    for (const [y, l, r] of legend) {
      const g = got.get(y) ?? [];
      assert(g.length === 2 && Math.abs(g[0] - want(l)) <= 0.2 && Math.abs(g[1] - want(r)) <= 0.2, `${what}：${y} 这一行左右两框，从 ${want(l)}、${want(r)} 起：${JSON.stringify(g)}`);
    }
  }
  const ja = await starts(sample.ja);
  eq(JSON.stringify(ja.get(701.8)), "[43,307.4]", "国际调查完成日 | 发送日：两格两框");
  eq(JSON.stringify(ja.get(712.1)), "[148.3,436.8]", "两个日期各一框");
  // 英文版：资料四列；两栏说明里右栏悬挂的标号（"'T" later document"、"Y" document"）与正文同一框；日期格一格一框
  const en = await starts(sample.en);
  eq(JSON.stringify(en.get(255.9)), "[68.2,234.5,299.5,464.9]", "资料第一行四框");
  eq(JSON.stringify(en.get(267.6)), "[67.9,234.5,299,464.9]", "资料第二行四框");
  eq(JSON.stringify(en.get(616.8)), "[316.6]", "'T\" later document …：标号与正文一个框（标号在栏界里、正文与续行对齐，不在标号后切）");
  eq(JSON.stringify(en.get(674)), "[316.6]", "\"Y\" document …：标号与正文一个框");
  eq(JSON.stringify(en.get(632.4)), "[70.3,335.3]", "左栏续行 | 右栏续行");
  eq(JSON.stringify(en.get(653.1)), "[70.8,336]", "左栏续行 | 右栏续行");
  eq(JSON.stringify(en.get(745.7)), "[68.2,339.4]", "完成日期、发送日期各一框（日期中间排开的词距不切）");
  eq(JSON.stringify(en.get(788.2)), "[67.9]", "地址一行一框");
});

await test("表单分框：随机生成的版面（固定种子）——正文（一般词距、JPO 排开、两端对齐）不切；表格按列切；两栏说明（栏间距 0.9–3 个字、右栏条目与续行两个起点、日文一字一段、右栏字号不同）每行恰好在右栏起点切一刀；OCR 在两行同一处恰好留了大空隙的正文不切", async () => {
  const { formCutMap } = await import("../src/services/pdfConvert/layout.js");
  let seed = 12345;
  const rnd = () => { seed = (seed * 16807) % 2147483647; return (seed - 1) / 2147483646; };
  const U = (a: number, b: number) => a + (b - a) * rnd();
  const pick = <T,>(xs: T[]) => xs[Math.floor(rnd() * xs.length)];
  const width = (t: string, size: number) => t.length * 0.55 * size;
  const cut = (lines: any[]) => formCutMap(lines, noGrid);
  const wordOf = () => { const r = rnd(); return r < 0.05 ? pick(["2016", "2009", "17", "2003"]) : r < 0.1 ? pick(["1922-1996", "27.09.2016", "04.10.16", "2014-239384", "12-15"]) : "w".repeat(2 + Math.floor(rnd() * 8)); };
  // 1. 正文：2–6 行，一般词距或 JPO 排开（2.3–3.6 个字），左对齐或两端对齐：不切
  let proseCuts = 0, proseLines = 0;
  for (let trial = 0; trial < 400; trial++) {
    const size = pick([7, 7.5, 8.4]), spread = rnd() < 0.7, justify = rnd() < 0.5, x0 = 60, x1 = U(380, 545), n = 2 + Math.floor(rnd() * 5);
    const lines: any[] = [];
    for (let li = 0; li < n; li++) {
      const words: string[] = []; let wsum = 0;
      const gapMin = spread ? 2.3 * size : 0.25 * size, gapMax = spread ? 3.6 * size : 0.3 * size;
      while (true) { const t = wordOf(); if (wsum + width(t, size) + words.length * gapMin > x1 - x0) break; words.push(t); wsum += width(t, size); }
      if (words.length < 2) continue;
      const ws: FormW[] = []; let x = x0;
      const even = (x1 - x0 - wsum) / (words.length - 1);
      for (const t of words) { ws.push([x, t, x + width(t, size)]); x += width(t, size) + (justify && li < n - 1 ? Math.min(even, gapMax * 1.15) : U(gapMin, gapMax)); }
      lines.push(formLine(100 + li * 1.67 * size, size, ws));
    }
    if (lines.length < 2) continue;
    const m = cut(lines);
    for (const l of lines) { proseLines++; proseCuts += m.get(l)?.size ?? 0; }
  }
  eq(proseCuts, 0, `正文 ${proseLines} 行不切`);
  // 2. 表格：2–5 行、2–4 列左对齐，格里的词排开，列间距至少 6 个字：每行的框数 = 有字的格数
  let tableRows = 0, tableWrong = 0;
  for (let trial = 0; trial < 400; trial++) {
    const size = pick([7, 7.5, 8.4]), cols = 2 + Math.floor(rnd() * 3), rowsN = 2 + Math.floor(rnd() * 4);
    const starts = [60];
    for (let c = 1; c < cols; c++) starts.push(starts[c - 1] + U(110, 160));
    if (starts[cols - 1] + 60 > 560) continue;
    const lines: any[] = [], want: number[] = [];
    for (let r = 0; r < rowsN; r++) {
      const ws: FormW[] = []; let cells = 0;
      for (let c = 0; c < cols; c++) {
        const limit = (c + 1 < cols ? starts[c + 1] - 6 * size : 560) - starts[c], k = 1 + Math.floor(rnd() * 3);
        let x = starts[c], any = false;
        for (let i = 0; i < k; i++) { const t = "w".repeat(2 + Math.floor(rnd() * 7)); if (x + width(t, size) - starts[c] > limit) break; ws.push([x, t, x + width(t, size)]); x += width(t, size) + U(2.3, 3.6) * size; any = true; }
        if (any) cells++;
      }
      lines.push(formLine(100 + r * 1.67 * size, size, ws)); want.push(cells);
    }
    const m = cut(lines);
    lines.forEach((l, i) => { tableRows++; if (1 + (m.get(l)?.size ?? 0) !== want[i]) tableWrong++; });
  }
  eq(tableWrong, 0, `表格 ${tableRows} 行按列切`);
  // 3. 两栏说明：左栏从 60 起、排到 L（两端对齐），条目的末行短；右栏条目从 R = L + 栏间距起、续行缩进 2–4 个字；一半是日文（一字一段）
  let legRows = 0, legWrong = 0;
  for (let trial = 0; trial < 300; trial++) {
    const size = pick([7, 7.5, 8.4]), rsize = rnd() < 0.3 ? size * U(0.9, 1.2) : size, ja = rnd() < 0.5;
    const L = U(250, 300), G = U(0.9, 3) * Math.max(size, rsize), R = L + G, indent = U(2, 4) * rsize, E = U(520, 545);
    const column = (n: number) => {
      const out: Array<{ first: boolean; frac: number } | null> = [];
      while (out.length < n) { const k = 1 + Math.floor(rnd() * 3); for (let i = 0; i < k && out.length < n; i++) out.push({ first: i === 0, frac: i < k - 1 ? 1 : U(0.15, 0.85) }); }
      return out;
    };
    const n = 5 + Math.floor(rnd() * 6), left = column(n), right = column(n);
    if (rnd() < 0.3) left[n - 1] = null;
    const fill = (x0: number, x1: number, sz: number, full: boolean): FormW[] => {
      const ws: FormW[] = [];
      if (ja) {
        const cw = sz * U(0.95, 1.05);
        for (let x = x0; x + cw <= x1 + 0.01; x += cw + U(0, 0.6)) ws.push([x, "字", x + cw]);
        if (full && ws.length > 1) { const d = (x1 - ws[ws.length - 1][2]) / (ws.length - 1); ws.forEach((w, i) => { ws[i] = [w[0] + i * d, w[1], w[2] + i * d]; }); }
        return ws;
      }
      const words: string[] = []; let wsum = 0;
      while (true) { const t = "w".repeat(2 + Math.floor(rnd() * 8)); if (wsum + width(t, sz) + words.length * 0.25 * sz > x1 - x0) break; words.push(t); wsum += width(t, sz); }
      if (!words.length) return ws;
      const even = words.length > 1 ? (x1 - x0 - wsum) / (words.length - 1) : 0;
      let x = x0;
      for (const t of words) { ws.push([x, t, x + width(t, sz)]); x += width(t, sz) + (full ? even : U(0.25, 0.3) * sz); }
      return ws;
    };
    const lines: any[] = [], want: number[] = [];
    for (let i = 0; i < n; i++) {
      const a = left[i], b = right[i];
      const lw = a ? fill(60, a.frac === 1 ? L : 60 + (L - 60) * a.frac, size, a.frac === 1) : [];
      const rx = b ? (b.first ? R : R + indent) : 0;
      const rw = b ? fill(rx, b.frac === 1 ? E : rx + (E - rx) * b.frac, rsize, false) : [];
      if (!lw.length && !rw.length) continue;
      lines.push(formLine(100 + i * 1.7 * Math.max(size, rsize), Math.max(size, rsize), [...lw, ...rw], [...lw.map(() => size), ...rw.map(() => rsize)]));
      want.push(lw.length && rw.length ? lw.length : -1);
    }
    const m = cut(lines);
    lines.forEach((l, i) => { legRows++; const cs = [...(m.get(l) ?? [])]; if (!(want[i] < 0 ? cs.length === 0 : cs.length === 1 && cs[0] === want[i])) legWrong++; });
  }
  eq(legWrong, 0, `两栏说明 ${legRows} 行，每行恰好在右栏起点切一刀`);
  // 4. 极端的排开正文：每行都照抄上一行的一道词距（两边都对齐），词距都在 2.6–3.6 个字之间：不切
  let advLines = 0, advCuts = 0;
  for (let trial = 0; trial < 600; trial++) {
    const size = pick([7, 7.5, 8.4]), x0 = 60, x1 = U(380, 545), n = 2 + Math.floor(rnd() * 4), gap = () => U(2.6, 3.6) * size;
    const lines: any[] = []; let prev: FormW[] | null = null;
    for (let li = 0; li < n; li++) {
      let ws: FormW[] = [];
      if (prev && prev.length > 2) {
        const k = 1 + Math.floor(rnd() * (prev.length - 1)), a0 = prev[k - 1][2], a1 = prev[k][0], lw: FormW[] = [];
        let x = a0;
        while (true) { const t = "w".repeat(2 + Math.floor(rnd() * 8)), w = width(t, size); if (x - w < x0) break; lw.unshift([x - w, t, x]); x -= w + gap(); }
        ws = lw; x = a1;
        while (true) { const t = "w".repeat(2 + Math.floor(rnd() * 8)), w = width(t, size); if (x + w > x1) break; ws.push([x, t, x + w]); x += w + gap(); }
        if (!lw.length) ws = [];
      } else {
        let x = x0;
        while (true) { const t = "w".repeat(2 + Math.floor(rnd() * 8)), w = width(t, size); if (x + w > x1) break; ws.push([x, t, x + w]); x += w + gap(); }
      }
      if (ws.length < 3) break;
      lines.push(formLine(100 + li * 1.67 * size, size, ws)); prev = ws;
    }
    if (lines.length < 2) continue;
    const m = cut(lines);
    for (const l of lines) { advLines++; advCuts += m.get(l)?.size ?? 0; }
  }
  eq(advCuts, 0, `照抄词距的排开正文 ${advLines} 行不切`);
  // 5. OCR 的正文：一般词距，约八分之一的词距是 OCR 留的大空隙（0.8–3 个字），下一行有六成照抄上一行的一道（两边都对齐，只抄一次）。
  //    两行恰好同起同止的窄空隙是弱证据，不切；剩下的是一行里 4 个字以上的大空隙、右端又与上下一行的空隙对齐（同一处起），
  //    这样的切口不超过行数的 1%（这个种子下 2366 行切 6 处；换 6 个种子 0.16%–0.59%；1.2.3 约 0.1%，但两栏说明错 18%）
  let noisyLines = 0, noisyCuts = 0;
  for (let trial = 0; trial < 600; trial++) {
    const size = pick([7, 7.5, 8.4]), x0 = 60, x1 = U(380, 545), n = 2 + Math.floor(rnd() * 5);
    const lines: any[] = []; let odd: Array<[number, number]> = [], copied = false;
    for (let li = 0; li < n; li++) {
      const ws: FormW[] = [], copy: [number, number] | null = odd.length && !copied && rnd() < 0.6 ? pick(odd) : null, mine: Array<[number, number]> = [];
      copied = !!copy;
      let x = x0;
      while (true) {
        const t = "w".repeat(1 + Math.floor(rnd() * 8)), w = width(t, size);
        if (copy && x < copy[0] && x + w > copy[0] - 0.5 * size) {
          const w2 = copy[0] - x; if (w2 > 0.4 * size) ws.push([x, "w".repeat(Math.max(1, Math.round(w2 / (0.55 * size)))), copy[0]]);
          x = copy[1]; mine.push(copy); continue;
        }
        if (x + w > x1) break;
        ws.push([x, t, x + w]);
        const g = rnd() < 0.12 ? U(0.8, 3) * size : U(0.25, 0.32) * size;
        if (g > 0.5 * size) mine.push([x + w, x + w + g]);
        x += w + g;
      }
      if (ws.length < 3) break;
      lines.push(formLine(100 + li * 1.67 * size, size, ws)); odd = mine;
    }
    if (lines.length < 2) continue;
    const m = cut(lines);
    for (const l of lines) { noisyLines++; noisyCuts += m.get(l)?.size ?? 0; }
  }
  assert(noisyCuts <= 0.01 * noisyLines, `OCR 正文 ${noisyLines} 行切了 ${noisyCuts} 处`);
});

await test("线框测线（traceRules）：0°、0.5°、1° 的横线（抗锯齿的、一个像素一阶的）、0.5° 的竖线都测出来，两端位置对（±1 pt）；38 pt 的短线不算 40 pt 的横线", async () => {
  const { traceRules } = await import("../src/services/pdfConvert/scanLayer.js");
  // 1 像素 = 1 pt；线宽 0.75 pt，按 4×4 子像素算覆盖率画灰度（扫描、缩放后的样子）
  const W0 = 600, H0 = 600, box = { x0: 0, y0: 0, x1: W0, y1: H0 }, frames = [{ x0: 20, y0: 20, x1: 580, y1: 580 }];
  const blank = () => new Uint8Array(W0 * H0).fill(255);
  const coverage = (d: Uint8Array, ax: number, ay: number, bx: number, by: number, th: number) => {
    const len = Math.hypot(bx - ax, by - ay), ux = (bx - ax) / len, uy = (by - ay) / len;
    for (let y = Math.floor(Math.min(ay, by) - 2); y <= Math.max(ay, by) + 2; y++) for (let x = Math.floor(Math.min(ax, bx) - 2); x <= Math.max(ax, bx) + 2; x++) {
      let cov = 0;
      for (let a = 0; a < 4; a++) for (let b = 0; b < 4; b++) {
        const px = x + (a + 0.5) / 4 - ax, py = y + (b + 0.5) / 4 - ay, along = px * ux + py * uy;
        if (along >= 0 && along <= len && Math.abs(px * uy - py * ux) <= th / 2) cov++;
      }
      if (cov) d[y * W0 + x] = Math.min(d[y * W0 + x], Math.round(255 * (1 - cov / 16)));
    }
  };
  const steps = (d: Uint8Array, x0: number, y0: number, len: number, deg: number) => {
    const t = Math.tan((deg * Math.PI) / 180);
    for (let x = x0; x < x0 + len; x++) d[Math.round(y0 + (x - x0) * t) * W0 + x] = 0;
  };
  const near = (r: any, x0: number, y0: number, x1: number, y1: number) => Math.abs(r.x0 - x0) <= 1 && Math.abs(r.y0 - y0) <= 1 && Math.abs(r.x1 - x1) <= 1 && Math.abs(r.y1 - y1) <= 1;
  const show = (rs: any[]) => JSON.stringify(rs.map((r) => [r.x0, r.y0, r.x1, r.y1].map((v: number) => Math.round(v * 10) / 10)));
  for (const deg of [0, 0.5, 1]) {
    const dy = 500 * Math.tan((deg * Math.PI) / 180);
    const a = blank(); coverage(a, 50, 100.5, 550, 100.5 + dy, 0.75);
    const ha = traceRules(a, W0, H0, box, frames, "h", 40);
    assert(ha.length === 1 && near(ha[0], 50, 100.5, 550, 100.5 + dy), `${deg}° 抗锯齿的横线：${show(ha)}`);
    const b = blank(); steps(b, 50, 100, 500, deg);
    const hb = traceRules(b, W0, H0, box, frames, "h", 40);
    assert(hb.length === 1 && near(hb[0], 50, 100.5, 550, 100.5 + dy), `${deg}° 一个像素一阶的横线：${show(hb)}`);
  }
  const v = blank(); coverage(v, 300.5, 50, 300.5 + 500 * Math.tan((0.5 * Math.PI) / 180), 550, 0.75);
  const vr = traceRules(v, W0, H0, box, frames, "v", 14);
  assert(vr.length === 1 && near(vr[0], 300.5, 50, 300.5 + 500 * Math.tan((0.5 * Math.PI) / 180), 550), `0.5° 的竖线：${show(vr)}`);
  const c = blank(); for (let x = 100; x < 138; x++) c[100 * W0 + x] = 0;
  eq(show(traceRules(c, W0, H0, box, frames, "h", 40)), "[]", "38 pt 的线不算 40 pt 以上的横线");
  const d = blank(); for (let x = 100; x < 142; x++) d[100 * W0 + x] = 0;
  eq(traceRules(d, W0, H0, box, frames, "h", 40).length, 1, "42 pt 的线算");
});

await test("扫描表单的格（scan-cells.pdf）：竖线先查——两边只隔 6、12、13 pt 的字都分框，框不伸过竖线；横线两边对齐的空隙不是一列、同一格里的才是；竖线的长短按最后一个有墨迹的像素量；文字层两段数字之间的小数点写回文字；识别层的上下标有正例也有反例", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pdf = await fixture("scan-cells.pdf");
  const [pg] = await extractPdf(pdf, { scanBlocks: true });
  const K = 150 / 72;
  // 竖线：x=300 的竖笔 27 像素（13 pt，接缺口的空白不算长度）不到 14 pt 的门槛；x=400 的短竖线从第 708 到第 749 个像素
  const rules = (pg.scan?.formRules ?? []).map((r) => ({ x: (r.x0 + r.x1) / 2, y0: r.y0, y1: r.y1 }));
  assert(!rules.some((r) => Math.abs(r.x - 300) < 3), `13 pt 的竖笔不是竖线：${JSON.stringify(rules.map((r) => [Math.round(r.x), Math.round(r.y0), Math.round(r.y1)]))}`);
  const short = rules.find((r) => Math.abs(r.x - 400) < 2);
  assert(short && Math.abs(short.y0 - 708 / K) < 0.05 && Math.abs(short.y1 - 750 / K) < 0.05, `短竖线的两端是第一个、最后一个有墨迹的像素：${JSON.stringify(short)}`);
  // 小数点：两处写回文字层（一段文字里的、两段文字之间的），在半高的点不写
  eq((pg.scan?.formPoints ?? []).length, 2, `写回两个小数点：${JSON.stringify(pg.scan?.formPoints)}`);
  const bg = decodeGrayPng(pg.scan!.formWords!.background);
  const inkAt = (x: number, y: number) => bg.data[Math.round(y * K) * bg.w + Math.round(x * K)] < 128;
  const dots = pg.spans.filter((sp) => /^(Value 12|Depth 7|Ratio 34)/.test(sp.text));
  eq(dots.map((sp) => sp.text).sort().join(" | "), "Depth 7. | Ratio 34 6 to 1 | Value 12.5 mm", "文字层里的数（点写在 7 后面，右边一段 \"25 m\" 是另一项）");
  // 写回的点从格线图上抹掉了；在半高的点留在图里
  const value = pg.spans.find((sp) => sp.text === "Value 12.5 mm")!, ratio = pg.spans.find((sp) => sp.text.startsWith("Ratio 34"))!;
  const scan = (x0: number, x1: number, y0: number, y1: number) => { for (let y = y0; y <= y1; y += 0.4) for (let x = x0; x <= x1; x += 0.4) if (inkAt(x, y)) return true; return false; };
  assert(!scan(value.x0, value.x1, 403, 405.5), "Value 12.5 的点已从格线图上抹掉");
  assert(scan(ratio.x0, ratio.x1, 400.5, 402.5), "Ratio 34 后在半高的点留在图里");

  const { data, report } = await pdfToDocx(pdf, { mode: "flow", scanBlocks: true });
  eq(report.textCoverage, 1, "文字完整性");
  const xml = new ZipPackage(data).readText("word/document.xml");
  const boxes = [...xml.matchAll(/<wp:anchor (?:(?!<wp:anchor )[\s\S])*?<wp:positionH relativeFrom="page"><wp:posOffset>(-?\d+)<\/wp:posOffset>(?:(?!<wp:anchor )[\s\S])*?<wp:positionV relativeFrom="page"><wp:posOffset>(-?\d+)<\/wp:posOffset>(?:(?!<wp:anchor )[\s\S])*?<wp:extent cx="(\d+)"(?:(?!<wp:anchor )[\s\S])*?<w:txbxContent>([\s\S]*?)<\/w:txbxContent>/g)]
    .map((m) => ({ x: +m[1] / 12700, y: +m[2] / 12700, r: (+m[1] + +m[3]) / 12700, inner: m[4], text: m[4].replace(/<[^>]+>/g, "") }))
    .sort((a, b) => a.y - b.y || a.x - b.x);
  const row = (y0: number, y1: number) => boxes.filter((b) => b.y > y0 && b.y < y1);
  // 第 1 格：四个框，每框的文字、左边和右边都按格（右边不伸过竖线 200 / 330 / 460、外框 545）
  const cells = row(85, 100);
  eq(cells.map((b) => b.text).join(" | "), "Cell one | Cell two ends here | Cell three ends | Cell four", "竖线两边只隔 6、12、13 pt 的字都分框");
  const left = [0, 203, 336, 466.5];
  for (const [k, edge] of [200, 330, 460, 545].entries()) {
    const b = cells[k];
    assert(b.r <= edge - 1 && b.r > edge - 2, `第 ${k + 1} 个框的右边停在竖线 ${edge} 前 1.5 pt：${b.r.toFixed(2)}`);
    if (k) assert(Math.abs(b.x - left[k]) < 0.05, `第 ${k + 1} 个框在原位：${b.x}`);
  }
  // 上下标：化学式下标、幂、脚注号是上下标；比标题略小、基线略低的 INID 代码不是
  const sub = row(130, 145)[0].inner, sup = row(146, 160)[0].inner, note = row(161, 175)[0].inner, inid = row(176, 190)[0].inner;
  assert(/<w:vertAlign w:val="subscript"\/><\/w:rPr><w:t[^>]*>2<\/w:t>/.test(sub), `H₂O 的 2 是下标：${sub.replace(/<[^>]+>/g, "")}`);
  assert(/<w:vertAlign w:val="superscript"\/><\/w:rPr><w:t[^>]*>3<\/w:t>/.test(sup), "10³ 的 3 是上标");
  assert(/<w:vertAlign w:val="superscript"\/><\/w:rPr><w:t[^>]*>1<\/w:t>/.test(note), "脚注号 1 是上标");
  assert(!inid.includes("w:vertAlign"), "INID 代码 (51) 不是上下标");
  // 横线上下两格：空隙同起同止也不是一列，每行一个框；同一格里的两行，空隙同起同止是一列，每行两个框
  eq(row(205, 215).map((b) => b.text).join(" | "), "1111 2222 5555 6666", "横线上面一格的一行不切开");
  eq(row(235, 245).map((b) => b.text).join(" | "), "3333 4444 7777 8888", "横线下面一格的一行不切开");
  const same = row(265, 290);
  eq(same.map((b) => `${b.text}@${b.x.toFixed(1)}`).join(" | "), "1111 2222@60.0 | 5555 6666@160.0 | 3333 4444@60.0 | 7777 8888@160.0", "同一格里成列的两行各两个框");
  // 小数点：框里是 "12.5"、"7.25"，在半高的点不当小数点
  eq(row(390, 400).map((b) => b.text).join(" | "), "Value 12.5 mm | Ratio 34 6 to 1", "一段文字里的小数点写回");
  eq(row(405, 415).map((b) => b.text).join(" | "), "Depth 7.25 m", "两段文字之间的小数点写回");
});

await test("整页 1 位图像蒙版的扫描页（scan-stencil.pdf）：eCopy 等把黑白扫描页写成 /ImageMask，按扫描页拆成文字块；150 dpi、/Decode [1 0]、CCITT G4 的也认；扫描页与文字页混排；位取反、/Decode 相反的两页像素相同；只有页码可选的扫描页照样拆块、页码保留一次；角上的印章、36 dpi 的底纹、被裁得只剩一角的整页蒙版仍按蒙版", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pdf = await fixture("scan-stencil.pdf");
  const pages = await extractPdf(pdf, { scanBlocks: true });
  // 第 1、2、5、6、7 页：整页蒙版是扫描页（10 号股东协议原先 0 段 0 图）；图是白底黑字（/Decode [1 0] 也一样）；
  // 第 5 页与原件同样是 300 dpi、CCITT G4 编码
  for (const n of [0, 1, 4, 5, 6]) {
    const pg = pages[n];
    assert(pg.scan, `第 ${n + 1} 页按扫描页处理`);
    eq(pg.images.length, 1, `第 ${n + 1} 页的扫描图记为一张图`);
    eq(pg.masks?.length ?? 0, 0, `第 ${n + 1} 页的蒙版不再进合成`);
    const gray = decodeGrayPng(Buffer.from(pg.images[0].png));
    let dark = 0;
    for (let i = 0; i < gray.data.length; i++) if (gray.data[i] < 128) dark++;
    assert(dark > 0 && dark / gray.data.length < 0.1, `第 ${n + 1} 页白底深色字：深色像素 ${(100 * dark / gray.data.length).toFixed(2)}%`);
  }
  // 第 3 页：文字层的页，角上 1 英寸的印章蒙版不是扫描页；第 4 页：每英寸 36 像素的整页蒙版是底纹
  assert(!pages[2].scan && (pages[2].masks?.length ?? 0) === 1 && pages[2].spans.length === 2, "印章照旧是蒙版，文字照读");
  assert(!pages[3].scan && (pages[3].masks?.length ?? 0) === 1, "36 dpi 的整页蒙版不当扫描页");
  // 第 6 页与第 1 页看起来一样（位取反、/Decode [1 0]）：交给扫描层的像素逐个相同，没有重复取反
  const a = decodeGrayPng(Buffer.from(pages[0].images[0].png)), b = decodeGrayPng(Buffer.from(pages[5].images[0].png));
  eq(`${a.w}x${a.h}`, `${b.w}x${b.h}`, "两页扫描图一样大");
  let differ = 0;
  for (let i = 0; i < a.data.length; i++) if (a.data[i] !== b.data[i]) differ++;
  eq(differ, 0, "两页扫描图的像素逐个相同");
  // 第 7 页：文字层只有页码，正文在图里（文字层与图里的字各是各的），按扫描页拆块
  assert(pages[6].scan?.separateText && (pages[6].scan?.textBlocks?.blocks.length ?? 0) >= 2, "只有页码可选的扫描页拆块");
  // 第 8 页：整页大小的蒙版被取景框裁得只剩一角，不当扫描页
  assert(!pages[7].scan && (pages[7].masks?.length ?? 0) === 1, "被裁得只剩一角的整页蒙版仍是蒙版");

  const { data, report } = await pdfToDocx(pdf, { mode: "flow", scanBlocks: true });
  eq(JSON.stringify(report.scanPages?.blocks), "[1,2,5,6,7]", `扫描页报告给应用：${JSON.stringify(report.scanPages)}`);
  eq(JSON.stringify(report.scanPages?.text), "[]", "没有一页当成文字画在扫描图上");
  const xml = new ZipPackage(data).readText("word/document.xml");
  const blocks = [...xml.matchAll(/pdf2word-text (\d+)\.\d+/g)].map((m) => +m[1]);
  assert(blocks.filter((p) => p === 1).length >= 3 && blocks.some((p) => p === 2) && blocks.filter((p) => p === 5).length >= 2,
    `三页都拆成文字块：${blocks.join(",")}`);
  assert(xml.includes("Signed for and on behalf of the Company."), "第 3 页的文字在");
  // 第 7 页的页码：原样放进自己的文本框（pdf2word-native 7.1），只出现一次
  eq((xml.match(/- 7 -/g) ?? []).length, 1, "页码保留一次");
  assert(/name="pdf2word-native 7\.1"/.test(xml), "页码在自己的文本框里");
});

await test("封面居中、靠右的行（cover-center.pdf）：版心被一页超宽的表格撑宽时，按正文栏判断居中、靠右，中轴与右界原样保留；另设页边距的封面上共用一条中轴的几行也居中；缩进一栏里自成一段的末行、地址行、签署栏、两侧留白相差 5 pt 的单行仍左对齐", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("cover-center.pdf");
  const text = (p: string) => (p.match(/<w:t[^>]*>[^<]*<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, "")).join("").replace(/&amp;/g, "&");
  for (const mode of ["flow", "exact"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    eq(report.textCoverage, 1, `${mode}：文字完整`);
    const xml = new ZipPackage(data).readText("word/document.xml");
    // 各节页边距相同：左 70 pt，右界 542 pt（被第 3 页的表格撑宽）
    const mar = [...xml.matchAll(/<w:pgMar w:top="\d+" w:right="(\d+)" w:bottom="\d+" w:left="(\d+)"/g)].map((m) => [+m[1], +m[2]]);
    const pgW = +(xml.match(/<w:pgSz w:w="(\d+)"/)?.[1] ?? 0);
    assert(mar.length > 0 && mar.every(([r, l]) => r === mar[0][0] && l === mar[0][1]), `${mode}：各节页边距相同：${JSON.stringify(mar)}`);
    const [mr, ml] = mar[0];
    const paras = xml.replace(/<w:tbl>[\s\S]*?<\/w:tbl>/g, "").match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? [];
    const find = (t: string) => {
      const p = paras.find((x) => text(x).trim() === t);
      assert(p, `${mode}：有一段“${t}”：${JSON.stringify(paras.map(text).filter(Boolean))}`);
      const jc = p!.match(/<w:jc w:val="(\w+)"\/>/)?.[1] ?? "left";
      const indL = +(p!.match(/<w:ind [^>]*w:left="(-?\d+)"/)?.[1] ?? 0), indR = +(p!.match(/<w:ind [^>]*w:right="(-?\d+)"/)?.[1] ?? 0);
      return { jc, axis: (ml + indL + pgW - mr - indR) / 40, right: (pgW - mr - indR) / 20 };
    };
    // 第 1 页：标题、当事人、“– and –”、日期居中，中轴 297.85 pt；“Execution Copy”靠右，右界 525.7 pt
    for (const t of ["SUBSCRIPTION AGREEMENT", "AMONG", "NORTHWIND EDUCATION GROUP LIMITED", "THE ENTITIES LISTED IN SCHEDULE I-A",
      "LARKSPUR EDUCATION INVESTMENTS I, L.P.", "– and –", "D. E. SHORE COMPOSITE INVESTMENTS ASIA 8 (CAYMAN) LIMITED", "DATED AS OF JANUARY 18, 2012"]) {
      const p = find(t);
      eq(p.jc, "center", `${mode}：“${t}”居中`);
      assert(Math.abs(p.axis - 297.85) <= 1, `${mode}：“${t}”的中轴在 297.85 pt：${p.axis}`);
    }
    const ec = find("Execution Copy");
    eq(ec.jc, "right", `${mode}：“Execution Copy”靠右`);
    assert(Math.abs(ec.right - 525.7) <= 1, `${mode}：“Execution Copy”的右界在 525.7 pt：${ec.right}`);
    // 第 4 页：按 288 pt 中轴居中的三行
    for (const t of ["EXHIBIT A", "Form of Director Indemnification Agreement", "for the Series B Director"]) {
      const p = find(t);
      eq(p.jc, "center", `${mode}：“${t}”居中`);
      assert(Math.abs(p.axis - 288) <= 1, `${mode}：“${t}”的中轴在 288 pt：${p.axis}`);
    }
    // 反例：地址行、签署栏、独自一行但两侧留白相差 5 pt 的说明不居中；缩进一栏里排满到右界的定义条款行不靠右
    for (const t of ["35/F, Harbour Tower", "3 Garden Road", "Central, Hong Kong", "By: ______________________", "Name: Jane Doe",
      "Amounts are stated in United States dollars."]) eq(find(t).jc, "left", `${mode}：“${t}”仍左对齐`);
    assert(!paras.some((p) => /DESCO LLC/.test(text(p)) && /<w:jc w:val="right"\/>/.test(p)), `${mode}：排满到右界的定义条款行不靠右`);
    // 第 3 页页首接排的末行“and the Restated M&A;”两侧留白相差不到 1 pt，以分号结尾：不居中
    // （可编辑排版并进上一页的那一段，逐行一致模式自成一段）
    assert(!paras.some((p) => text(p).includes("and the Restated M&A;") && /<w:jc w:val="center"\/>/.test(p)), `${mode}：接排的末行不居中`);
  }
});

await test("跨页、跨行断开的句子（split-clauses.pdf）：版心被超宽的表格撑宽时，末行排到正文右界的条款与下一页的续行合成一段；以句号收尾的条款、新编号的条款不合并；释义表里词条长、两端对齐拉开词距的释义仍在表里；跨页的最后一条释义的末行并进上一页表格的那一格", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("split-clauses.pdf");
  const text = (p: string) => (p.match(/<w:t[^>]*>[^<]*<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, "")).join("").replace(/&amp;/g, "&");
  for (const mode of ["flow", "exact"] as const) {
    const { report } = await pdfToDocx(pdf, { mode });
    eq(report.textCoverage, 1, `${mode}：文字完整`);
  }
  const { data } = await pdfToDocx(pdf, { mode: "flow" });
  const xml = new ZipPackage(data).readText("word/document.xml");
  const body = xml.replace(/<w:tbl>[\s\S]*?<\/w:tbl>/g, "");
  const paras = (body.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).map(text).filter((t) => t.trim());
  const has = (t: string) => paras.some((p) => p.includes(t));
  // (E) 的末行停在“notice to any”，排到正文右界 525.5 pt（版心被第 6 页的表格撑到 556）：与下一页的续行合成一段
  assert(has("notice to any third parties (including Governmental Approvals)"), `(E) 与续行合成一段：${JSON.stringify(paras.filter((p) => /notice to any|third parties/.test(p)))}`);
  // 不缩进的正文末行排满、停在“the”：与下一页小写起排的续行合成一段
  assert(has("a certified copy of the register of members of the Company"), "页末正文与续行合成一段");
  // (F) 末行排满但以句号收尾，下一页是新编号 (G)：各自成段
  assert(paras.some((p) => p.startsWith("(G)")) && !paras.some((p) => p.includes("Closing Date.") && p.includes("(G)")), "(F)、(G) 各自成段");
  // 释义表：每条一行两格；长词条、两端对齐拉开词距的释义都在表里，释义完整
  const cells = [...xml.matchAll(/<w:tc>[\s\S]*?<\/w:tc>/g)].map((m) => text(m[0]).trim());
  const cell = (t: string) => cells.findIndex((c) => c === t);
  for (const term of ["“Golden Apple Project”", "“Intellectual Property Rights”", "“Material Contract”", "“Note Conversion Shares”"]) {
    assert(cell(term) >= 0, `“${term}”自成一格：${JSON.stringify(cells.slice(0, 30))}`);
  }
  assert(cells[cell("“Golden Apple Project”") + 1]?.startsWith("means the Golden Apple Center") && cells[cell("“Golden Apple Project”") + 1]?.endsWith("certain other parties;"), "Golden Apple Project 的释义在右格、完整");
  assert(cells[cell("“Intellectual Property Rights”") + 1]?.includes("therefor, inventions, discoveries, improvements, concepts, innovations"), "两端对齐拉开词距的一行仍在释义格里");
  // 跨页：上一页最后一条释义停在“the full”，这一页页首独自一行“principal amount of the Note;”：并进那一格
  assert(cells[cell("“Note Conversion Shares”") + 1]?.endsWith("conversion of the full principal amount of the Note;"), `跨页的释义末行并进那一格：${cells[cell("“Note Conversion Shares”") + 1]}`);
  assert(!paras.some((p) => p.trim() === "principal amount of the Note;"), "续行不再单独成段");
  assert(!paras.some((p) => /Rights”|inventions/.test(p)), "释义表的行没有落到正文里");
});

await test("扫描页分块（scan-pages.pdf）：行间的碎墨迹不把行距算小，整段条款是一块、末行不单独成块；字母连成一片的词、目录里连在一起的粗体大写仍是字，墨迹都进了块；签署页、附表页按块翻译，手写签名留在底图上；附图页仍整页留图；不分块时附表页仍是附图", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pdf = await fixture("scan-pages.pdf");
  const pages = await extractPdf(pdf, { scanBlocks: true });
  /** 底图上一块范围（pt）里的深色像素数 */
  const inkIn = (png: Uint8Array, x0: number, y0: number, x1: number, y1: number) => {
    const g = decodeGrayPng(Buffer.from(png));
    const sx = g.w / 595, sy = g.h / 842;
    let n = 0;
    for (let y = Math.round(y0 * sy); y < Math.round(y1 * sy); y++) for (let x = Math.round(x0 * sx); x < Math.round(x1 * sx); x++) if (g.data[y * g.w + x] < 128) n++;
    return n;
  };
  // 第 1 页：6.4 十二行是一块（原先末行单独成块），字号按行距、字高算不小于 12 pt；6.5 三行也是一块
  const t1 = pages[0].scan?.textBlocks;
  assert(t1, "第 1 页拆块");
  const c64 = t1!.blocks.filter((b) => b.y1 > 110 && b.y0 < 290 && b.x1 > 300);
  eq(c64.length, 1, `6.4 是一块：${JSON.stringify(c64.map((b) => [b.y0, b.y1, b.lines]))}`);
  eq(c64[0].lines, 12, "6.4 十二行");
  assert(c64[0].size >= 12, `6.4 的字号 ${c64[0].size}`);
  const c65 = t1!.blocks.filter((b) => b.y0 > 290 && b.y1 < 360);
  eq(c65.length, 1, "6.5 是一块");
  eq(c65[0].lines, 3, "6.5 三行");
  // 字母连成一片的“Shareholdings”（升部到降部比 1.8 个字高高）：墨迹在块里，底图上 6.4 的范围里没有字
  eq(inkIn(t1!.background, 105, 105, 530, 290), 0, "6.4 的字都进了块");
  // 第 2 页：签署页拆块；手写签名的大笔画留在底图上，没有块盖住
  const t2 = pages[1].scan?.textBlocks;
  assert(t2, "签署页拆块");
  for (const top of [140, 350, 560]) {
    assert(inkIn(t2!.background, 330, top - 8, 455, top + 30) > 500, `签名（${top}）留在底图上`);
    assert(!t2!.blocks.some((b) => b.x1 > 345 && b.x0 < 445 && b.y1 > top && b.y0 < top + 25), `没有块盖住签名（${top}）`);
  }
  // 第 3 页：附表页拆块（表格线留在底图上），表里的名称各在块里
  const t3 = pages[2].scan?.textBlocks;
  assert(t3 && t3.blocks.length >= 10, `附表页拆块：${t3?.blocks.length}`);
  // 第 5 页：目录页，粗体大写连在一起的标题都进了块
  const t5 = pages[4].scan?.textBlocks;
  assert(t5, "目录页拆块");
  eq(inkIn(t5!.background, 105, 88, 300, 300), 0, "目录标题的字都进了块");
  // 报告：分块时第 1、2、3、5 页拆块，第 4 页是附图；不分块时附表页仍是附图（整页换成识别出的段落会丢掉表格线）
  const withBlocks = (await pdfToDocx(pdf, { mode: "flow", scanBlocks: true })).report.scanPages;
  eq(JSON.stringify(withBlocks?.blocks), "[1,2,3,5]", `分块：${JSON.stringify(withBlocks)}`);
  eq(JSON.stringify(withBlocks?.picture), "[4]", "附图页整页留图");
  const plain = (await pdfToDocx(pdf, { mode: "flow" })).report.scanPages;
  eq(JSON.stringify(plain?.picture), "[3,4]", `不分块：${JSON.stringify(plain)}`);
});

await test("签署页的见证人（scan-witness.pdf）：手写签名里断开的大写 H、X 不排进旁边“in the presence of:”那一块（块换成译文时会一起抹掉）；断成六七块、没有长笔画的签名整个留在底图上；签名降部碰到的印刷姓名“HUANG XIAOJING”整行留在底图上，不拆成一半在块里、一半在底图上；见证人的职务、签署栏各行仍在块里", async () => {
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pages = await extractPdf(await fixture("scan-witness.pdf"), { scanBlocks: true });
  const t = pages[0].scan?.textBlocks;
  assert(t, "签署页拆块");
  const g = decodeGrayPng(Buffer.from(t!.background));
  const sx = g.w / pages[0].width, sy = g.h / pages[0].height;
  const ink = (x0: number, y0: number, x1: number, y1: number) => {
    let n = 0;
    for (let y = Math.round(y0 * sy); y < Math.round(y1 * sy); y++) for (let x = Math.round(x0 * sx); x < Math.round(x1 * sx); x++) if (g.data[y * g.w + x] < 128) n++;
    return n;
  };
  for (const base of [208, 508]) {
    const x = 171.9;  // “in the presence of:”的行尾后 6.5 pt
    assert(ink(x - 1, base - 12, x + 11, base + 8) > 300, `手写的 H 留在底图上（${base}）：${ink(x - 1, base - 12, x + 11, base + 8)}`);
    assert(ink(x + 49, base - 12, x + 61, base + 9) > 300, `手写的 X 留在底图上（${base}）`);
    eq(ink(70, base - 9, 163, base + 3), 0, `“in the presence of:”在块里（${base}）`);
    const left = ink(155, base + 23, 205, base + 33), right = ink(205, base + 23, 265, base + 33);
    assert(left > 1000 && right > 1000, `姓名整行留在底图上，不拆开（${base}）：左 ${left}、右 ${right}`);
    assert(!t!.blocks.some((b) => b.y0 < base + 32 && b.y1 > base + 24 && b.x1 > 160 && b.x0 < 260), `没有块盖住姓名的一部分（${base}）`);
    eq(ink(146, base + 38, 280, base + 48), 0, `职务“Solicitor, Hong Kong SAR”在块里（${base}）`);
    eq(ink(70, base - 53, 230, base - 12), 0, `签署栏各行在块里（${base}）`);
  }
  // 第三组：断成六七块、每块像一个大号字母的签名（2026-12-01 复测，股东协议第 24 页第 4 位见证人）：各块都留在底图上，
  // 没有块盖住签名；“in the presence of:”、姓名、职务仍在块里
  {
    const base = 698, x = 171.9;
    const sig = ink(x - 1, base - 12, x + 104, base + 23);
    assert(sig > 3000, `断开的签名留在底图上：${sig}`);
    for (const [a, b] of [[x - 1, x + 11], [x + 27, x + 43], [x + 49, x + 61], [x + 64, x + 79], [x + 81, x + 103]]) {
      assert(ink(a, base - 12, b, base + 23) > 150, `签名的每一块都在（${a.toFixed(0)}–${b.toFixed(0)}）`);
    }
    eq(ink(70, base - 9, 163, base + 3), 0, "“in the presence of:”在块里（698）");
    // 没有由签名笔画组成的块（从签名这一带起头的块）；上面签署栏那一块的框伸到“INVESTMENTS LIMITED”的行尾、盖到签名的上半，
    // 但块图里没有签名的笔画（换成译文时不抹掉它们）
    assert(!t!.blocks.some((b) => b.x1 > x + 2 && b.x0 < x + 102 && b.y0 > base - 14 && b.y0 < base + 20), `没有块盖住签名：${JSON.stringify(t!.blocks.filter((b) => b.y1 > base - 8 && b.y0 < base + 20).map((b) => [b.x0, b.y0, b.x1, b.y1].map(Math.round)))}`);
    for (const b of t!.blocks.filter((b) => b.x1 > x + 2 && b.x0 < x + 102 && b.y1 > base - 8 && b.y0 < base + 20)) {
      const crop = decodeGrayPng(Buffer.from(b.png));
      const cx = (X: number) => Math.max(0, Math.min(crop.w, Math.round(((X - b.x0) / (b.x1 - b.x0)) * crop.w)));
      const cy = (Y: number) => Math.max(0, Math.min(crop.h, Math.round(((Y - b.y0) / (b.y1 - b.y0)) * crop.h)));
      let n = 0;
      for (let r = cy(base - 12); r < cy(base + 23); r++) for (let c = cx(x + 2); c < cx(x + 104); c++) if (crop.data[r * crop.w + c] < 128) n++;
      eq(n, 0, `块图里没有签名的笔画（${[b.x0, b.y0, b.x1, b.y1].map(Math.round)}）`);
    }
    eq(ink(146, base + 38, 280, base + 48), 0, "职务“Solicitor, Hong Kong SAR”在块里（698）");
  }
});

await test("首行缩进的段落（scan-indent.pdf，2026-12-01 股东协议首句、专利权利要求）：缩进的首行与回到左边距的下一行是一块（只有一小截的末行也是），不拆成两块分开翻译；只占半行的小标题、居中的标题与下面的正文仍是两块；悬挂缩进的一条（一排 i 上的点不算一行）是一块；段间没有空行时，以句点收尾的末行与下一段缩进的首行分成两块（权利要求一条一块），以冒号收尾的不分", async () => {
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pages = await extractPdf(await fixture("scan-indent.pdf"), { scanBlocks: true });
  const blocks = pages[0].scan?.textBlocks?.blocks ?? [];
  const at = (y: number, x = 300) => blocks.find((b) => b.y0 <= y && b.y1 >= y && b.x0 <= x && b.x1 >= x);
  const show = (b: any) => JSON.stringify(b && { box: [b.x0, b.y0, b.x1, b.y1].map(Math.round), lines: b.lines });
  const first = at(97), second = at(112, 100);
  assert(first && first === second && first.lines === 2, `首句两行一块：${show(first)} ${show(second)}`);
  const three = at(147);
  assert(three && three === at(176) && three.lines === 3, `三行的段一块：${show(three)}`);
  const caption = at(212, 130);
  assert(caption && caption.lines === 1 && caption !== at(226), `“Definitions.”自成一块：${show(caption)}`);
  const item = at(277, 200);
  assert(item && item === at(305) && item.lines === 3, `悬挂缩进的一条一块：${show(item)}`);
  const recitals = at(341);
  assert(recitals && recitals.lines === 1 && recitals.align === "center" && recitals !== at(356), `“RECITALS”自成一块、居中：${show(recitals)}`);
  // 第 2 页：权利要求，段与段之间没有空行（US20040163766A1 第 25 页）
  const claims = (pages[1].scan?.textBlocks?.blocks ?? []).map((b) => [Math.round(b.y0), Math.round(b.y1), b.lines]);
  const lines = claims.map((c) => c[2]);
  eq(JSON.stringify(lines), JSON.stringify([3, 1, 2, 2, 2, 2]), `末项、2、3、4、5、(b) 各是一块：${JSON.stringify(claims)}`);
  // 第 3 页：版式相同的两行，上一行以句点收尾的拆成两块，以冒号收尾的（下点是这一行最右边的墨迹）不拆（2026-12-01 发布前审查）
  const pairs = (pages[2].scan?.textBlocks?.blocks ?? []).map((b) => [Math.round(b.y0), b.lines]);
  eq(JSON.stringify(pairs.map((p) => p[1])), JSON.stringify([2, 2, 4, 2, 2, 4]), `句点拆、冒号不拆（12 pt、10 pt）：${JSON.stringify(pairs)}`);
});

await test("封面、目录与正文首页的版式（scan-cover.pdf）：封面的标题与各方名称居中、粗体，“among”“and”居中、常规体；目录各条的字号相同（引导点不算字高）、靠左；标题与“RECITALS”整行划线、居中，下划线跟着字从底图上抹掉；条款开头带下划线的小标题记为首行的一段；正文不是粗体", async () => {
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pages = await extractPdf(await fixture("scan-cover.pdf"), { scanBlocks: true });
  const blocks = (i: number) => pages[i].scan?.textBlocks?.blocks ?? [];
  const at = (i: number, y: number, x = 300) => blocks(i).find((b) => b.y0 <= y && b.y1 >= y && b.x0 <= x && b.x1 >= x);
  const show = (b: any) => JSON.stringify(b && { box: [b.x0, b.y0, b.x1, b.y1].map(Math.round), size: b.size, align: b.align, bold: b.bold, underline: b.underline });
  // 封面
  for (const y of [195, 309, 348, 389, 469]) {
    const b = at(0, y);
    assert(b?.align === "center" && b.bold, `封面第 ${y} pt 一行居中、粗体：${show(b)}`);
  }
  // Word 里：块图所在的 run 带 w:b（换成文字时沿用），段落居中
  {
    const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
    const xml = new ZipPackage((await pdfToDocx(await fixture("scan-cover.pdf"), { mode: "flow", scanBlocks: true, pages: [1] })).data).readText("word/document.xml");
    const box = (xml.match(/<wp:anchor[\s\S]*?<\/wp:anchor>/g) ?? []).find((a) => /name="pdf2word-block 1\.1"/.test(a));
    assert(box && /<w:jc w:val="center"\/>/.test(box) && /<w:rPr>[^]*?<w:b\/>[^]*?<\/w:rPr><w:drawing>/.test(box), `封面标题的框：居中、图的 run 粗体`);
    assert(/&quot;bold&quot;:true/.test(box!), "descr 写明粗体");
  }
  // 块图的白底透明（盖到签名一角的块留着原图时，不遮住签名）
  {
    const png = Buffer.from(blocks(0)[0].png);
    let at = 8, trns = "";
    while (at < png.length) { const len = png.readUInt32BE(at), type = png.toString("ascii", at + 4, at + 8); if (type === "tRNS") trns = png.subarray(at + 8, at + 8 + len).toString("hex"); at += 12 + len; }
    assert(trns === (png[24] === 1 ? "0001" : "00ff"), `块图带白色透明：${trns}`);
  }
  for (const y of [270, 428]) {
    const b = at(0, y);
    assert(b?.align === "center" && !b.bold, `“among”“and”居中、常规体（${y}）：${show(b)}`);
  }
  // 目录
  const rows = blocks(1).filter((b) => Math.abs(b.x0 - 108) <= 3 && b.y0 >= 85 && b.y1 <= 245);
  eq(rows.length, 8, "八条目录");
  const sizes = rows.map((b) => b.size);
  assert(Math.max(...sizes) - Math.min(...sizes) <= 0.01 && Math.min(...sizes) >= 10, `目录各条字号相同：${sizes.join(", ")}`);
  assert(rows.every((b) => b.align === "left" && b.bold), `目录各条靠左、粗体：${rows.map(show).join(" ")}`);
  assert(at(1, 52)?.align === "center", `“TABLE OF CONTENTS”居中：${show(at(1, 52))}`);
  assert(!at(1, 270, 100)?.bold, `常规体的“SCHEDULE 1”不是粗体：${show(at(1, 270, 100))}`);
  // 正文首页
  const title = at(2, 77);
  assert(title?.align === "center" && title.bold && title.underline === "all", `标题居中、粗体、整行划线：${show(title)}`);
  const recitals = at(2, 175);
  assert(recitals?.align === "center" && !recitals.bold && recitals.underline === "all", `“RECITALS”居中、常规体、整行划线：${show(recitals)}`);
  const g = decodeGrayPng(Buffer.from(pages[2].scan!.textBlocks!.background));
  const sx = g.w / pages[2].width, sy = g.h / pages[2].height;
  let ink = 0;
  for (const [x0, y0, x1, y1] of [[200, 80, 396, 87], [264, 176, 332, 184], [104, 278, 170, 294]]) {
    for (let y = Math.round(y0 * sy); y < Math.round(y1 * sy); y++) for (let x = Math.round(x0 * sx); x < Math.round(x1 * sx); x++) if (g.data[y * g.w + x] < 128) ink++;
  }
  eq(ink, 0, "下划线不留在底图上");
  const defs = at(2, 284, 130);
  assert(Array.isArray(defs?.underline) && defs!.underline[0] > 0.3 && defs!.underline[1] > 0.95, `“1.1 Definitions.”划线从条号后起：${show(defs)}`);
  const lead = at(2, 340, 200);
  assert(Array.isArray(lead?.underline) && lead!.underline[0] < 0.15 && lead!.underline[1] > 0.35 && lead!.underline[1] < 0.6, `小标题是首行的一段：${show(lead)}`);
  for (const y of [120, 210]) {
    const b = at(2, y);
    assert(b && !b.bold && !b.underline && b.align !== "center", `正文常规体、不划线、不居中（${y}）：${show(b)}`);
  }
});

await test("“标签：值”清单与股权表（label-lists.pdf）：带编号、单倍行距的公司详情清单写成编号｜标签｜冒号｜值的表，折行的值留在本行；子公司清单的中文名在名称格里；股权表折行的股东名称并成一格；从正文左界起排的清单写成表后，标题仍居中", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("label-lists.pdf");
  const text = (p: string) => (p.match(/<w:t[^>]*>[^<]*<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, "")).join("").replace(/&amp;/g, "&");
  for (const mode of ["flow", "exact"] as const) eq((await pdfToDocx(pdf, { mode })).report.textCoverage, 1, `${mode}：文字完整`);
  const xml = new ZipPackage((await pdfToDocx(pdf, { mode: "flow" })).data).readText("word/document.xml");
  const tables = (xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/g) ?? []).map((tb) => (tb.match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) ?? []).map((tr) =>
    (tr.match(/<w:tc>[\s\S]*?<\/w:tc>/g) ?? []).map((tc) => text(tc).trim())));
  const details = tables.find((tb) => tb.some((row) => row.includes("Registered Office")));
  assert(details, `公司详情是表：${JSON.stringify(tables.map((tb) => tb[0]))}`);
  eq(details!.length, 10, "十行");
  eq(JSON.stringify(details![0]), JSON.stringify(["1.", "Name", ":", "NIT Education Group Limited"]), "编号｜标签｜冒号｜值");
  const row = (label: string) => details!.find((r) => r[1] === label);
  assert(row("Registered Office")?.[3] === "P.O. Box, Walker House, 87 Mary Street, George Town, Grand Cayman, KY1-9005, Cayman Islands,", `折行的值在本行：${JSON.stringify(row("Registered Office"))}`);
  assert(row("Authorized Share Capital")?.[3]?.startsWith("US$1,021,360 divided"), "折行的标签、值都在本行");
  eq(row("Registered Agent")?.[0], "10.", "第 10 条的编号与标签分开");
  const subs = tables.find((tb) => tb.some((r) => r.includes("NIT Consulting Limited")));
  assert(subs && subs.length === 12, `子公司清单十二行：${subs?.length}`);
  assert(subs!.some((r) => r[1] === "Beijing International School (北京市朝阳区爱迪外国语学校)" && r[2] === "(PRC)"), "中文名在名称格里");
  const holders = tables.find((tb) => tb.some((r) => r[0] === "Total"));
  assert(holders, "股权表");
  for (const name of ["James Tan (options granted under 2011 Equity Incentive Plan)", "Ming Capital Partners EF I Limited", "Welkin Education Investments I, L.P."]) {
    assert(holders!.some((r) => r[0] === name && r[1] && r[2]), `“${name}”一格，数量、比例在同一行：${JSON.stringify(holders)}`);
  }
  assert(!holders!.some((r) => /^(?:under 2011|Plan\)|Limited|I, L\.P\.)$/.test(r[0])), "没有只剩名称续行的行");
  const paras = xml.replace(/<w:tbl>[\s\S]*?<\/w:tbl>/g, "").match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? [];
  for (const t of ["SCHEDULE I-C", "SCHEDULE II", "SHAREHOLDING STRUCTURE"]) {
    const p = paras.find((x) => text(x).trim() === t);
    assert(p && /<w:jc w:val="center"\/>/.test(p), `“${t}”居中`);
  }
});

await test("股权表里只有名称一栏有字的行（cap-table.pdf）：有证据才并进上一行的名称（括号没闭合、只剩公司后缀、首行放不下下一个词而名称在续行写完）；没有数量的独立股东（eBay、Beta Growth）各占一行，数量不归错人；名称跨四行整格合并；小计下面的分组表头另起一行", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("cap-table.pdf");
  const text = (p: string) => (p.match(/<w:t[^>]*>[^<]*<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, "")).join("").replace(/&amp;/g, "&");
  for (const mode of ["flow", "exact"] as const) eq((await pdfToDocx(pdf, { mode })).report.textCoverage, 1, `${mode}：文字完整`);
  const xml = new ZipPackage((await pdfToDocx(pdf, { mode: "flow" })).data).readText("word/document.xml");
  const tables = (xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/g) ?? []).map((tb) => (tb.match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) ?? []).map((tr) =>
    (tr.match(/<w:tc>[\s\S]*?<\/w:tc>/g) ?? []).map((tc) => text(tc).trim())));
  const holders = tables.find((tb) => tb.some((r) => r[0] === "Total"));
  assert(holders, `股权表：${JSON.stringify(tables)}`);
  const body = holders!.slice(holders!.findIndex((r) => r[0] === "Alpha Holdings"));
  const expected = [
    ["Alpha Holdings", "7,000,000", "70.00%"],
    ["eBay", "", ""],
    ["Kevin Yung (options granted under 2011 Equity Incentive Plan, vesting shares)", "269,689", "2.70%"],
    ["Subtotal", "7,269,689", ""],
    ["", "No. of Series A Preferred Shares", ""],
    ["D. E. Shaw Composite Investments Asia 8 (Cayman) Limited", "2,621,976", "26.22%"],
    ["Sigma Education Holdings", "100,000", "1.00%"],
    ["Beta Growth", "", ""],
    ["Welkin Education Investments I, L.P.", "8,689", "0.08%"],
    ["Total", "10,000,000", "100%"],
  ];
  eq(body.length, expected.length, `行数：${JSON.stringify(body)}`);
  for (const [k, row] of expected.entries()) eq(JSON.stringify(body[k]), JSON.stringify(row), `第 ${k + 1} 行的名称、数量、比例`);
});

await test("mergeWrappedRows：没有原位置信息的表（直接构造、旧数据）只凭小写起头不并（“Alpha Holdings｜100”与“eBay｜空”）；括号没闭合的名称跨四行整格合并，之后没有数量的独立股东不并；只剩公司后缀的行并进上一格", async () => {
  const { mergeWrappedRows } = await import("../src/services/pdfConvert/layout.js");
  const P = (t: string): any => ({ kind: "p", runs: [{ text: t, font: "Times New Roman", size: 11, bold: false, italic: false, color: "000000" }], align: "left", indLeft: 0, indRight: 0, firstLine: 0, spaceBefore: 0, lineHeight: 13, tabs: [], size: 11 });
  const C = (t: string): any => ({ width: 100, gridSpan: 1, borders: { top: null, left: null, bottom: null, right: null }, vAlign: "top", blocks: t ? [P(t)] : [] });
  const T = (rows: string[][]): any => ({ kind: "table", indent: 0, colWidths: [200, 100], rows: rows.map((r) => ({ height: 13, cells: r.map(C) })) });
  const ctx = { words: new Set<string>(), hyphenated: new Set<string>(), counts: new Map<string, number>(), softHyphens: 0 };
  const cells = (t: any) => t.rows.map((r: any) => r.cells.map((c: any) => c.blocks.map((p: any) => p.runs.map((x: any) => x.text).join("")).join(" ").trim()));
  const a = T([["Alpha Holdings", "100"], ["eBay", ""]]);
  mergeWrappedRows(a, ctx);
  eq(JSON.stringify(cells(a)), JSON.stringify([["Alpha Holdings", "100"], ["eBay", ""]]), "eBay 不并进 Alpha Holdings，数量仍归 Alpha Holdings");
  const b = T([["James Tan (options granted", "539,378"], ["under 2011 Equity", ""], ["Incentive Plan, vesting", ""], ["shares)", ""], ["Beta Growth", ""]]);
  mergeWrappedRows(b, ctx);
  eq(JSON.stringify(cells(b)), JSON.stringify([["James Tan (options granted under 2011 Equity Incentive Plan, vesting shares)", "539,378"], ["Beta Growth", ""]]), "四行名称一格，括号闭合后的独立股东另占一行");
  const c = T([["Ming Capital Partners EF I", "1,068,000"], ["Limited", ""], ["Think Best Investments Ltd.", "1,068,000"]]);
  mergeWrappedRows(c, ctx);
  eq(JSON.stringify(cells(c)), JSON.stringify([["Ming Capital Partners EF I Limited", "1,068,000"], ["Think Best Investments Ltd.", "1,068,000"]]), "公司后缀并进上一格");
});

await test("浮动图片的段落相对位置从段落顶部（含段前距）量起", async () => {
  const { writeDocx } = await import("../src/services/pdfConvert/docxWriter.js");
  const { encodePng } = await import("../src/services/pdfConvert/extract.js");
  const png = encodePng(2, 2, new Uint8Array(4), 1);
  const img: any = { x0: 300, y0: 100, x1: 340, y1: 150, png, pxW: 2, pxH: 2 };
  const para: any = { kind: "p", runs: [{ text: "beside the picture", font: "Arial", size: 10, bold: false, italic: false, color: "000000" }], align: "left", indLeft: 0, indRight: 0, firstLine: 0, spaceBefore: 12, lineHeight: 12, tabs: [], size: 10, floats: [{ img, dx: 230, dy: -5 }] };
  const model: any = {
    pageW: 595, pageH: 842, margins: { top: 72, bottom: 72, left: 70, right: 70 }, blocks: [para], finalSection: { cols: 1, colWidths: [455], colGap: 0 },
    bodyFont: "Arial", bodySize: 10, stats: { pages: 1, paragraphs: 1, tables: 0, images: 1, vectorShapes: 0, rotatedText: 0, columnPages: 0, figures: 0, equations: 0 }, rasterText: "", mode: "flow",
  };
  const docx = writeDocx(model, "t");
  const xml = new ZipPackage(docx).readText("word/document.xml");
  const v = Number(/<wp:positionV relativeFrom="paragraph"><wp:posOffset>(-?\d+)</.exec(xml)?.[1]);
  eq(v, Math.round(7 * 12700), "段前距 12、图片比第一行高 5：从段落顶部量是 7 pt");
  assert(xml.includes('<wp:wrapSquare wrapText="bothSides"/>'), "四周型环绕");
  // 渲染出来的位置（有 LibreOffice 时）：图片的上沿在页边距 72 + 7 = 79 pt、左边在 70 + 230 = 300 pt；
  // 第一行的字在段前距之后（字的基线在 72 + 12 之下），图片比这一行高——只核对 XML 的数值看不出读者看到的位置
  const { execFile } = await import("node:child_process");
  const { promisify } = await import("node:util");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const run = promisify(execFile);
  const soffice = process.env.SOFFICE_PATH || "soffice";
  if (await run(soffice, ["--version"]).then(() => true, () => false)) {
    const dir = await fs.mkdtemp(path.join(tmp, "float-"));
    const f = path.join(dir, "float.docx");
    await fs.writeFile(f, docx);
    await run(soffice, ["--headless", "--convert-to", "pdf", "--outdir", dir, f], { timeout: 120000 }).catch(() => {});
    const out = await fs.readFile(path.join(dir, "float.pdf")).catch(() => null);
    assert(out, "LibreOffice 没有渲染出 PDF");
    const [rendered] = await extractPdf(out);
    const [picture] = rendered.images;
    assert(picture, "渲染结果里有图片");
    assert(Math.abs(picture.y0 - 79) < 1 && Math.abs(picture.x0 - 300) < 1 && Math.abs(picture.y1 - picture.y0 - 50) < 1, `图片渲染在 (300, 79)、高 50：${JSON.stringify([picture.x0, picture.y0, picture.x1, picture.y1])}`);
    const line = rendered.spans.find((sp) => sp.text.includes("beside"));
    assert(line && line.baseline > 84 && line.baseline < 84 + 12 && line.x1 < picture.x0, `文字在段前距之后、图片左边：${JSON.stringify(line && [line.x0, line.baseline, line.x1])}`);
  }
});

await test("没有文字层的扫描专利（scan-turned.pdf，US20040163766A1 的 incoPat 文本）：转 90° 放的附图页转正、整页保留；页面框与扫描图横竖互换的页按扫描图的大小和方向转；文字页（scanBlocks）按栏、按段分成原位文本框——块图只有本块的字、底图抹掉这些字、附图留在底图上，两者拼回去就是原扫描图", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pdf = await fixture("scan-turned.pdf");
  const names = (xml: string) => [...xml.matchAll(/<wp:docPr id="\d+" name="([^"]+)"/g)].map((m) => m[1]);
  const sizes = (xml: string) => [...xml.matchAll(/<w:pgSz w:w="(\d+)" w:h="(\d+)"/g)].map((m) => `${m[1]}x${m[2]}`).join(" ");

  // 引擎：第 2 页转 90° 放的附图转正；第 3 页的页面框按扫描图改成横向
  const pages = await extractPdf(pdf, { scanBlocks: true });
  eq(pages.map((p) => `${p.width}x${p.height}`).join(" "), "612x792 792x612 792x612 612x792", "页面大小（第 3 页按扫描图横过来）");
  eq(pages[1].turnedImages, 1, "第 2 页的附图是转 90° 放的");
  eq(pages[2].reoriented, true, "第 3 页的页面框与扫描图横竖互换");
  for (const k of [1, 2]) {
    // 转正后附图外框的左上角在 (120, 120) pt，上沿、左沿是粗线；转反了、镜像了，这两段线都不在这里
    const img = pages[k].scan!.image, g = decodeGrayPng(img.png), K = g.w / (img.x1 - img.x0);
    eq(`${img.x0},${img.y0},${img.x1},${img.y1}`, "0,0,792,612", `第 ${k + 1} 页：附图铺满横向页面`);
    const share = (x0: number, y0: number, x1: number, y1: number) => {
      let n = 0, all = 0;
      for (let y = Math.round(y0 * K); y <= Math.round(y1 * K); y++) for (let x = Math.round(x0 * K); x <= Math.round(x1 * K); x++) { all++; if (g.data[y * g.w + x] < 128) n++; }
      return n / all;
    };
    assert(share(125, 120.6, 155, 121.2) > 0.9 && share(120.6, 125, 121.2, 155) > 0.9, `第 ${k + 1} 页的附图应转正`);
  }

  // 文字页：块图（只有本块的字）与底图（抹掉了这些字）拼回去，与原扫描图逐像素一致
  const scan = pages[0].scan!, tb = scan.textBlocks!;
  eq(tb.blocks.length, 15, "第 1 页分成 15 块：页眉左右两块、页码、左栏 6 段 + 小标题、右栏 2 段、附图号 3 个");
  {
    const img = scan.image, src = decodeGrayPng(img.png), bg = decodeGrayPng(tb.background);
    const kx = src.w / (img.x1 - img.x0), ky = src.h / (img.y1 - img.y0);
    const out = Uint8Array.from(bg.data), seen = new Uint8Array(src.w * src.h);
    let twice = 0, hidden = 0;
    for (const b of tb.blocks) {
      const c0 = Math.floor((b.x0 - img.x0) * kx), r0 = Math.floor((b.y0 - img.y0) * ky), crop = decodeGrayPng(b.png);
      eq(`${crop.w}x${crop.h}`, `${b.pxW}x${b.pxH}`, "块图大小");
      for (let y = 0; y < crop.h; y++) for (let x = 0; x < crop.w; x++) {
        const at = (r0 + y) * src.w + c0 + x;
        if (bg.data[at] < 128) hidden++;
        if (crop.data[y * crop.w + x] < 128) { if (seen[at]) twice++; seen[at] = 1; out[at] = 0; }
      }
    }
    let diff = 0;
    for (let k = 0; k < out.length; k++) if ((out[k] < 128) !== (src.data[k] < 128)) diff++;
    eq(diff, 0, "块图 + 底图 = 原扫描图");
    eq(twice, 0, "一个像素只归一块");
    // 块图是白底的：框里留在底图上的墨迹会被盖住，换成译文后又露出来
    eq(hidden, 0, "块图框里没有留在底图上的墨迹（i 上的点都归进了块里）");
    const inkIn = (g: { w: number; data: Uint8Array }, x0: number, y0: number, x1: number, y1: number) => {
      let n = 0;
      for (let y = Math.round(y0 * ky); y < Math.round(y1 * ky); y++) for (let x = Math.round(x0 * kx); x < Math.round(x1 * kx); x++) if (g.data[y * g.w + x] < 128) n++;
      return n;
    };
    assert(inkIn(src, 338, 428, 522, 562) > 1000, "原图上有附图");
    eq(inkIn(bg, 338, 428, 522, 562), inkIn(src, 338, 428, 522, 562), "附图（含框里的 MATCHING）原样留在底图上");
    eq(inkIn(bg, 60, 40, 300, 545) + inkIn(bg, 300, 40, 552, 270), 0, "页眉、两栏正文从底图上抹干净了（没有剩下 i 上的点）");
  }
  // 阅读顺序：页眉一行、页码，然后左栏从上到下，再右栏，最后附图号
  const zone = (b: { x0: number; y0: number }) => (b.y0 < 80 ? "H" : b.y0 > 580 ? "F" : b.x0 < 300 ? "L" : "R");
  eq(tb.blocks.map(zone).join(""), "HHHLLLLLLLRRFFF", "块的先后：页眉一行与页码、左栏、右栏、附图号");
  for (const z of ["L", "R"]) {
    const ys = tb.blocks.filter((b) => zone(b) === z).map((b) => b.y0);
    assert(ys.every((y, k) => k === 0 || y > ys[k - 1]), `${z} 栏从上到下：${ys.join(" ")}`);
  }
  assert(tb.blocks[0].x0 < tb.blocks[1].x0 && tb.blocks[12].x0 < tb.blocks[13].x0, "同一行的两块从左到右");
  // 字号按字高推：页眉、附图号这样的单行全大写、数字与正文同一个量法（不再大四成）；正文行距 10.2 pt
  const size = (k: number) => tb.blocks[k].size;
  assert(size(0) >= 9.5 && size(0) <= 11, `页眉 10 pt：${size(0)}`);
  assert(size(3) >= 8.5 && size(3) <= 10, `正文 8.5 pt：${size(3)}`);
  assert(size(6) >= 8.5 && size(6) <= 10, `小标题 9 pt：${size(6)}`);
  assert(size(14) >= 10.5 && size(14) <= 12, `"FIG. 1" 11 pt：${size(14)}`);
  eq(tb.blocks.slice(3, 6).map((b) => `${b.lines}/${b.align}`).join(" "), "6/both 6/both 6/both", "左栏前三段：6 行、两端对齐");

  // Word：文字页垫底的是抹掉了字的底图（pdf2word-scan 1），每块一个原位文本框（pdf2word-block 1.k，框里是块图 pdf2word-text 1.k）；
  // 附图页整页成图；第 2、3 页横向单独成节
  const blocks = await pdfToDocx(pdf, { mode: "flow", scanBlocks: true });
  eq(JSON.stringify(blocks.report.scanPages), JSON.stringify({ text: [], picture: [2, 3, 4], unread: [1], blocks: [1] }), "各页的归类");
  {
    const xml = new ZipPackage(blocks.data).readText("word/document.xml"), n = names(xml);
    eq(n.filter((v) => v === "pdf2word-scan 1").length, 1, "文字页的底图");
    eq(n.filter((v) => v.startsWith("pdf2word-block 1.")).join(","), Array.from({ length: 15 }, (_, k) => `pdf2word-block 1.${k + 1}`).join(","), "15 个原位文本框，按阅读顺序编号");
    eq(n.filter((v) => v.startsWith("pdf2word-text 1.")).length, 15, "每个文本框里一张块图");
    assert(!n.some((v) => v.startsWith("pdf2word-page")), "文字页不再整页成图");
    eq(sizes(xml), "12240x15840 15840x12240 12240x15840", "纵向 / 横向（第 2–3 页）/ 纵向");
    // 每个框的 descr：版面位置（栏、第几段、页眉页脚）与行数、字号、行距，调用方据此接续跨栏的段落、回填译文
    const descr = [...xml.matchAll(/name="pdf2word-block 1\.(\d+)" descr="([^"]*)"/g)].map((m) => JSON.parse(m[2].replace(/&quot;/g, '"')));
    eq(descr.map((d) => `${d.col}${d.band}${d.furniture ? "F" : ""}`).join(" "), "L0F R0F X0F L1 L1 L1 L1 L1 L1 L1 R1 R1 R2 R2 R2", "版面位置：页眉一行与页码是页眉页脚，正文左栏、右栏，附图号另成一段");
    eq(descr.slice(3, 6).map((d) => `${d.lines}/${d.align}`).join(" "), "6/both 6/both 6/both", "descr 里的行数、对齐");
    assert(descr.every((d) => d.size > 0 && d.pitch > 0), "descr 里有字号、行距");
    const box = xml.slice(xml.indexOf('name="pdf2word-block 1.4"'));
    assert(/wrap="square"/.test(box.slice(0, box.indexOf("</wps:wsp>"))) && /<a:spAutoFit\/>/.test(box.slice(0, box.indexOf("</wps:wsp>"))), "文本框换行、随文字长高");
    const notes = blocks.report.notes.join("\n");
    assert(/第 1 页的文字按原位置分成 15 块放进文本框/.test(notes), `应说明分块：${notes}`);
    assert(/第 2–4 页是附图/.test(notes), `应说明附图页：${notes}`);
    assert(/第 3 页的扫描图与页面横竖不一致/.test(notes), `应说明页面框横竖互换：${notes}`);
  }
  // 不要求分块时照旧：文字页整页成图、标成 pdf2word-page 1（附图页不再被当成没读出来的文字页）
  const plain = await pdfToDocx(pdf, { mode: "flow" });
  eq(JSON.stringify(plain.report.scanPages), JSON.stringify({ text: [], picture: [2, 3, 4], unread: [1] }), "不分块：各页的归类");
  {
    const xml = new ZipPackage(plain.data).readText("word/document.xml"), n = names(xml);
    eq(n.filter((v) => v.startsWith("pdf2word-")).join(","), "pdf2word-page 1", "不分块：只有第 1 页标成没读出来的整页图");
    eq(sizes(xml), "12240x15840 15840x12240 12240x15840", "不分块：横向页同样单独成节");
  }
  // 逐行一致模式不分块
  const exact = await pdfToDocx(pdf, { mode: "exact", scanBlocks: true });
  eq(JSON.stringify(exact.report.scanPages), JSON.stringify({ text: [], picture: [2, 3, 4], unread: [1] }), "exact：不分块");
});

await test("扫描页印成图的页码：按位数变化推出编号，写成页码域；两位数的数字粘成一块时按宽度算位数；推不出来时不写", async () => {
  const { buildDocModel } = await import("../src/services/pdfConvert/layout.js");
  const { encodePng } = await import("../src/services/pdfConvert/extract.js");
  // 只构造版面需要的字段：每页一行正文，页顶中间一块"页码"（宽度按位数，第 13 页起两位数粘成一块）
  const mk = (index: number, printed: number | null) => {
    const png = encodePng(4, 4, new Uint8Array(16), 1);
    const digits = printed === null ? 0 : String(printed).length;
    const w = 6 * digits, merged = printed !== null && printed >= 13 && printed <= 15;
    const pieces = printed === null ? [] : [{ x0: 300, y0: 40, x1: 300 + w, y1: 49, kind: "glyphs", glyphs: merged ? 1 : digits, png: Buffer.from(png.toString("base64") + index, "utf8"), pxW: 4, pxH: 4 }];
    const scanImage = { x0: 0, y0: 0, x1: 595, y1: 842, png, pxW: 4, pxH: 4 };
    const span = (text: string, y: number) => ({ text, x0: 72, x1: 500, top: y - 9, bottom: y + 2.5, baseline: y, size: 11, font: "Times New Roman", bold: false, italic: false, color: "000000", natural: 428, wordW: 428, spaceW: 3, wordSpaceW: 3 });
    return {
      index, width: 595, height: 842, spans: [span(`Paragraph text on page ${index + 1} that runs across the line.`, 120), span("Another line of the same paragraph continues here.", 136)],
      images: [scanImage], segs: [], fills: [], paths: [], vectorShapes: 0, rotatedText: 0,
      scan: { pieces, rules: [], inkUnderText: 0, textLines: 0, ink: 0.01, glyphCount: 1, graphicCount: 0, graphicArea: 0, image: scanImage },
    };
  };
  // 原文第 3 页起印 1（前两页不印）：第 3–20 页印 1–18
  const pages = [mk(0, null), mk(1, null), ...Array.from({ length: 18 }, (_, k) => mk(k + 2, k + 1))];
  const model = buildDocModel(pages as any, { mode: "flow" });
  eq(model.stats.scan?.pageNumbers, 18, "18 页的页码换成文字");
  const head = (model.headers?.default ?? []).flatMap((p: any) => p.runs).map((r: any) => (r.field ? `{${r.field}}` : r.text)).join("");
  assert(head.includes("{PAGE}"), `页眉应有页码域：${head}`);
  // 全是一位数（看不出起点）：不写页码
  const short = buildDocModel([mk(0, 4), mk(1, 5), mk(2, 6)] as any, { mode: "flow" });
  eq(short.stats.scan?.pageNumbers ?? 0, 0, "推不出起点时不写页码");
});

await test("扫描图拆分（scanLayer）：墨迹太多、碎片太多或和文字大面积重叠一半的图不拆；整页都是成行的字时看得出是文字", async () => {
  const { splitScan, looksLikeText } = await import("../src/services/pdfConvert/scanLayer.js");
  const W = 600, H = 800, box = { x0: 0, y0: 0, x1: 300, y1: 400 };
  const blank = () => new Uint8Array(W * H).fill(255);
  const rect = (d: Uint8Array, x0: number, y0: number, x1: number, y1: number) => { for (let y = y0; y < y1; y++) d.fill(0, y * W + x0, y * W + x1); };
  // 一张照片（大片深色）不是文字替换式的扫描页
  const dark = blank();
  rect(dark, 0, 0, W, H / 2);
  eq(splitScan({ data: dark, w: W, h: H }, box, []), null, "墨迹超过三成的图不拆");
  // 空白页：没有东西可拆，也不像文字
  const empty = splitScan({ data: blank(), w: W, h: H }, box, []);
  assert(empty && empty.pieces.length === 0 && !looksLikeText(empty), "空白页没有碎片");
  // 30 行、每行 24 个小方块（字）
  const page = blank();
  for (let r = 0; r < 30; r++) for (let k = 0; k < 24; k++) rect(page, 40 + k * 18, 60 + r * 22, 40 + k * 18 + 14, 60 + r * 22 + 12);
  const text = splitScan({ data: page, w: W, h: H }, box, []);
  assert(text && looksLikeText(text), `成行的字应看得出是文字：${text && JSON.stringify({ lines: text.textLines, glyphs: text.glyphCount })}`);
  const drawing = blank();
  rect(drawing, 100, 100, 500, 104); rect(drawing, 100, 500, 500, 504); rect(drawing, 100, 100, 104, 504); rect(drawing, 496, 100, 500, 504);
  for (let k = 0; k < 6; k++) rect(drawing, 150 + k * 20, 300, 162 + k * 20, 314);
  const fig = splitScan({ data: drawing, w: W, h: H }, box, []);
  assert(fig && !looksLikeText(fig) && fig.graphicCount >= 1, `一幅带几个标注的附图不是文字页：${fig && JSON.stringify({ lines: fig.textLines, glyphs: fig.glyphCount, graphics: fig.graphicCount })}`);
});

await test("合成斜体（只倾斜、不旋转的文字）是正文、按斜体转换；真正旋转的文字不转换，但计入文字完整性的缺失并点名", async () => {
  // 2026-11-27 LTB-05：浏览器用倾斜矩阵合成的斜体 IPC 分类号被当成旋转文字丢掉，文字完整性仍报 100%
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("italic-rotated.pdf");
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    const xml = new ZipPackage(data).readText("word/document.xml");
    const runs = (xml.match(/<w:r>[\s\S]*?<\/w:r>/g) ?? []).map((r) => ({ italic: r.includes("<w:i/>"), text: (r.match(/<w:t[^>]*>([^<]*)<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, "")).join("") }));
    for (const want of ["F16H 25/22", "G01L 5/00", "一种合成测试用的丝杠传动装置"]) {
      const run = runs.find((r) => r.text.includes(want));
      assert(run, `${mode}：倾斜的文字应转成正文：${want}`);
      assert(run!.italic, `${mode}：倾斜的文字应为斜体：${want}`);
    }
    assert(report.notes.some((n) => n.includes("有 1 段旋转文字")), `${mode}：只有边注是旋转文字：${report.notes.join(" | ")}`);
    assert(report.textCoverage < 1 && report.missing.includes("仅"), `${mode}：没转换的边注计入缺失：${report.textCoverage} ${report.missing}`);
    assert(report.notes.some((n) => n.includes("旋转文字") && n.includes("合成测试文件 仅供测试")), `${mode}：说明点名没转换的旋转文字：${report.notes.join(" | ")}`);
  }
});

await test("释义清单、封面的“项目 : 内容”清单写成无边框表格，一条一行；正文双栏仍是分栏", async () => {
  // 2026-11-27 LTB-07：释义页、封面清单被当成正文双栏，词条与释义分在两栏、对不上
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("definitions.pdf");
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    const xml = new ZipPackage(data).readText("word/document.xml");
    // 格内的换行（exact 保留原来的折行：分段或 <w:br/>）按一个空格算
    const text = (s: string) => (s.replace(/<\/w:p>|<w:br[^>]*\/>/g, "<w:t> </w:t>").match(/<w:t[^>]*>[^<]*<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, "")).join("").replace(/ +/g, " ").trim();
    const tables = (xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/g) ?? []).map((t) => (t.match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) ?? []).map((r) => (r.match(/<w:tc>[\s\S]*?<\/w:tc>/g) ?? []).map(text)));
    const cover = tables.find((t) => t[0]?.[0]?.startsWith("Number of Offer Shares"));
    assert(cover, `${mode}：封面清单应写成表格`);
    eq(cover!.length, 6, `${mode}：封面清单一条一行`);
    eq(cover![0].join(" | "), "Number of Offer Shares under the Global Offering | : | 80,000,000 Shares (subject to the Over-allotment Option)", `${mode}：折行的项目名称与内容同在一行`);
    eq(cover![3][0], "Maximum Offer Price", `${mode}：项目名称各自成格`);
    assert(cover![3][2].startsWith("HK$3.20") && cover![3][2].endsWith("0.00565%"), `${mode}：多行内容同在一格：${cover![3][2]}`);
    const defs = tables.find((t) => t[0]?.[0] === "“Accountants’ Report”");
    assert(defs, `${mode}：释义清单应写成表格`);
    eq(defs!.length, 13, `${mode}：释义一条一行`);
    for (const row of defs!) eq(row.length, 2, `${mode}：释义表两列：${row.join(" | ")}`);
    const row = (term: string) => defs!.find((r) => r[0] === term);
    assert(row("“Companies (Winding Up and Miscellaneous Provisions) Ordinance”")?.[1].startsWith("the Companies (Winding Up"), `${mode}：两行的词条与释义同在一行`);
    assert(row("“Articles”")?.[1].endsWith("as amended from time to time"), `${mode}：多行释义同在一格`);
    for (const [term, meaning] of [["“SFC”", "the Securities and Futures Commission"], ["“SFO”", "the Securities and Futures Ordinance"], ["“US$”", "United States dollars"]]) {
      assert(row(term)?.[1].startsWith(meaning), `${mode}：没有段距、只靠引号分开的条目各自一行：${term}`);
    }
    eq(report.columnPages, 1, `${mode}：只有第 3 页的正文双栏用 Word 分栏`);
    eq(report.textCoverage, 1, `${mode}：文字完整`);
    // 邮件抬头不会被分栏，仍是按制表位对齐的段落（LTB-14）
    assert(!tables.some((t) => t.some((r) => r.some((c) => c.startsWith("From:") || c.startsWith("Subject:")))), `${mode}：邮件抬头不改成表格`);
    const paras = (xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).filter((p) => !/<w:tbl>/.test(p)).map((p) => text(p.replace(/<w:tab\/>/g, "<w:t>\t</w:t>")));
    for (const label of ["From:", "Subject:", "Attachments:"]) assert(paras.some((p) => p.startsWith(label + "\t")), `${mode}：邮件抬头按制表位对齐：${label}`);
  }
});

await test("一页两份清单、释义跨页（2026-12-02 认购协议第 12 页）：页首的续行并进上一页那一格，后面六条释义一条一行，术语索引一条一行；“Warranties”一行的右格就是它的释义；多一行续行配对不变；各格顶端对齐，译文长短变了首行仍与词条同高", async () => {
  // 1.4.1 只按页上最常见的右栏起点（术语索引的 329 pt）找释义表，释义那一份（240 pt）从没被看过，整页按双栏切开：
  // 左栏连排六个词条，右栏连排七段释义（第一段是上一页“Taxes”的续行）
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const { execFile } = await import("node:child_process");
  const { promisify } = await import("node:util");
  const run = promisify(execFile);
  const soffice = process.env.SOFFICE_PATH || "soffice";
  const hasSoffice = await run(soffice, ["--version"]).then(() => true, () => false);
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), "pdf2word-defpages-"));
  const text = (s: string) => (s.replace(/<\/w:p>|<w:br[^>]*\/>/g, "<w:t> </w:t>").match(/<w:t[^>]*>[^<]*<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, "")).join("").replace(/ +/g, " ").trim();
  const terms = ["“Transaction Documents”", "“United States” or “US”", "“US GAAP”", "“US$”", "“Warranties”", "“Lakeshore”"];
  for (const [name, tail] of [["definitions-pages.pdf", "charge thereon;"], ["definitions-pages-long.pdf", "claimed in respect thereof;"]] as const) {
    const pdf = await fixture(name);
    for (const mode of ["exact", "flow"] as const) {
      const { data, report } = await pdfToDocx(pdf, { mode });
      const xml = new ZipPackage(data).readText("word/document.xml");
      const rowsXml = (xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/g) ?? []).flatMap((t) => t.match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) ?? []);
      const rows = rowsXml.map((r) => (r.match(/<w:tc>[\s\S]*?<\/w:tc>/g) ?? []).map(text));
      const row = (term: string) => rows.find((r) => r[0] === term);
      for (const term of terms) {
        const r = row(term);
        assert(r && r.length === 2 && r[1].startsWith("means "), `${name} ${mode}：${term} 与它的释义同在一行：${JSON.stringify(r)}`);
      }
      eq(rows.findIndex((r) => r[0] === terms[5]) - rows.findIndex((r) => r[0] === terms[0]), 5, `${name} ${mode}：六条释义一条一行、顺序不变`);
      const w = row("“Warranties”")![1];
      assert(w.includes("Section 5.1") && w.includes("Schedule III"), `${name} ${mode}：“Warranties”右格是它自己的释义：${w}`);
      assert(row("“US$”")![1].startsWith("means United States dollars"), `${name} ${mode}：“US$”右格是它自己的释义`);
      // 表格里只在“Section 5.1”下面的线：切出来作字符下划线，不成为表格后面的分隔线
      const wx = rowsXml.find((r) => text(r).startsWith("“Warranties”"))!;
      for (const ref of ["Section 5.1", "Schedule III"]) {
        assert(new RegExp(`<w:u w:val="single"/>(?:(?!</w:r>)[\\s\\S])*<w:t[^>]*>${ref}</w:t>`).test(wx), `${name} ${mode}：“${ref}”带下划线、单独成一段文字`);
      }
      assert(!/<w:pBdr>/.test(xml), `${name} ${mode}：下划线不变成分隔线`);
      // 术语索引：术语与条款号一条一行
      assert(row("“Benefit Plan”")?.[1] === "Paragraph 15.2 of Schedule III" && row("“Third Party Claim”")?.[1] === "Section 9.5(A)", `${name} ${mode}：术语索引一条一行`);
      eq(report.columnPages, 0, `${name} ${mode}：没有页按双栏切开`);
      // 清单表的格一律顶端对齐（不垂直居中），每一行都不跨页
      const listRows = rowsXml.filter((r) => terms.some((t) => text(r).startsWith(t)));
      assert(listRows.every((r) => !/<w:vAlign /.test(r) && /<w:cantSplit\/>/.test(r)), `${name} ${mode}：释义行顶端对齐、不跨页`);
      if (mode === "exact") continue;
      // 页首的续行并进上一页“Taxes”那一格（可编辑排版）
      const taxes = row("“Taxes” or “Taxation”");
      assert(taxes?.[1].startsWith("means and includes all forms of tax") && taxes[1].endsWith(tail), `${name} ${mode}：续行并进“Taxes”那一格：${taxes?.[1].slice(-60)}`);
      const paras = (xml.replace(/<w:tbl>[\s\S]*?<\/w:tbl>/g, "").match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).map(text);
      assert(!paras.some((p) => p.startsWith("by any governmental authority")), `${name} ${mode}：续行不另成一段`);
      if (!hasSoffice || name !== "definitions-pages.pdf") continue;
      // 渲染核对：把“US$”的两行释义换成一行（译文变短），“Warranties”的释义加长两行；首行仍与词条同高，出处与词条同页
      const zip = new ZipPackage(data);
      zip.write("word/document.xml", Buffer.from(xml
        .replace("means United States dollars, the lawful currency of the United States;", "means United States dollars;")
        .replace(/>; and<\/w:t>/, ">, in each case as qualified by the Disclosure Schedule and as repeated on each day up to and including the Closing Date; and</w:t>"), "utf8"));
      const f = path.join(dir, "defpages.docx");
      await fs.writeFile(f, zip.toBuffer());
      await run(soffice, ["--headless", "--convert-to", "pdf", "--outdir", dir, f], { timeout: 120000 }).catch(() => {});
      const out = await fs.readFile(path.join(dir, "defpages.pdf")).catch(() => null);
      assert(out, "LibreOffice 应能渲染");
      const pages = await extractPdf(out!);
      const find = (re: RegExp) => pages.flatMap((pg, k) => pg.spans.filter((sp) => re.test(sp.text)).map((sp) => ({ k, sp })));
      for (const [term, meaning] of [[/US\$”/, /^means United States dollars/], [/Warranties”/, /^means the representations/]] as const) {
        const tt = find(term), mm = find(meaning);
        assert(tt.length && mm.length, `渲染后找得到 ${term} 与它的释义`);
        const [a, b] = [tt[tt.length - 1], mm[0]];
        assert(a.k === b.k && Math.abs(a.sp.baseline - b.sp.baseline) <= 1.5, `${term} 的释义首行与词条同高：词条第 ${a.k + 1} 页 ${a.sp.baseline.toFixed(1)}，释义第 ${b.k + 1} 页 ${b.sp.baseline.toFixed(1)}`);
      }
      const warr = find(/Warranties”/), k = warr[warr.length - 1].k;
      const pageText = pages[k].spans.map((sp) => sp.text).join("").replace(/\s+/g, "");
      assert(pageText.includes("underSection5.1andScheduleIII,ineachcase") && pageText.includes("uptoandincludingtheClosingDate;and"), `“Warranties”的释义（含 Section 5.1、Schedule III）与词条同页：第 ${k + 1} 页`);
    }
  }
  await fs.rm(dir, { recursive: true, force: true });
});

await test("协议的目录、罗马数字页码与下划线（2026-11-27 APA）：目录一条一段、页码前是带点状前导符的右对齐制表位；罗马数字页码写进前置部分的页脚，正文另起一节从 1 编页；附表、附件清单另起一页；只在被定义的词下面的线是字符下划线，定义条款不断开；定义术语索引写成两列表格", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const { execFile } = await import("node:child_process");
  const { promisify } = await import("node:util");
  const run = promisify(execFile);
  const soffice = process.env.SOFFICE_PATH || "soffice";
  const hasSoffice = await run(soffice, ["--version"]).then(() => true, () => false);
  const pdf = await fixture("agreement-front.pdf");
  const text = (s: string) => (s.replace(/<w:tab\/>/g, "<w:t>\t</w:t>").replace(/<w:br\/>/g, "<w:t> </w:t>").match(/<w:t[^>]*>[^<]*<\/w:t>/g) ?? []).map((t) => t.replace(/<[^>]+>/g, "")).join("");
  const dir = await fs.mkdtemp(path.join(tmp, "agreement-"));
  for (const mode of ["exact", "flow"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    const zip = new ZipPackage(data);
    const xml = zip.readText("word/document.xml");
    eq(report.textCoverage, 1, `${mode}：文字完整：${report.missing}`);
    const paras = xml.replace(/<w:tbl>[\s\S]*?<\/w:tbl>/g, "").match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? [];
    // 下划线：落在被定义的词上（字符下划线），没有代替它的带边框空段落；定义条款是一整段
    const under = (xml.match(/<w:r>(?:(?!<\/w:r>)[\s\S])*?<w:u w:val="single"\/>(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/g) ?? []).map(text);
    for (const term of ["Northwind", "Buyer", "Accounts Payable", "Accrued Vacation Compensation", "Closing Date", "Confidentiality Agreement", "Conveyed Assets"]) {
      assert(under.some((u) => u.trim() === term), `${mode}：“${term}”应带字符下划线：${JSON.stringify(under)}`);
    }
    assert(under.join("").replace(/\s/g, "").includes("WITNESSETH"), `${mode}：逐字母加宽排的 WITNESSETH 带下划线：${JSON.stringify(under)}`);
    assert(!under.some((u) => /shall|Holdings|a Kentucky/.test(u)), `${mode}：下划线不延伸到被定义的词以外：${JSON.stringify(under)}`);
    eq(paras.filter((p) => /<w:pBdr>/.test(p) && !text(p).trim()).length, 0, `${mode}：没有代替下划线的带边框空段落`);
    for (const [head, tail] of [["“Accounts Payable” shall mean", "relating to the Business."], ["“Accrued Vacation Compensation” shall mean", "Closing Accounts Principles."], ["“Closing” shall mean", "agree in writing."]]) {
      assert(paras.some((p) => { const t = text(p).replace(/\s+/g, " "); return t.includes(head) && t.includes(tail); }), `${mode}：定义条款是一整段：${head}`);
    }
    // 定义术语索引：术语与条款号同在一行——两列表格的一行，或按制表位对齐的一段；整页都是索引的那一页不被当成双栏
    const rows = (xml.match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) ?? []).map((r) => (r.match(/<w:tc>[\s\S]*?<\/w:tc>/g) ?? []).map((c) => text(c).trim()));
    const tabbed = paras.map((p) => text(p).trim());
    for (const [term, loc] of [["Accounts Receivable Facility", "Section 7.1(d)"], ["Northwind", "Preamble"], ["Assumed Tax Liabilities", "Section 2.5(k)"], ["Debt Financing", "Section 6.4(a)"], ["Foreign Jurisdictions", "Section 7.16"]]) {
      assert(rows.some((r) => r.length === 2 && r[0] === term && r[1] === loc) || tabbed.includes(`${term}\t${loc}`),
        `${mode}：索引“${term}”与条款号同在一行：${JSON.stringify([...rows.filter((r) => r.some((c) => c.includes(term))), ...tabbed.filter((t) => t.includes(term))])}`);
    }
    eq(report.columnPages, 0, `${mode}：没有分栏的页`);
    if (mode === "exact") continue;
    // 目录：一条一段，引导点改成带点状前导符的右对齐制表位
    const toc = paras.map(text).filter((t) => /^(ARTICLE|Section) \d/.test(t) && /\t\d+$/.test(t));
    eq(toc.length, 39, `${mode}：目录一条一段：${JSON.stringify(toc.slice(0, 6))}`);
    assert(!paras.map(text).some((t) => /\.{6,}/.test(t)), `${mode}：引导点不留在文字里`);
    assert(toc.includes("ARTICLE 6. CONDUCT OF ACTIONS RELATING TO ENVIRONMENTAL LOSSES AND OBLIGATIONS RELATING THERETO\t22"), `${mode}：折成两行的目录条目是一段：${toc.find((t) => t.startsWith("ARTICLE 6"))}`);
    const tocXml = paras.filter((p) => /^(ARTICLE|Section) \d/.test(text(p)) && /\t\d+$/.test(text(p)));
    assert(tocXml.every((p) => /<w:tab w:val="right" w:pos="\d+" w:leader="dot"\/>/.test(p)), `${mode}：页码前是带点状前导符的右对齐制表位`);
    // 罗马数字页码：不在正文里；前置部分一节的页脚是小写罗马数字的页码域，正文另起一节（下一页）从 1 编页
    assert(!/~[ivx]+~/.test(text(xml)), `${mode}：罗马数字页码不留在正文里`);
    const sects = xml.match(/<w:sectPr>[\s\S]*?<\/w:sectPr>/g) ?? [];
    const front = sects.findIndex((x) => /<w:pgNumType w:fmt="lowerRoman"/.test(x));
    assert(front >= 0, `${mode}：前置部分一节用小写罗马数字页码：${sects.map((x) => x.match(/<w:pgNumType[^>]*>/)?.[0]).join(" ")}`);
    const bodyStart = sects.findIndex((x, k) => k > front && /<w:pgNumType w:start="1"\/>/.test(x));
    assert(bodyStart > front && !/w:val="continuous"/.test(sects[bodyStart]), `${mode}：正文另起一节、下一页开始、从 1 编页：${sects.map((x) => (x.match(/<w:pgNumType[^>]*>|w:val="continuous"|<w:footerReference[^>]*>/g) ?? []).join(" ")).join(" ‖ ")}`);
    const footers = zip.names().filter((n) => /^word\/footer\d+\.xml$/.test(n)).map((n) => zip.readText(n));
    assert(footers.some((f) => /~[\s\S]*PAGE[\s\S]*~/.test(f) && /\\\* roman/.test(f)), `${mode}：前置部分的页脚是"~页码~"`);
    if (!hasSoffice) continue;
    // LibreOffice 渲染：附表清单、附件清单、协议正文各自另起一页，页脚分别印 ~i~ … 与 1
    const f = path.join(dir, `agreement-${mode}.docx`);
    await fs.writeFile(f, data);
    await run(soffice, ["--headless", "--convert-to", "pdf", "--outdir", dir, f], { timeout: 120000 }).catch(() => {});
    const out = await fs.readFile(path.join(dir, `agreement-${mode}.pdf`)).catch(() => null);
    assert(out, `${mode}：LibreOffice 应能渲染`);
    const pages = await extractPdf(out!);
    // 每页按纵坐标分行（相差 3pt 以内算同一行）
    const lines = (k: number) => {
      const ss = [...(pages[k]?.spans ?? [])].sort((a, b) => a.top - b.top || a.x0 - b.x0);
      const out: Array<{ top: number; t: string }> = [];
      for (const sp of ss) {
        const last = out[out.length - 1];
        if (last && Math.abs(sp.top - last.top) <= 3) last.t += " " + sp.text;
        else out.push({ top: sp.top, t: sp.text });
      }
      return out.map((l) => l.t.replace(/\s+/g, " ").trim()).filter(Boolean);
    };
    eq(pages.length, 8, `${mode}：页数与原文相同：${pages.map((_, k) => `[${lines(k)[0]} … ${lines(k).slice(-2).join(" / ")}]`).join(" ")}`);
    eq(lines(3)[0], "SCHEDULE LIST", `${mode}：附表清单另起一页`);
    eq(lines(4)[0], "EXHIBITS", `${mode}：附件清单另起一页`);
    eq(lines(5)[0], "AGREEMENT OF PURCHASE AND SALE", `${mode}：协议正文另起一页`);
    for (const [k, label] of [[1, "~i~"], [2, "~ii~"], [3, "~iii~"], [4, "~iv~"], [5, "1"], [6, "2"]] as const) {
      // 页码域与两边的"~"是不同的文字片段，取出来的文字中间有空格
      assert(lines(k).slice(-3).some((t) => t.replace(/\s+/g, "") === label), `${mode}：第 ${k + 1} 页页脚印 ${label}：${JSON.stringify(lines(k).slice(-3))}；页脚部件：${footers.map((x) => x.replace(/<w:instrText[^>]*>|<\/w:instrText>/g, "").match(/w:instr="[^"]*"|<w:t[^>]*>[^<]*/g)?.join("")).join(" ‖ ")}；${JSON.stringify(report.notes ?? [])}`);
    }
  }
});

await test("专利公报的页码（patent-lead.pdf，2026-12-03 WO2017038541A1 译文第 2 页、页码）：原文第 3 页印 1、扉页和续页不印时，前两页一节、用首页的页眉页脚不显示页码；说明书另起一节（下一页）从 1 编页；没有从 0 起的页码", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const { execFile } = await import("node:child_process");
  const { promisify } = await import("node:util");
  const run = promisify(execFile);
  const soffice = process.env.SOFFICE_PATH || "soffice";
  const hasSoffice = await run(soffice, ["--version"]).then(() => true, () => false);
  const pdf = await fixture("patent-lead.pdf");
  const { data, report } = await pdfToDocx(pdf, { mode: "flow" });
  eq(report.textCoverage, 1, `文字完整：${report.missing}`);
  const zip = new ZipPackage(data);
  const xml = zip.readText("word/document.xml");
  const sects = xml.match(/<w:sectPr>[\s\S]*?<\/w:sectPr>/g) ?? [];
  const show = sects.map((x) => (x.match(/<w:pgNumType[^>]*>|w:val="continuous"|<w:headerReference[^>]*>/g) ?? []).join(" ")).join(" ‖ ");
  assert(!/<w:pgNumType w:start="0"\/>/.test(xml), `没有从 0 起的页码：${show}`);
  const body = sects.findIndex((x) => /<w:pgNumType w:start="1"\/>/.test(x));
  assert(body > 0 && !/w:val="continuous"/.test(sects[body]), `说明书一节从下一页开始、从 1 编页：${show}`);
  // 说明书之前的节：每种页眉页脚都引用不带页码域的部件；说明书一节的默认页眉带页码域
  const rels = zip.readText("word/_rels/document.xml.rels");
  const part = (rid: string) => zip.readText(`word/${rels.match(new RegExp(`Id="${rid}"[^>]*Target="([^"]+)"`))?.[1] ?? rels.match(new RegExp(`Target="([^"]+)"[^>]*Id="${rid}"`))?.[1]}`);
  const refs = (x: string) => [...x.matchAll(/<w:(header|footer)Reference w:type="(\w+)" r:id="(\w+)"\/>/g)].map((m) => ({ kind: m[1], type: m[2], rid: m[3] }));
  for (const x of sects.slice(0, body)) {
    const r = refs(x);
    assert(r.some((h) => h.kind === "header" && h.type === "default"), `扉页、续页一节有自己的默认页眉：${show}`);
    for (const h of r) assert(!/PAGE/.test(part(h.rid)), `扉页、续页一节的${h.kind}（${h.type}）不带页码：${show}`);
  }
  const bodyHeader = refs(sects[body]).find((h) => h.kind === "header" && h.type === "default");
  assert(bodyHeader && /PAGE/.test(part(bodyHeader.rid)) && /WO 2017\/000541/.test(part(bodyHeader.rid)), `说明书的页眉带页码域`);
  if (!hasSoffice) return;
  // LibreOffice 渲染：6 页；第 1、2 页没有页眉里的页码，第 3–6 页页眉印 1–4
  const dir = await fs.mkdtemp(path.join(tmp, "patent-lead-"));
  const f = path.join(dir, "patent-lead.docx");
  await fs.writeFile(f, data);
  await run(soffice, ["--headless", "--convert-to", "pdf", "--outdir", dir, f], { timeout: 120000 }).catch(() => {});
  const out = await fs.readFile(path.join(dir, "patent-lead.pdf")).catch(() => null);
  assert(out, "LibreOffice 应能渲染");
  const pages = await extractPdf(out!);
  eq(pages.length, 6, "页数与原文相同");
  // 页顶第一行（与最靠上的字同一行，相差 3pt 以内）
  const headLine = (k: number) => {
    const ss = pages[k].spans.filter((sp) => sp.text.trim());
    const top = Math.min(...ss.map((sp) => sp.top));
    return ss.filter((sp) => sp.top - top < 3).sort((a, b) => a.x0 - b.x0).map((sp) => sp.text).join(" ").replace(/\s+/g, " ").trim();
  };
  for (const k of [0, 1]) assert(!/PCT\/JP2016/.test(headLine(k)), `第 ${k + 1} 页没有说明书的页眉：${headLine(k)}`);
  for (let k = 2; k < 6; k++) assert(new RegExp(`WO 2017/000541 ${k - 1} PCT/JP2016/000451`).test(headLine(k)), `第 ${k + 1} 页页眉印 ${k - 1}：${headLine(k)}`);
});

await test("说明书一节的上边距（patent-lead.pdf，2026-12-04 会话 ce775099 WO2017038541A1：“明細書”紧贴页码“1”）：扉页、续页一节用全文的上边距；说明书一节按说明书各页另算，正文与页眉之间留出原文那么多的空白", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const { execFile } = await import("node:child_process");
  const { promisify } = await import("node:util");
  const run = promisify(execFile);
  const soffice = process.env.SOFFICE_PATH || "soffice";
  const hasSoffice = await run(soffice, ["--version"]).then(() => true, () => false);
  const pdf = await fixture("patent-lead.pdf");
  const src = await extractPdf(pdf);
  // 原文：说明书页（第 3–6 页）正文的最高处；续页（第 2 页）最高的一行比它高出一截
  const topOf = (k: number, skip: RegExp) => Math.min(...src[k].spans.filter((sp) => sp.text.trim() && !skip.test(sp.text)).map((sp) => sp.top));
  const running = /^(WO 2017\/000541|PCT\/JP2016\/000451|\d+)$/;
  const descTop = Math.min(...[2, 3, 4, 5].map((k) => topOf(k, running)));
  assert(descTop - topOf(1, /^$/) > 20, `夹具：说明书页正文比续页低一截（${descTop} / ${topOf(1, /^$/)}）`);
  const { data } = await pdfToDocx(pdf, { mode: "flow" });
  const xml = new ZipPackage(data).readText("word/document.xml");
  const tops = [...xml.matchAll(/<w:sectPr>[\s\S]*?<w:pgMar w:top="(\d+)"[\s\S]*?<\/w:sectPr>/g)].map((m) => Number(m[1]) / 20);
  assert(tops.length >= 2, `至少两节：${tops.join(" / ")}`);
  const last = tops[tops.length - 1];
  assert(tops.slice(0, -1).every((t) => t < last - 20), `扉页、续页一节的上边距比说明书一节的小：${tops.join(" / ")}`);
  assert(Math.abs(last - (descTop - 2)) <= 1, `说明书一节的上边距按说明书正文的最高处算：${last} / ${descTop}`);
  if (!hasSoffice) return;
  // LibreOffice 渲染：说明书各页页眉下第一行的位置与原文相差不到 6 pt（修复前是 30 pt）
  const dir = await fs.mkdtemp(path.join(tmp, "patent-lead-margin-"));
  const f = path.join(dir, "patent-lead.docx");
  await fs.writeFile(f, data);
  await run(soffice, ["--headless", "--convert-to", "pdf", "--outdir", dir, f], { timeout: 120000 }).catch(() => {});
  const out = await fs.readFile(path.join(dir, "patent-lead.pdf")).catch(() => null);
  assert(out, "LibreOffice 应能渲染");
  const pages = await extractPdf(out!);
  eq(pages.length, 6, "页数与原文相同");
  const firstLine = (pg: typeof pages[number]) => Math.min(...pg.spans.filter((sp) => sp.text.trim() && !running.test(sp.text.trim())).map((sp) => sp.top));
  for (let k = 2; k < 6; k++) {
    const got = firstLine(pages[k]), want = topOf(k, running);
    assert(Math.abs(got - want) < 6, `第 ${k + 1} 页正文首行 ${got.toFixed(1)} pt，原文 ${want.toFixed(1)} pt`);
  }
  // 扉页没有变：第 1 页正文首行仍在原来的位置
  assert(Math.abs(firstLine(pages[0]) - topOf(0, /^$/)) < 6, `第 1 页正文首行 ${firstLine(pages[0]).toFixed(1)} pt，原文 ${topOf(0, /^$/).toFixed(1)} pt`);
});

// ---------------------------------------------------------------------------

await fs.rm(tmp, { recursive: true, force: true });
await test("关系图页（relation-chart.pdf，2026-12-01 会话 65f79577）：方框、斜线、箭头、虚线、圆圈逐条写成 Word 图形，文字放进组合里的原位文本框；职务与证据引用各成一段，折行的引用、顿号收尾的职务各是一段；文字底色写成字符底纹；方框里的字在方框内居中；普通正文页照常转换；页数不变", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pdf = await fixture("relation-chart.pdf");
  const pages = await extractPdf(pdf);
  const emu = (v: string) => Number(v) / 12700;
  const textOf = (x: string) => x.replace(/<[^>]+>/g, "");
  for (const mode of ["flow", "exact"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode });
    const xml = new ZipPackage(data).readText("word/document.xml");
    eq(report.textCoverage, 1, `${mode}：文字完整性`);
    eq(JSON.stringify((report as any).diagram?.pages), "[1,2]", `${mode}：第 1、2 页是关系图页，第 3 页不是`);
    eq(report.columnPages, 0, `${mode}：关系图的标签不能被当成双栏`);
    const groups = xml.match(/<wp:anchor\b(?:(?!<\/wp:anchor>)[\s\S])*?name="pdf2word-diagram \d+"[\s\S]*?<\/wp:anchor>/g) ?? [];
    eq(groups.length, 2, `${mode}：每页一个组合`);
    // 原页的每一条矢量路径都在（第 1 页的五块文字底色写成了字符底纹，不再画）
    const shapeCount = (g: string) => (g.match(/<a:custGeom>/g) ?? []).length;
    eq(shapeCount(groups[0]!), pages[0].vectors!.length - 5, `${mode}：第 1 页的图形`);
    eq(shapeCount(groups[1]!), pages[1].vectors!.length, `${mode}：第 2 页的图形`);
    assert(/<a:custDash>/.test(groups[0]!), `${mode}：虚线保留为虚线`);
    assert((groups[1]!.match(/<a:cubicBezTo>/g) ?? []).length >= 8, `${mode}：圆圈保留为曲线`);
    const boxes = (g: string) => (g.match(/<wps:wsp>(?:(?!<\/wps:wsp>)[\s\S])*?name="pdf2word-label [\s\S]*?<\/wps:wsp>/g) ?? []).map((b) => ({
      name: b.match(/name="(pdf2word-label [^"]+)"/)![1],
      x: emu(b.match(/<a:off x="(\d+)"/)![1]), y: emu(b.match(/<a:off x="\d+" y="(\d+)"/)![1]),
      w: emu(b.match(/<a:ext cx="(\d+)"/)![1]), h: emu(b.match(/<a:ext cx="\d+" cy="(\d+)"/)![1]),
      paras: (b.match(/<w:p [\s\S]*?<\/w:p>/g) ?? []).map(textOf), xml: b,
    }));
    const b1 = boxes(groups[0]!), b2 = boxes(groups[1]!);
    const paras1 = b1.flatMap((b) => b.paras), paras2 = b2.flatMap((b) => b.paras);
    // 文本框不随文字长高、按框宽折行（放不下时由调用方缩字号）
    assert([...b1, ...b2].every((b) => /wrap="square"/.test(b.xml) && /<a:noAutofit\/>/.test(b.xml)), `${mode}：文本框按框宽折行、不长高`);
    // 职务、证据引用各成一段；三处"监事"各是一段
    eq(paras1.filter((t) => t === "监事").length, 3, `${mode}：职务单独成段：${paras1.join(" | ")}`);
    assert(paras1.includes("被告证据228，第2939页") && paras1.includes("被告证据228，第3008页"), `${mode}：证据引用单独成段`);
    // 顿号收尾的两行职务是一段；折行的引用是一段（年份与引用颜色不同，仍在一段里）
    assert(paras1.includes("现唯一股东、法代、经理、董事"), `${mode}：顿号收尾的两行是一段：${paras1.join(" | ")}`);
    assert(paras1.includes("2021-2024年，被告证据228，第2941、2944、2946、2949页"), `${mode}：折行的引用是一段：${paras1.join(" | ")}`);
    // 地址：一段、一个框，字符底纹为灰色（不是五个方框）
    const addr = b1.filter((b) => b.paras.some((t) => t.includes("付木村")));
    eq(addr.length, 1, `${mode}：地址一个文本框`);
    assert(addr[0].paras.includes("湖南省隆回县滩头镇付木村2组26号"), `${mode}：地址一段：${addr[0].paras.join(" | ")}`);
    assert(/w:highlight w:val="lightGray"|w:fill="(C0C0C0|BFBFBF)"/.test(addr[0].xml), `${mode}：地址的灰底写成字符底纹`);
    // 方框里的字：框在方框里，居中；两种样式各成一段
    const hui = b1.find((b) => b.paras.includes("慧他"))!;
    assert(hui && hui.x >= 320.5 && hui.x + hui.w <= 393.5 && hui.y >= 99.5 && hui.y + hui.h <= 129.5, `${mode}：慧他的文本框在方框里：${JSON.stringify(hui && { x: hui.x, y: hui.y, w: hui.w, h: hui.h })}`);
    assert(/<w:jc w:val="center"\/>/.test(hui.xml) && /anchor="ctr"/.test(hui.xml), `${mode}：方框里的字居中`);
    const ke = b1.find((b) => b.paras.includes("创科宇"))!;
    assert(ke && ke.paras.includes("（已注销）"), `${mode}：创科宇、（已注销）各成一段、在同一个方框里`);
    // 连线旁的标签向空白处放宽（原宽 28 pt 的"监事"）
    const role = b1.find((b) => b.paras[0] === "监事")!;
    assert(role.w >= 60, `${mode}：连线旁的标签放宽：${role.w}`);
    // 第 2 页：排满方框才折的一句是一段；没排满方框的两行、开头相同的两条证据引用各成一段
    assert(paras2.includes("Ghome、GHOME SMART商标权人极皓智能科技的地址") && paras2.includes("被告证据240，第3340-3342页"), `${mode}：第 2 页排满方框的一句：${paras2.join(" | ")}`);
    assert(paras2.includes("Gosund商标权人") && paras2.includes("港兴达智能科技地址") && paras2.includes("被告证据240，第3334页") && paras2.includes("被告证据241，第3370页"), `${mode}：第 2 页的段落：${paras2.join(" | ")}`);
    assert(paras2.includes("201") && paras2.includes("301"), `${mode}：圆圈里的编号`);
    // 徽标：组合外、按页面坐标放回原位
    eq((xml.match(/<wp:anchor\b(?:(?!<\/wp:anchor>)[\s\S])*?<pic:pic>/g) ?? []).length, 2, `${mode}：两页的徽标`);
    // 第 3 页：普通正文页，有表格、正文段落，不在文本框里
    assert(/<w:tbl>/.test(xml) && /本院认为，原告的上述主张有事实依据/.test(xml.replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, "")), `${mode}：第 3 页按正文转换`);
  }
  // 没有关系图的文件：照旧（不声明组合的命名空间）
  for (const name of ["signature", "form", "contract-cn", "figures", "label-lists"]) {
    const { data, report } = await pdfToDocx(await fixture(`${name}.pdf`), { mode: "flow" });
    assert(!(report as any).diagram && !/pdf2word-diagram|xmlns:wpg/.test(new ZipPackage(data).readText("word/document.xml")), `${name}：不是关系图`);
  }
});

await test("美式条款的排法（split-labels.pdf，2026-12-03 Project Panther APA）：首行叠着款号、项号的条款与从左边距起排的续行是一段；只在编号后有制表符的条款与下一页页首的续行合并；起点在 15%–60% 处的正文行与术语索引同页时，条款号一栏（版心 80% 处）照样认成索引，七条一行一条，后面的标题不并进最后一条", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("split-labels.pdf");
  const text = (x: string) => (x.match(/<w:t[^>]*>[^<]*<\/w:t>|<w:tab\/>/g) ?? []).map((t) => (t === "<w:tab/>" ? "\t" : t.replace(/<[^>]+>/g, ""))).join("");
  for (const mode of ["flow", "exact"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode, scanBlocks: mode === "flow" });
    const xml = new ZipPackage(data).readText("word/document.xml");
    const paras = (xml.replace(/<w:tbl>[\s\S]*?<\/w:tbl>/g, "").match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).map((p) => text(p).replace(/\s+/g, " "));
    const d = paras.find((p) => p.includes("The Purchase Price shall be increased"));
    assert(!!d && d.includes("by which the Net Working Capital as reflected"), `${mode}：(d)(i) 的首行与续行是一段：${d}`);
    if (mode === "flow") {
      const e = paras.find((p) => p.includes("All payments to be made"));
      assert(!!e && e.includes("interest on such amount from the Closing Date") && e.includes("Interest Rate on the Closing Date."), `${mode}：(e) 与下一页页首的续行是一段：${e}`);
    }
    const rows = (xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/g) ?? []).flatMap((t) => t.match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) ?? [])
      .map((r) => (r.match(/<w:tc>[\s\S]*?<\/w:tc>/g) ?? []).map((c) => text(c).trim()));
    eq(JSON.stringify(rows[rows.length - 1]), JSON.stringify(["Union Contracts", "Section 5.18(c)"]), `${mode}：索引的最后一行`);
    eq(rows.filter((r) => /^Section \d/.test(r[1] ?? "")).length, 7, `${mode}：七条索引一条一行`);
    assert(paras.some((p) => p.startsWith("Section 1.3.")), `${mode}：“Section 1.3.”标题在表格外`);
    eq(report.columnPages, 0, `${mode}：没有页按双栏切开`);
  }
});

await test("分层压缩的扫描签署页（layered-signature.pdf，2026-12-03 Project Panther APA 第 100、101 页）：JBIG2 文字蒙版按位图合成、不涂成黑块；蒙版合成进彩色底图，这一页按扫描页拆块；只有两三行字的签署页也是文字页", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const { inflateSync } = zlibSync;
  const pdf = await fixture("layered-signature.pdf");
  // 页面模型：蒙版都合成进了底图，这一页有扫描层
  const pages = await extractPdf(pdf, { scanBlocks: true });
  assert(pages[1].masks.every((m) => m.vector || m.bits), "读得出位图的蒙版都带着位图（JBIG2 的 Uint8ClampedArray 也算）");
  assert(pages[1].layeredScan === true && !!pages[1].scan && pages[1].masks.length === 0, "第 2 页的四张蒙版合成进底图，按扫描页处理");
  // 每张图里近黑的不透明像素的比例（引擎写的 PNG：8 位灰度 / RGB / RGBA，每行滤波方式 0；1 位灰度按 decodeGrayPng）
  const dark = (png: Buffer) => {
    const w = png.readUInt32BE(16), h = png.readUInt32BE(20), depth = png[24], type = png[25];
    if (depth === 1) { const g = decodeGrayPng(png); return g.data.filter((v) => v < 60).length / g.data.length; }
    const ch = type === 6 ? 4 : type === 2 ? 3 : 1;
    const parts: Buffer[] = [];
    for (let at = 8; at < png.length;) {
      const len = png.readUInt32BE(at);
      if (png.toString("ascii", at + 4, at + 8) === "IDAT") parts.push(png.subarray(at + 8, at + 8 + len));
      at += 12 + len;
    }
    const raw = inflateSync(Buffer.concat(parts));
    let n = 0;
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
      const k = y * (w * ch + 1) + 1 + x * ch;
      const lum = ch === 1 ? raw[k] : Math.max(raw[k], raw[k + 1], raw[k + 2]);
      if (lum < 60 && (ch !== 4 || raw[k + 3] > 200)) n++;
    }
    return n / (w * h);
  };
  for (const mode of ["flow", "exact"] as const) {
    const { data, report } = await pdfToDocx(pdf, { mode, scanBlocks: mode === "flow" });
    const zip = new ZipPackage(data);
    const media = zip.names().filter((n) => n.startsWith("word/media/") && n.endsWith(".png"));
    assert(media.length > 0, `${mode}：有图`);
    for (const n of media) assert(dark(zip.read(n)) < 0.5, `${mode}：${n} 不是黑块（近黑像素 ${dark(zip.read(n)).toFixed(2)}）`);
    assert(report.scanPages?.unread.includes(2) && !report.scanPages?.picture.includes(2) && !report.scanPages?.unknown?.includes(2), `${mode}：第 2 页是没读出来的文字页：${JSON.stringify(report.scanPages)}`);
    if (mode === "flow") assert(report.scanPages?.blocks?.includes(2), `${mode}：第 2 页按原位置分块`);
    assert(/Specific Performance/.test(zip.readText("word/document.xml")), `${mode}：第 1 页照常是正文`);
  }
});

// 文本框名字 → 它的版面信息（descr）、位置与大小（pt）；名字 → 图（word/media 里的 PNG）
const boxesOf = (xml: string, prefix: string) => {
  const out: Array<{ name: string; info: any; x: number; y: number; w: number; h: number }> = [];
  for (const m of xml.matchAll(/<wp:anchor\b[\s\S]*?<\/wp:anchor>/g)) {
    const a = m[0], name = /<wp:docPr [^>]*name="([^"]+)"/.exec(a)?.[1] ?? "";
    if (!name.startsWith(prefix)) continue;
    const descr = /<wp:docPr [^>]*descr="([^"]*)"/.exec(a)?.[1] ?? "{}";
    const off = [...a.matchAll(/<wp:posOffset>(-?\d+)<\/wp:posOffset>/g)].map((x) => Number(x[1]) / 12700);
    const ext = /<wp:extent cx="(\d+)" cy="(\d+)"/.exec(a)!;
    out.push({ name, info: JSON.parse(descr.replace(/&quot;/g, '"').replace(/&amp;/g, "&")), x: off[0], y: off[1], w: Number(ext[1]) / 12700, h: Number(ext[2]) / 12700 });
  }
  return out;
};
const pictureOf = (zip: InstanceType<typeof ZipPackage>, name: string) => {
  const xml = zip.readText("word/document.xml");
  const at = xml.indexOf(`name="${name}"`);
  assert(at >= 0, `有图 ${name}`);
  const rid = /r:embed="([^"]+)"/.exec(xml.slice(at))![1];
  const rels = zip.readText("word/_rels/document.xml.rels");
  const target = new RegExp(`Id="${rid}"[^>]*Target="([^"]+)"`).exec(rels)?.[1] ?? new RegExp(`Target="([^"]+)"[^>]*Id="${rid}"`).exec(rels)![1];
  return zip.read(`word/${target}`);
};
/** RGB、无隔行、每行滤波方式 0 的 PNG（引擎的 encodePng 写的彩色图）解成每像素三个字节 */
const decodeRgbPng = (png: Buffer) => {
  const w = png.readUInt32BE(16), h = png.readUInt32BE(20);
  assert(png[24] === 8 && png[25] === 2, "只解 8 位 RGB PNG");
  const parts: Buffer[] = [];
  for (let at = 8; at < png.length;) {
    const len = png.readUInt32BE(at);
    if (png.toString("ascii", at + 4, at + 8) === "IDAT") parts.push(png.subarray(at + 8, at + 8 + len));
    at += 12 + len;
  }
  const raw = zlibSync.inflateSync(Buffer.concat(parts));
  const data = new Uint8Array(w * h * 3);
  for (let y = 0; y < h; y++) {
    assert(raw[y * (3 * w + 1)] === 0, "只解滤波方式 0 的行");
    data.set(raw.subarray(y * (3 * w + 1) + 1, y * (3 * w + 1) + 1 + 3 * w), y * 3 * w);
  }
  return { w, h, data };
};

await test("彩色扫描的签署页（colour-signature.pdf，2026-12-03 Series B 认购协议第 33、34 页）：分块模式下按印刷墨迹拆块、歪的先转正；“IN WITNESS WHEREOF”两行是一块；底图是彩色原图，印章的红、签名的蓝留着，印刷的黑字抹掉；逐行一致模式照旧整页保留", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pdf = await fixture("colour-signature.pdf");
  const pages = await extractPdf(pdf, { scanBlocks: true });
  assert(!!pages[1].scan?.textBlocks?.blocks.length, "第 2 页拆成了块");
  assert(Math.abs((pages[1].deskewed ?? 0) - 1.2) <= 0.3, `转正约 1.2°：${pages[1].deskewed}`);
  const { data, report } = await pdfToDocx(pdf, { mode: "flow", scanBlocks: true });
  assert(report.scanPages?.blocks?.includes(2) && !report.scanPages?.unknown?.includes(2), `第 2 页按原位置分块：${JSON.stringify(report.scanPages)}`);
  const zip = new ZipPackage(data);
  const blocks = boxesOf(zip.readText("word/document.xml"), "pdf2word-block 2.").sort((a, b) => a.y - b.y);
  assert(blocks.length >= 10, `签署页的块：${blocks.length}`);
  eq(blocks[0].info.lines, 2, "“IN WITNESS WHEREOF …”首行缩进的两行是一块");
  assert(blocks.every((b) => b.info.col === "X"), "签署栏都在右半页也不分栏");
  const bg = decodeRgbPng(pictureOf(zip, "pdf2word-scan 2"));
  let red = 0, blue = 0;
  for (let i = 0; i < bg.w * bg.h; i++) {
    const r = bg.data[3 * i], g = bg.data[3 * i + 1], b = bg.data[3 * i + 2];
    if (r > 180 && g < 130 && b < 140) red++;
    if (b > r + 40 && b > g + 40 && r < 120) blue++;
  }
  assert(red > 0.004 * bg.w * bg.h, `两个印章的红留在底图上（${red} 像素）`);
  assert(blue > 0.0008 * bg.w * bg.h, `三个签名的蓝留在底图上（${blue} 像素）`);
  // 块里的黑字抹掉了（签名线是图形，在块外，照样留着）
  const s = bg.w / 595;
  for (const b of blocks) {
    let black = 0, all = 0;
    for (let y = Math.round(b.y * s); y < Math.round((b.y + b.h) * s); y++) for (let x = Math.round(b.x * s); x < Math.round((b.x + b.w) * s); x++) {
      all++;
      const i = y * bg.w + x;
      if (Math.max(bg.data[3 * i], bg.data[3 * i + 1], bg.data[3 * i + 2]) < 70) black++;
    }
    assert(black <= 0.01 * all, `${b.name} 里的黑字抹掉了（还剩 ${black}/${all} 像素）`);
  }
  const exact = await pdfToDocx(pdf, { mode: "exact" });
  assert(exact.report.scanPages?.unknown?.includes(2) && !exact.report.scanPages?.blocks, `逐行一致模式：第 2 页照旧整页保留：${JSON.stringify(exact.report.scanPages)}`);
});

await test("扫描件的线框表（scan-table-centre.pdf，2026-12-03 股东协议附表 1 股权结构）：表格的列间空白不当栏间距；表上的标题、格里的表头和数按格居中，表头两行一块、框放宽到格；公司名靠左不两端对齐；碰到横线的 g 不留在底图上", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("scan-table-centre.pdf");
  const { data, report } = await pdfToDocx(pdf, { mode: "flow", scanBlocks: true });
  assert(report.scanPages?.blocks?.includes(1), `按原位置分块：${JSON.stringify(report.scanPages)}`);
  const zip = new ZipPackage(data);
  const blocks = boxesOf(zip.readText("word/document.xml"), "pdf2word-block 1.");
  assert(blocks.every((b) => b.info.col === "X"), `不分栏：${blocks.map((b) => b.info.col).join("")}`);
  const at = (x0: number, x1: number, y0: number, y1: number) => blocks.filter((b) => b.x + b.w / 2 >= x0 && b.x + b.w / 2 <= x1 && b.y >= y0 && b.y <= y1);
  const titles = at(150, 450, 60, 120);
  eq(titles.length, 2, "两个标题");
  assert(titles.every((b) => b.info.align === "center"), `标题居中：${titles.map((b) => b.info.align)}`);
  const head = at(300, 515, 150, 160).sort((a, b) => a.x - b.x);
  eq(head.length, 2, "表头两格各一块");
  for (const [k, b] of head.entries()) {
    eq(b.info.align, "center", `表头第 ${k + 2} 格居中`);
    eq(b.info.lines, 2, `表头第 ${k + 2} 格两行是一块`);
    assert(b.w >= [104, 94][k], `表头第 ${k + 2} 格的框放宽到格：${b.w.toFixed(1)} pt`);
    assert(b.x >= [300, 412][k] && b.x + b.w <= [412, 515][k], `表头第 ${k + 2} 格的框不出格`);
  }
  const values = at(300, 515, 185, 310);
  eq(values.length, 8, "四行的数和百分比");
  assert(values.every((b) => b.info.align === "center"), `数居中：${values.map((b) => b.info.align)}`);
  const names = at(80, 300, 185, 310);
  assert(names.length >= 4 && names.every((b) => b.info.align === "left"), `公司名靠左：${names.map((b) => b.info.align)}`);
  // 底图：表头两格里，表格线以外没有墨迹（“Percentage”的 g 抹掉了）
  const bg = decodeGrayPng(pictureOf(zip, "pdf2word-scan 1"));
  const s = bg.w / 595;
  let ink = 0;
  for (let y = Math.round(153 * s); y < Math.round(179 * s); y++) for (let x = Math.round(303 * s); x < Math.round(512 * s); x++) {
    if (Math.abs(x - 412 * s) <= 3 * s) continue;
    if (bg.data[y * bg.w + x] < 128) ink++;
  }
  assert(ink <= 12, `表头格里除了表格线没有墨迹（${ink} 像素）`);
});

await test("扫描附图里转了向的小标注、虚线框（scan-drawing-labels.pdf，2026-12-04 WO2017038541A1 图 25–27、图 6）：并排的一串转向标注、虚线框的边不算成行的字，这两页是附图页、整页图保留（转向标注、帧矩形都在图上）；流程图页照旧分块，每个步骤框一块，底图上块以外的线条一点不少（判断框的斜边、END 框的弧、略斜的框线不当成碰到线的字母抹掉）", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const pdf = await fixture("scan-drawing-labels.pdf");
  const { data, report } = await pdfToDocx(pdf, { mode: "flow", scanBlocks: true });
  eq(JSON.stringify(report.scanPages?.picture), "[1,2]", "时间轴图、虚线框图是附图页");
  eq(JSON.stringify(report.scanPages?.blocks), "[3]", "只有流程图页分块");
  const xml = new ZipPackage(data).readText("word/document.xml");
  eq(boxesOf(xml, "pdf2word-block 1.").length + boxesOf(xml, "pdf2word-block 2.").length, 0, "附图页没有文本框");
  const steps = boxesOf(xml, "pdf2word-block 3.").filter((b) => b.y > 160 && b.y < 490 && b.x < 295 && b.x + b.w > 295);
  eq(steps.length, 6, "流程图的 6 个步骤框各是一块");
  assert(steps.every((b) => b.info.lines === 1), `步骤框里的字各是一行：${steps.map((b) => b.info.lines)}`);
  // 流程图页的底图：抹掉的墨迹都在块里（块里的字）。1.4.5 把挨着字行、接着框线的斜边、弧和略斜框线的一小段当成"碰到线的
  // 字母"抹掉，流程图在底图上断开
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const sc = (await extractPdf(pdf, { scanBlocks: true }))[2].scan!, tb = sc.textBlocks!, img = sc.image;
  const src = decodeGrayPng(img.png), bg = decodeGrayPng(tb.background);
  const kx = src.w / (img.x1 - img.x0), ky = src.h / (img.y1 - img.y0);
  let lost = 0;
  for (let y = 0; y < src.h; y++) for (let x = 0; x < src.w; x++) {
    const at = y * src.w + x;
    if (src.data[at] >= 128 || bg.data[at] < 128) continue;
    const px = img.x0 + x / kx, py = img.y0 + y / ky;
    if (!tb.blocks.some((b) => px >= b.x0 - 1 && px <= b.x1 + 1 && py >= b.y0 - 1 && py <= b.y1 + 1)) lost++;
  }
  eq(lost, 0, "流程图页底图上块以外抹掉的墨迹（像素）");
});
await test("识别文字层上的日文专利（scan-ocr-patent.pdf，2026-12-04 WO2017038541A1 100 页版，会话 10e5bfd1）：识别框左右端参差、字号忽大忽小，一段话仍是一段——折行处右端差一个字、下一行以窄字开头；长音认成破折号落在行首；段落号拆成两块；跨页续行字号变小；附图说明的每个图号一段；\"構成\"、权利要求按要素分行的一句话合成一段（\"…さらに備える\" 与 \"(1)乃至(9)…に記載の映像処理装置。\"）；符号说明一段", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { data, report } = await pdfToDocx(await fixture("scan-ocr-patent.pdf"), { mode: "flow", scanBlocks: true });
  eq(report.textCoverage, 1, `文字完整性，缺失：${report.missing}`);
  const xml = new ZipPackage(data).readText("word/document.xml").replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, "");
  const paras = (xml.match(/<w:p [^>]*>[\s\S]*?<\/w:p>/g) ?? []).map((p) => p.replace(/<[^>]+>/g, "").replace(/[\s\u3000]/g, "")).filter(Boolean);
  const one = (start: string, end: string, has?: string) => {
    const p = paras.find((x) => x.startsWith(start));
    assert(p && p.endsWith(end) && (!has || p.includes(has)), `${start} 应为一整段、以"${end}"结束：${p?.slice(0, 60)}…${p?.slice(-20)}`);
  };
  one("[0018]", "調整される。", "雲台30_N");            // 右端差一个字、下一行以 "0" 开头
  one("[0019]", "映像処理部に供給する。", "フレ—ムF");   // 行首的破折号是长音
  one("[0020]", "に記載されている。", "Szeliski");
  one("[0021]", "出力画像フレーム出力部に供給する。");    // 跨页，续行字号小一号
  assert(!paras.some((x) => /^[—\-]/.test(x)), "不应有以破折号开头的段落");
  one("[図5]", "時系列で表した図である。");
  one("[図6]", "時系列で表した図である。");
  assert(paras.includes("前記注目被写体を設定する設定部をさらに備える(1)乃至（9)のいずれかに記載の映像処理装置。"), "構成 (10) 的两行应为一段");
  one("前記処理部が処理した", "(1)乃至（10)のいずれかに記載の映像処理装置。");
  one("1,1A,1B", "102入力部");
  assert(paras.includes("符号の説明") && paras.includes("請求の範囲"), "标题各自成段");
  one("[請求項1]", "を備える映像処理装置。", "取得部と、前記視点位置情報");
  one("[請求項2]", "請求項1に記載の映像処理装置。", "であり、前記時間情報");
  eq(paras.filter((x) => /^(\[0286\])?\(1[01]\)$/.test(x)).length, 2, "構成的编号 (10)(11) 仍各自成段");
  // 最后一个要素停在页末、末行没排满，下一页页首一行写完这句：同一项权利要求（2026-12-10 会话 f0c400b3）
  one("[請求項3]", "補正する請求項2に記載の映像処理装置。", "光軸");
  assert(!paras.includes("請求項2に記載の映像処理装置。"), "下一页页首的 \"請求項2に記載の…\" 不另成一段");
  one("[請求項4]", "請求項3に記載の映像処理装置。");
});

await test("识别文字层的逐页保留排版（scan-ocr-patent.pdf，2026-12-16 WO2017038541A1 首页 (84)(57) 一行里一大截空白）：两端对齐撑开的识别文字行，词距、没认出的字留下的空隙不当成制表符，只有段落号后面一个制表符", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { data, report } = await pdfToDocx(await fixture("scan-ocr-patent.pdf"), { mode: "exact" });
  eq(report.textCoverage, 1, `文字完整性，缺失：${report.missing}`);
  const xml = new ZipPackage(data).readText("word/document.xml");
  const paras = (xml.match(/<w:p [^>]*>[\s\S]*?<\/w:p>/g) ?? []).map((p) => p.replace(/<w:tab\/>/g, "\t").replace(/<[^>]+>/g, "")).filter((t) => t.trim());
  const bad = paras.filter((t) => /\t/.test(t.replace(/^\s*\[[^\]]+\]\t/, "")));
  eq(bad.length, 0, `段落号以外不应有制表符：${bad.map((t) => t.slice(0, 40)).join(" / ")}`);
  const ref = paras.find((t) => t.includes("Szeliski"));
  assert(ref && /Richard Szeliski, Photo tourism/.test(ref), `引用文献的英文词用空格隔开：${ref?.slice(0, 80)}`);
  // 可编辑排版本来就这样判断：逐页保留排版与它一致以后，可编辑排版的结果不变
  {
    const { data } = await pdfToDocx(await fixture("split-clauses.pdf"), { mode: "exact" });
    const t = new ZipPackage(data).readText("word/document.xml").replace(/<w:tab\/>/g, "\t").replace(/<[^>]+>/g, "");
    assert(t.includes("therefor,inventions, discoveries, improvements, concepts,"), "两端对齐撑开的正文行（split-clauses.pdf）在逐页保留排版里也用空格");
  }
  // 扫描图上没认出的字（"document number ▣ of the series"）：作为小图片插回那一行，前后用空格，不再是制表符；
  // 表单页与可编辑排版一样：格线图垫底，每行文字一个原位文本框，格里没认出的词作为小图片放回那一行
  {
    const { data } = await pdfToDocx(await fixture("scan-text.pdf"), { mode: "exact" });
    const xml = new ZipPackage(data).readText("word/document.xml");
    const t = xml.replace(/<wp:inline[\s\S]*?<\/wp:inline>/g, "[IMG]").replace(/<w:tab\/>/g, "\t").replace(/<[^>]+>/g, "");
    assert(/document number ?\[IMG\] ?of the series/.test(t), "扫描图上没认出的字插回原行");
    eq((xml.match(/name="pdf2word-form 6"/g) ?? []).length, 1, "逐页保留排版的表单页也是格线图垫底");
    const boxes = (xml.match(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g) ?? []).map((b) => b.replace(/<wp:inline[\s\S]*?<\/wp:inline>/g, "[IMG]").replace(/<[^>]+>/g, ""));
    assert(boxes.some((b) => /listed in the\s*\[IMG\]\s*to it/.test(b)), "表单格里没认出的词作为小图片留在那一行的文本框里");
  }
});

await test("识别文字层拆开的短词（2026-12-16 WO2017038541A1 首页摘要 \"t o a video\"、\"i t i s possible\"）：拼回常用的两字母英文词，其余不动", async () => {
  const { joinOcrLetters } = await import("../src/services/pdfConvert/layout.js");
  eq(joinOcrLetters("t o a video"), "to a video", "t o a");
  eq(joinOcrLetters("i t i s possible"), "it is possible", "i t i s");
  eq(joinOcrLetters("o f interest"), "of interest", "o f");
  eq(joinOcrLetters("b e applied, o n a subject"), "be applied, on a subject", "b e、o n");
  eq(joinOcrLetters("x y z"), "x y z", "不是常用词的字母不拼");
  eq(joinOcrLetters("0 1 interest"), "0 1 interest", "数字不拼");
  eq(joinOcrLetters("Section 3 a b c"), "Section 3 a b c", "编号不拼");
});

await test("水印（watermark-confidential.pdf，2026-12-04 会话 c33c9324 SONGS 保密协议）：每页同一位置、浅灰半透明、以字形轮廓画出的斜放 CONFIDENTIAL 写进页眉，衬在文字下方、按页面绝对坐标，每页都有；压在正文上的页不再当零散图形丢掉，字少的末页不再连同下面的文件编号渲染成正文里的图片", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { data, report } = await pdfToDocx(await fixture("watermark-confidential.pdf"), { mode: "flow" });
  eq(report.textCoverage, 1, `文字完整性，缺失：${report.missing}`);
  eq(report.figures, 0, "水印不是矢量图");
  eq((report as unknown as { vectorShapes?: number }).vectorShapes ?? 0, 0, "没有未能转换的矢量图形");
  assert(!report.notes.some((n) => /矢量/.test(n)), `说明里不提矢量图形：${report.notes.join(" / ")}`);
  const pkg = new ZipPackage(data);
  const doc = pkg.readText("word/document.xml");
  assert(!doc.includes("<w:drawing>"), "正文里没有图片、图形");
  const paras = (doc.match(/<w:p [^>]*>[\s\S]*?<\/w:p>/g) ?? []).map((p) => p.replace(/<[^>]+>/g, "").trim());
  assert(paras.includes("120939/95500.4"), "文件编号是正文里的一段");
  // 每一节引用的每个页眉里都有水印（首页不同时首页页眉也有）
  const rels = pkg.readText("word/_rels/document.xml.rels");
  const refs = [...doc.matchAll(/<w:headerReference w:type="(\w+)" r:id="(\w+)"\/>/g)];
  assert(refs.length > 0, "有页眉");
  for (const [, type, rid] of refs) {
    const target = rels.match(new RegExp(`Id="${rid}"[^>]*Target="([^"]+)"`))?.[1];
    const hdr = pkg.readText(`word/${target}`);
    const mark = hdr.match(/<wp:anchor [^>]*>[\s\S]*?name="pdf2word-watermark"[\s\S]*?<\/wp:anchor>/)?.[0];
    assert(mark, `${type} 页眉里有水印`);
    assert(/behindDoc="1"/.test(mark!) && /relativeFrom="page"/.test(mark!) && /<wp:wrapNone\/>/.test(mark!), "衬在文字下方、按页面定位、不环绕");
    eq((mark!.match(/<wps:wsp>/g) ?? []).length, "CONFIDENTIAL".length, "每个字一条路径");
    assert(/<a:srgbClr val="C0C0C0"><a:alpha val="50\d{3}"\/>/.test(mark!), "浅灰、半透明照原样");
    assert(hdr.includes('xmlns:wpg='), "页眉声明了组合的命名空间");
  }
});

await test("扫描件扉页续页的页顶窄条（scan-front-strip.pdf，2026-12-04 会话 631b913a WO2017038541A1 100 页版）：说明书页都有重复页眉时，只第 2 页有的公开号与条码不再当成没保留的页眉页脚块删掉，也不写进页眉（页眉按多数页取一套，这一页用不上），留在第 2 页正文开头、这一页从新的一页开始", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { data, report } = await pdfToDocx(await fixture("scan-front-strip.pdf"), { mode: "flow", scanBlocks: true });
  assert(!report.notes.some((n) => /没有保留/.test(n)), `没有删掉的页眉页脚块：${report.notes.join(" / ")}`);
  const pkg = new ZipPackage(data);
  const doc = pkg.readText("word/document.xml");
  const paras = doc.match(/<w:p [^>]*>[\s\S]*?<\/w:p>/g) ?? [];
  const text = (p: string) => p.replace(/<[^>]+>/g, "").trim();
  const strip = paras.findIndex((p) => p.includes("<w:drawing>"));
  assert(strip > 0, "正文里有第 2 页的窄条");
  eq((paras[strip].match(/<w:drawing>/g) ?? []).length, 4, "公开号的三段字与条码都在这一段");
  eq(paras.filter((p) => p.includes("<w:drawing>")).length, 1, "正文里只有这一段图片");
  assert(paras.slice(0, strip).some((p) => text(p) === "FRONT PAGE") && text(paras[strip + 1]) === "FRONT PAGE CONTINUED", "窄条在第 1 页之后、第 2 页标题之前");
  assert(paras[strip - 1].includes('w:val="PageStart"'), "第 2 页从新的一页开始，窄条在页顶");
  // 说明书页的重复页眉仍写进页眉，窄条不在任何页眉里
  const headers = pkg.names().filter((n) => /^word\/header\d+\.xml$/.test(n)).map((n) => pkg.readText(n));
  eq(headers.reduce((k, h) => k + (h.match(/<w:drawing>/g) ?? []).length, 0), 3, "页眉里只有说明书页的公开号、PCT 号");
});

await test("逐行填写的扫描表单（scan-line-form.pdf，2026-12-04 会话 652d3ac2 1988 年 1040 表第 2 页）：每一行说明各是一块、单行，起点在说明一栏，不含引导点；行号、格号、引导点后的\"▶ 11b ☐\"不与说明并在一起；分节标题紧挨着的三行一块，与下面隔开的小字注各是一块；引导点、碰着字的粗横线、虚线留在底图上；手写的\"Jan. 1,\"与\"Date\"不并", async () => {
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pages = await extractPdf(await fixture("scan-line-form.pdf"), { scanBlocks: true });
  const t = pages[0].scan?.textBlocks;
  assert(t, "表单页拆块");
  const blocks = t!.blocks;
  const show = (bs: typeof blocks) => JSON.stringify(bs.map((b) => [b.x0, b.y0, b.x1, b.y1].map(Math.round)));
  // 13 行说明的基线（生成脚本：60 pt 起每行 14 pt，第 15 行起多 12 pt，第 18 行起再多 8 pt）
  const bases = [60, 74, 88, 102, 116, 130, 144, 170, 184, 198, 220, 234, 248];
  for (const base of bases) {
    const own = blocks.filter((b) => Math.abs(b.x0 - 110) <= 2 && b.y0 < base - 3 && b.y1 > base - 3);
    eq(own.length, 1, `基线 ${base} 的说明是一块：${show(own)}`);
    eq(own[0].lines, 1, `基线 ${base} 的说明只有一行`);
    assert(own[0].x1 < 412, `基线 ${base} 的说明块不伸到引导点、格号栏：${show(own)}`);
  }
  assert(!blocks.some((b) => b.x0 >= 80 && b.x0 < 105 && b.x1 > 108), `行号不与说明并在一起：${show(blocks.filter((b) => b.x0 >= 80 && b.x0 < 105 && b.x1 > 108))}`);
  assert(blocks.filter((b) => b.x0 >= 86 && b.x1 <= 106).length >= 10, "行号各自成块");
  // "If someone … check here . . ▶ 11b ☐"：两个点的引导点后面另是一块
  assert(blocks.some((b) => b.x0 > 350 && b.x0 < 380 && b.y0 < 99 && b.y1 > 99), "引导点后面的\"▶ 11b ☐\"另是一块");
  // 分节标题
  const side = blocks.filter((b) => b.x0 < 35 && b.x1 < 85);
  assert(side.some((b) => b.lines === 3 && b.y0 < 56 && b.y1 > 82), `"Tax / Compu- / tation"一块三行：${show(side)}`);
  assert(side.some((b) => b.lines === 1 && b.y0 > 158 && b.y1 < 176) && side.some((b) => b.y0 > 175 && b.y1 < 190), `"Credits"与小字注各是一块：${show(side)}`);
  assert(side.some((b) => b.lines === 2 && b.y0 > 205 && b.y1 < 240), `"Other / Taxes"一块两行：${show(side)}`);
  // 底图：引导点、粗横线、虚线都在
  const g = decodeGrayPng(Buffer.from(t!.background));
  const sx = g.w / pages[0].width, sy = g.h / pages[0].height;
  const ink = (x0: number, y0: number, x1: number, y1: number) => {
    let n = 0;
    for (let y = Math.round(y0 * sy); y < Math.round(y1 * sy); y++) for (let x = Math.round(x0 * sx); x < Math.round(x1 * sx); x++) if (g.data[y * g.w + x] < 128) n++;
    return n;
  };
  assert(ink(300, 57, 436, 61) > 50, "第一行的引导点留在底图上");
  let cols = 0;
  for (let x = 31; x < 444; x++) if (ink(x, 160.5, x + 1, 164) > 0) cols++;
  assert(cols >= 0.95 * 413, `碰着字的粗横线留在底图上：${cols}/413 列有墨迹`);
  assert(ink(300, 200, 440, 202) > 50, "第 17 行下的虚线留在底图上");
  // 手写的"Jan. 1,"与印刷的"Date"各是一块
  assert(!blocks.some((b) => b.y0 < 637 && b.y1 > 655 && b.x0 < 310 && b.x1 > 305), `"Date"与手写的"Jan. 1,"不并：${show(blocks.filter((b) => b.y1 > 630))}`);
});

await test("扫描表单的第 34 行、签名栏（scan-line-form-2.pdf，2026-12-04 会话 b5230d7c 1988 年 1040 表第 2 页）：大括号左边三行标签一块，括号右边两条\"●\"各是一块，\"line 26).\"碰着下一行勾选框的\")\"在第二条的块里；勾选框撑高的一行字号不比别的说明行大；声明一块两行，下面的\"Date\"\"Your occupation\"各是一块；碰着竖线的手写笔画留在底图上", async () => {
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pages = await extractPdf(await fixture("scan-line-form-2.pdf"), { scanBlocks: true });
  const t = pages[0].scan?.textBlocks;
  assert(t, "表单页拆块");
  const blocks = t!.blocks;
  const show = (bs: typeof blocks) => JSON.stringify(bs.map((b) => [b.x0, b.y0, b.x1, b.y1, b.lines, b.size].map((v) => Math.round(v * 10) / 10)));
  // 生成脚本：第 34 行基线 116、125、134；大括号 158–162；第二条的")"从 408.2 起，碰着的框从 409.9 起、126.5–136.5
  const label = blocks.filter((b) => b.x0 > 105 && b.x0 < 112 && b.y0 < 116 && b.y1 > 132);
  assert(label.length === 1 && label[0].lines === 3 && label[0].x1 < 158, `括号左边"Enter the / larger / of:"一块三行：${show(label)}`);
  assert(!blocks.some((b) => b.x0 < 156 && b.x1 > 164 && b.y0 < 132 && b.y1 > 112), `没有块跨过大括号：${show(blocks.filter((b) => b.x0 < 156 && b.x1 > 164 && b.y0 < 140 && b.y1 > 105))}`);
  const first = blocks.filter((b) => b.x0 > 166 && b.x0 < 172 && b.y0 < 113 && b.y1 > 113);
  const second = blocks.filter((b) => b.x0 > 166 && b.x0 < 172 && b.y0 < 122 && b.y1 > 122);
  assert(first.length === 1 && second.length === 1 && first[0] !== second[0] && first[0].lines === 1 && second[0].lines === 1, `两条"●"各是一块：${show([...first, ...second])}`);
  assert(second[0].x1 > 410.5, `"line 26)."的")"在第二条的块里：${show(second)}`);
  assert(!blocks.some((b) => b.x0 > 395 && b.x0 < 411 && b.y0 < 122 && b.y1 > 134), `")"与框不单成一块：${show(blocks.filter((b) => b.x0 > 395 && b.x0 < 411 && b.y1 > 110 && b.y0 < 140))}`);
  // "Check ▶ ☐ … Penalty: $"（基线 236）：框撑高了这一行，字号不比别的说明行大
  const check = blocks.find((b) => b.x0 > 105 && b.x0 < 112 && b.y0 < 233 && b.y1 > 233);
  const rows = blocks.filter((b) => b.x0 > 105 && b.x0 < 112 && b.lines === 1 && b.y0 > 140 && b.y1 < 228);
  assert(check && rows.length >= 5 && check.size <= Math.max(...rows.map((b) => b.size)), `"Check"一行的字号 ${check?.size}，别的说明行 ${rows.map((b) => b.size).join("/")}`);
  // 声明两行（基线 266、273.5），下面"Date"（正中）、"Your occupation"（390 起，基线 284）
  const decl = blocks.filter((b) => b.x0 < 90 && b.y0 < 263 && b.y1 > 262);
  assert(decl.length === 1 && decl[0].lines === 2 && decl[0].y1 < 278, `声明一块两行，不带下面的标签：${show(decl)}`);
  assert(blocks.some((b) => b.x0 > 310 && b.x1 < 345 && b.y0 > 276 && b.y1 < 287), `"Date"自成一块：${show(blocks.filter((b) => b.y0 > 270 && b.y1 < 290))}`);
  assert(blocks.some((b) => b.x0 > 386 && b.x0 < 392 && b.y0 > 276 && b.y1 < 287), `"Your occupation"自成一块：${show(blocks.filter((b) => b.y0 > 270 && b.y1 < 290))}`);
  // 手写的一笔：从"Spouse's occupation"一行（基线 318）伸下来，碰着左边的竖线，不当成"表格线带着的字母"抹掉
  const g = decodeGrayPng(Buffer.from(t!.background));
  const sx = g.w / pages[0].width, sy = g.h / pages[0].height;
  let n = 0;
  for (let y = Math.round(315.6 * sy); y < Math.round(323 * sy); y++) for (let x = Math.round(385.3 * sx); x < Math.round(388.8 * sx); x++) if (g.data[y * g.w + x] < 128) n++;
  assert(n > 20, `碰着竖线的手写笔画留在底图上：${n} 个像素`);
});

await test("扫描表单的格号、签名栏的标签（scan-line-form-3.pdf，2026-12-05 会话 ca0c2a1f 1988 年 1040 表第 2 页）：坐在行线上的\"9\"进了格号\"49\"的块图；\"Date\"不与上面手写的日期并块，手写的日期补全成一块；手写的一笔碰着\"P\"的标签整行一块、记 touched \"label\"（1.4.14 起分 label、hand）；后面紧贴手写邮编的\"ZIP code\"不记", async () => {
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pages = await extractPdf(await fixture("scan-line-form-3.pdf"), { scanBlocks: true });
  const t = pages[0].scan?.textBlocks;
  assert(t, "表单页拆块");
  const blocks = t!.blocks;
  const show = (bs: typeof blocks) => JSON.stringify(bs.map((b) => [b.x0, b.y0, b.x1, b.y1, b.lines, b.size].map((v) => Math.round(v * 10) / 10).concat(b.touched ? ["touched"] as any : [])));
  // 生成脚本：第 49 行基线 200，"4"从 452 起、略高，"9"坐在 200.2 的行线上
  const row49 = blocks.filter((b) => b.x0 > 450 && b.x0 < 454 && b.y0 < 197 && b.y1 > 197);
  assert(row49.length === 1 && row49[0].x1 > 462, `"49"一块，块伸到"9"的右边：${show(row49)}`);
  // 块图里有"9"：块图右半边有墨迹
  const g = decodeGrayPng(row49[0].png);
  let right = 0;
  for (let y = 0; y < g.h; y++) for (let x = Math.floor(g.w * 0.55); x < g.w; x++) if (g.data[y * g.w + x] < 128) right++;
  assert(right > 30, `块图右半边（"9"）有 ${right} 个墨迹像素`);
  // "Date"（基线 318.2）自成一块，不与手写的"Jan. 1,"（基线 313）并块
  const date = blocks.filter((b) => b.x0 > 318 && b.x1 < 342 && b.y0 > 305 && b.y1 < 320);
  assert(date.length === 1, `"Date"自成一块：${show(blocks.filter((b) => b.y0 > 290 && b.y1 < 325))}`);
  // 手写的"Jan. 1,"（320 起，到 376）原来分成"Jan."与"1,"两块：顺着行补全成一块，记 touched（块图是框里全部的墨迹）
  const hand = blocks.filter((b) => b.y0 < 300 && b.y1 > 310 && b.x1 > 318 && b.x0 < 376);
  assert(hand.length === 1 && hand[0].touched === "hand" && hand[0].x0 < 317 && hand[0].x1 > 374, `手写的日期一块、记 touched "hand"：${show(hand)}`);
  // "Preparer's social security no."（460 起，基线 352）：手写的一笔与"P"连成一团，标签整行一块，记 touched
  const label = blocks.filter((b) => b.y0 < 349 && b.y1 > 349 && b.x1 > 540);
  assert(label.length === 1 && label[0].touched === "label" && label[0].x0 < 461, `标签整行一块、记 touched "label"：${show(label)}`);
  // 1.4.14：标签块只是标签那一行（调用方去掉框里的墨迹、写上译文）；上面手写的那一笔连着"P"的一团另是手写的块，块图不带标签框里的墨迹
  assert(label[0].y0 > 340 && label[0].y1 < 354, `标签块只占标签那一行：${show(label)}`);
  // "ZIP code"（410 起，基线 376）：后面紧贴着手写的"5"，标签本身完整，照常换成译文
  const zip = blocks.filter((b) => b.x0 > 405 && b.x0 < 412 && b.y0 < 373 && b.y1 > 373);
  assert(zip.length === 1 && !zip[0].touched && zip[0].x1 < 442, `"ZIP code"一块、不记 touched：${show(zip)}`);
  // 写进 Word 的 descr 照样分 label、hand（1.4.13 只写 true，调用方分不出哪块能写回译文）
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { data } = await pdfToDocx(await fixture("scan-line-form-3.pdf"), { mode: "flow", scanBlocks: true });
  const kinds = [...docXml(data).matchAll(/&quot;touched&quot;:(true|&quot;(\w+)&quot;)/g)].map((m) => m[2] ?? m[1]);
  assert(kinds.includes("label") && kinds.includes("hand") && !kinds.includes("true"), `descr 的 touched：${kinds.join(",")}`);
});

await test("扫描表单首页的版式（scan-line-form-4.pdf，2026-12-06 会话 1fd6a0a8 1988 年 1040 表第 1 页）：竖线一段段的也认作表单；表头大字与旁边两行小字分开；隔着勾选框的行号；上下两行粘连的粗体小字归回各行；碰着表格框线的字拆下来；局部的栏间空白拆开同一行；贴着竖线的词、填写线上的手写、粘连的大号标题；降部落在横线与竖线交点旁的字", async () => {
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pages = await extractPdf(await fixture("scan-line-form-4.pdf"), { scanBlocks: true });
  const t = pages[0].scan?.textBlocks;
  assert(t, "表单页拆块");
  const blocks = t!.blocks;
  const show = (bs: typeof blocks) => JSON.stringify(bs.map((b) => [b.x0, b.y0, b.x1, b.y1, b.lines, b.size].map((v) => Math.round(v * 10) / 10).concat(b.touched ? [b.touched] as any : [])));
  const within = (x0: number, y0: number, x1: number, y1: number) => blocks.filter((b) => b.x0 < x1 && b.x1 > x0 && b.y0 < y1 && b.y1 > y0);
  // 表头：特大的"9000"（30–113 pt）一块，右边两行小字（121 起）另成块，不在"9000"的块里
  const big = within(30, 25, 115, 47).filter((b) => b.x0 < 35);
  assert(big.length === 1 && big[0].x1 < 118, `"9000"一块、不带右边的小字：${show(within(25, 20, 260, 50))}`);
  assert(within(121, 26, 250, 44).filter((b) => b.x0 >= 118).length >= 1, `小字另成块：${show(within(25, 20, 260, 50))}`);
  // 报税身份：行号"1"…"5"（60 pt）各自一块（行号与说明之间隔着勾选框，近七个字高），说明从 110 起
  const numbers = blocks.filter((b) => b.x0 > 57 && b.x1 < 69 && b.y0 > 60 && b.y1 < 140);
  assert(numbers.length === 5, `五个行号各自一块：${show(within(55, 60, 360, 140))}`);
  // 第 5 行的说明（基线 136，下面的横线连着页边的竖线，"g""y""("碰着它）整行一块，不并进第 4 行的两行说明
  const row5 = within(105, 128, 360, 139).filter((b) => b.x0 > 100);
  assert(row5.length === 1 && row5[0].y0 > 126 && row5[0].x1 > 350, `第 5 行的说明一块：${show(within(105, 100, 360, 140))}`);
  // 右栏"No. of boxes / checked on 6a / and 6b"：一块，不按手写算
  const right = within(468, 236, 530, 262);
  assert(right.length === 1 && !right[0].touched, `右栏的说明一块：${show(right)}`);
  // 行数按三行算：粘连的字形（No. 的 N 连着下一行的 ch）够到下一行，行框不按它量，否则相邻两行重叠、算成一行；
  // 块的行数是全页判断粗体的基准（两行以上的块），1040 第 2 页就因少算一行，行号 41、47、57、58 不再标粗体
  eq(right[0].lines, 3, `右栏的说明三行：${show(right)}`);
  // 受抚养人表的最后一栏（400–438 pt）与右栏（446 起）：没有一块跨过两者之间的空白
  const across = within(390, 270, 520, 325).filter((b) => b.x0 < 438 && b.x1 > 446);
  assert(across.length === 0, `表的最后一栏与右栏不并块：${show(within(390, 270, 520, 325))}`);
  // 表格框里的第 23 行（基线 592，"right""through"的"g"碰着下面的横线）：整行一块，从 110 到 488
  const row23 = within(105, 584, 495, 595);
  assert(row23.length === 1 && row23[0].x0 < 111 && row23[0].x1 > 486 && row23[0].y0 > 582, `第 23 行一块：${show(within(100, 560, 500, 620))}`);
  // "lived here"（400 起，"l"贴着 399.25–400.25 的竖线，竖线连着各行横线和页边，是整页的框）在表头的块里
  const lived = within(398, 283, 438, 289).filter((b) => b.x0 < 438);
  assert(lived.length === 1 && lived[0].x0 < 401 && !lived[0].touched, `"lived here"一块、从竖线边起：${show(within(390, 270, 440, 292))}`);
  // "● lived with you"（基线约 307.5，446 起）后面的填写线（520–548）和线上手写的"2"不在它的块里
  const live = within(446, 303, 500, 307).filter((b) => b.x0 > 440 && b.x0 < 450);
  assert(live.length === 1 && live[0].x1 < 519, `"● lived with you"的块不带手写的"2"：${show(within(440, 296, 560, 312))}`);
  // 左栏大号粗体的分节标题"Adjustments / to Income"（40 起，"j"连着下一行的"I"）：一块，不当手写
  const head = within(38, 365, 125, 390).filter((b) => b.x0 < 45);
  assert(head.length === 1 && !head[0].touched && head[0].x1 > 110 && head[0].y1 > 386 && head[0].y0 < 368, `标题一块：${show(within(30, 355, 130, 395))}`);
  // 第 23 行的"your"（"y"的降部落在横线上、旁边就是下面格子"24"的右边线和横线的交点，交点右边横线断开一小道）：进块，底图上横线以上不留墨迹
  const g = decodeGrayPng(Buffer.from(t!.background));
  const sx = g.w / pages[0].width, sy = g.h / pages[0].height;
  const ink = (x0: number, y0: number, x1: number, y1: number) => {
    let n = 0;
    for (let y = Math.round(y0 * sy); y < Math.round(y1 * sy); y++) for (let x = Math.round(x0 * sx); x < Math.round(x1 * sx); x++) if (g.data[y * g.w + x] < 128) n++;
    return n;
  };
  const yr = row23[0];
  eq(ink(yr.x0, 585, yr.x1, 592.6), 0, `第 23 行的字（含"your"）都进了块：${show(row23)}`);
  assert(ink(100, 593.3, 560, 594.3) > 0.9 * 460 * sx, "第 23 行下面的横线留在底图上");
});

await test("歪了的黑白扫描表单（scan-line-form-5.pdf，2026-12-07 会话 0fa90e58 1988 年 Form 4562）：整页歪 1.4° 的黑白扫描先转正、认作表单，每一行说明各是一块、单行；降部压着表格上边线的分节标题自成一块，不与线下(c)栏两行表头并；底图的 descr 记下附图（没有）与表单", async () => {
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pages = await extractPdf(await fixture("scan-line-form-5.pdf"), { scanBlocks: true });
  assert(Math.abs(Math.abs(pages[0].deskewed ?? 0) - 1.4) <= 0.3, `转正约 1.4°：${pages[0].deskewed}`);
  const t = pages[0].scan?.textBlocks;
  assert(t, "表单页拆块");
  assert(t!.form === true, "认作表单");
  eq(JSON.stringify(t!.figures), "[]", "没有附图");
  const blocks = t!.blocks;
  const show = (bs: typeof blocks) => JSON.stringify(bs.map((b) => [b.x0, b.y0, b.x1, b.y1, b.lines].map(Math.round)));
  // 13 行说明（与 scan-line-form.pdf 同一页）：转正后各是一块、单行，起点在说明一栏
  const bases = [60, 74, 88, 102, 116, 130, 144, 170, 184, 198, 220, 234, 248];
  for (const base of bases) {
    const own = blocks.filter((b) => Math.abs(b.x0 - 110) <= 3 && b.y0 < base - 3 && b.y1 > base - 3);
    eq(own.length, 1, `基线 ${base} 的说明是一块：${show(blocks.filter((b) => b.y0 < base && b.y1 > base - 8))}`);
    eq(own[0].lines, 1, `基线 ${base} 的说明只有一行：${show(own)}`);
  }
  // 分节标题（基线 699.4，降部压着 700 的上边线）一块一行；(c)栏两行表头（基线 711、720）另一块
  const near = blocks.filter((b) => b.y1 > 688 && b.y0 < 725);
  const head = near.filter((b) => b.y0 < 699);
  assert(head.length === 1 && head[0].lines === 1 && head[0].y1 < 704, `分节标题自成一块：${show(near)}`);
  const cols = near.filter((b) => b.y0 > 701);
  assert(cols.length === 1 && cols[0].lines === 2, `(c)栏两行表头一块：${show(near)}`);
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { data } = await pdfToDocx(await fixture("scan-line-form-5.pdf"), { mode: "flow", scanBlocks: true });
  assert(/name="pdf2word-scan 1" descr="\{&quot;figures&quot;:\[\],&quot;form&quot;:true\}"/.test(docXml(data)), "底图的 descr 记下附图与表单");
});

await test("手写碰着印刷标签、压着格线（scan-line-form-6.pdf，2026-12-07 会话 0fa90e58 1988 年 Form 4562）：格顶标签下面顶着它的手写姓名、与标签的字连成一团，标签单独一块一行，手写（连同词与词之间隔开的部分）不进块；表格最下一道横线上的手写连着框、中间一个字母断开，也不进块", async () => {
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pages = await extractPdf(await fixture("scan-line-form-6.pdf"), { scanBlocks: true });
  const t = pages[0].scan?.textBlocks;
  assert(t && t.form === true, "表单页拆块、认作表单");
  const blocks = t!.blocks;
  const show = (bs: typeof blocks) => JSON.stringify(bs.map((b) => [b.x0, b.y0, b.x1, b.y1, b.lines].map(Math.round)));
  // 13 行说明照旧各是一块
  for (const base of [60, 74, 88, 102, 116, 130, 144, 170, 184, 198, 220, 234, 248]) {
    const own = blocks.filter((b) => Math.abs(b.x0 - 110) <= 3 && b.y0 < base - 3 && b.y1 > base - 3);
    eq(own.length, 1, `基线 ${base} 的说明是一块：${show(blocks.filter((b) => b.y0 < base && b.y1 > base - 8))}`);
  }
  // 标签（基线 698）一块一行，不带下面的手写（基线 710.5，右到 283）
  const near = blocks.filter((b) => b.y1 > 688 && b.y0 < 716);
  const label = near.filter((b) => b.y0 < 696);
  assert(label.length === 1 && label[0].lines === 1 && label[0].y1 < 702 && label[0].x1 < 215, `标签单独一块：${show(near)}`);
  assert(!near.some((b) => b.y1 > 703), `手写姓名不进块：${show(near)}`);
  // 横线上的手写（基线 770.6，断开的 e 抬高到 768.2）
  const low = blocks.filter((b) => b.y1 > 755 && b.y0 < 775);
  eq(low.length, 0, `格线上的手写不进块：${show(low)}`);
});

await test("正文里画出来的填写线（fill-lines-text.pdf，2026-12-07 会话 3cc8c97e 保密协议）：开头两倍行距、带填写线的一句是一整段，空位是随文字排的一串下划线；条款编号后是左对齐制表位，首行两端对齐不改成右对齐制表位；第 2 条句中的填写线不把条款断开；编号被字体拆成两段的第 3 条（会话 4e39afc1）也是编号、制表符、正文；\"Name:\"\"Title:\"各是一段", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { data } = await pdfToDocx(await fixture("fill-lines-text.pdf"), { mode: "flow" });
  const xml = docXml(data);
  const paras = [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((m) => m[0]);
  const text = (p: string) => [...p.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>|<w:tab\/>/g)].map((m) => (m[1] === undefined ? "\t" : m[1])).join("");
  const texts = paras.map(text).filter((t) => t.trim());
  const show = JSON.stringify(texts.map((t) => t.slice(0, 60)));
  // 没有带下边框的空段落（填写线都进了文字）
  assert(!paras.some((p) => /<w:pBdr>/.test(p) && !text(p).trim()), `没有画填写线的空段落：${show}`);
  const opening = texts.filter((t) => /made and entered into this/.test(t));
  eq(opening.length, 1, `开头一段：${show}`);
  assert(/this _{5,} ?day of _{5,}, _{5,} \(the “Effective Date”\) by and between _{5,} ?a _{5,} ?corporation, and _{5,} ?a _{5,} ?corporation, \(collectively/.test(opening[0]), `开头一整句连同空位：${opening[0]}`);
  // 第 3 条的编号是粗体的"3"加常规体的"."（两个文字片段），同样是编号、制表符、正文
  for (const n of ["1.", "2.", "3."]) {
    const p = paras.find((x) => text(x).startsWith(n + "\t"));
    assert(p, `${n} 编号后是制表符：${show}`);
    assert(/<w:tab w:val="left" w:pos="1440"\/>/.test(p!) && !/<w:tab w:val="right"/.test(p!), `${n} 制表位在 1 英寸、左对齐：${p!.slice(0, 600)}`);
  }
  assert(texts.some((t) => /^2\.\tThis Agreement is to be governed .* laws of the state of _{5,} ?\. Neither Party .* signed by said Party\.$/.test(t)), `第 2 条一整段：${show}`);
  assert(texts.some((t) => /^Name:\s*_{20,}$/.test(t)) && texts.some((t) => /^Title:\s*_{20,}$/.test(t)), `Name、Title 各一段：${show}`);
});

await test("拍照的登记摘录（scan-photo-register.pdf，2026-12-09 会话 60464e6d ABB 登记摘录）：按 72 dpi 存的整页照片缩到 A4；浅灰的笔画加深后拆块，不算表单；标题一行一块，页眉、表头的浅灰标签都在块里；备注一栏按左边的编号每条一块，日期一栏每行一块；不分块时照旧", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pdf = await fixture("scan-photo-register.pdf");
  const [page] = await extractPdf(pdf, { scanBlocks: true });
  eq(page.rescaled?.paper, "A4", `缩到 A4：${JSON.stringify(page.rescaled)}`);
  assert(Math.abs(page.width - 595.3) < 1 && Math.abs(page.height - 834.9) < 1, `页面 ${page.width.toFixed(1)}×${page.height.toFixed(1)} pt`);
  assert((page.faintInk ?? 0) >= 150, `浅笔画加深：${page.faintInk}`);
  eq(page.scan?.textBlocks?.form, false, "不算表单");
  const [plain] = await extractPdf(pdf);
  assert(!plain.rescaled && !plain.faintInk && Math.abs(plain.width - 1980) < 1, `不分块时照旧：${plain.width} pt`);
  const { data, report } = await pdfToDocx(pdf, { mode: "flow", scanBlocks: true });
  assert(report.scanPages?.blocks?.includes(1), `按原位置分块：${JSON.stringify(report.scanPages)}`);
  assert(report.notes.some((n) => /27\.5×38\.6 英寸.*A4/.test(n)), `说明里讲了缩到 A4：${report.notes.join(" / ")}`);
  const xml = docXml(data);
  assert(/<w:pgSz w:w="1190[0-9]" w:h="16[67][0-9]{2}"/.test(xml), `Word 页面是 A4 宽：${/<w:pgSz[^>]*>/.exec(xml)?.[0]}`);
  const blocks = boxesOf(xml, "pdf2word-block 1.");
  const at = (x0: number, x1: number, y0: number, y1: number) => blocks.filter((b) => b.x + b.w / 2 >= x0 && b.x + b.w / 2 <= x1 && b.y >= y0 && b.y <= y1).sort((a, b) => a.y - b.y);
  const title = at(150, 450, 30, 60);
  eq(title.length, 1, "标题一块");
  eq(title[0].info.lines, 1, "标题一行");
  assert(title[0].w >= 250, `标题整行在块里：${title[0].w.toFixed(1)} pt`);
  eq(at(40, 555, 72, 86).length, 3, "页眉三个浅灰标签各在块里");
  eq(at(40, 555, 128, 142).length, 5, "表头五个浅灰标签各在块里");
  // 备注一栏：六条记录，各条之间没有空行，各条的首行与左边的编号同一基线
  const remarks = at(150, 390, 148, 520);
  const lines = [1, 2, 1, 3, 1, 2];
  eq(remarks.length, lines.length, `备注一栏每条一块：${remarks.map((b) => `${b.y.toFixed(1)}/${b.info.lines}`).join(" ")}`);
  let y = 152;
  for (const [k, b] of remarks.entries()) {
    assert(Math.abs(b.y - y) <= 2.5, `第 ${k + 1} 条从编号那一行起：${b.y.toFixed(1)} pt，应为 ${y}`);
    eq(b.info.lines, lines[k], `第 ${k + 1} 条的行数`);
    y += lines[k] * 12.5;
  }
  const dates = at(418, 555, 148, 300);
  eq(dates.length, 7, `日期一栏每行一块：${dates.map((b) => `${b.y.toFixed(1)}/${b.info.lines}`).join(" ")}`);
  assert(dates.every((b, k) => b.info.lines === 1 && Math.abs(b.y - (152 + 12.5 * k)) <= 2.5), "每块一行，与左边的编号对齐");
});

await test("填好的表格、两端对齐的填写项与双栏正文（filled-form-columns.pdf，2026-12-10 会话 8949e9fb Bank Leumi 销户指令）：叠印在下划线上的值写到线上（带下划线、在同一段），标签单独一行、线上写着值的，标签与线各成一段；被撑开的标签行、手动换行前拉满的一行不按制表间距拆开；2.1 款首行与续行（编号与首词在同一片段）是一段；带下划线的标题不并进正文；双栏正文不当成术语索引写成表格", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { data, report } = await pdfToDocx(await fixture("filled-form-columns.pdf"), { mode: "flow" });
  const xml = docXml(data);
  const paras = [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((m) => m[0]);
  const text = (p: string) => [...p.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>|<w:tab\/>/g)].map((m) => (m[1] === undefined ? "\t" : m[1])).join("");
  const texts = paras.map(text).filter((t) => t.trim());
  const show = JSON.stringify(texts.map((t) => t.slice(0, 70)));
  const at = (re: RegExp) => texts.findIndex((t) => re.test(t));
  eq(report.tables, 0, `没有表格：${show}`);
  assert(!/<w:tbl>/.test(xml), "文档里没有表格");
  // 值写在线上：与下划线同段，值本身带下划线；没有只有值的段落，也没有值接在整串下划线后面
  assert(at(/^_+864_+ Branch$/) >= 0, `"864" 在 "____ Branch" 的线上：${show}`);
  assert(at(/^Date: _*October 29, 2026_*$/) >= 0, `日期在 "Date: ____" 的线上：${show}`);
  for (const v of ["864", "October 29, 2026", "BANK OF EXAMPLE (HONG KONG) LIMITED", "SWIFT: EXMPHKHHXXX", "012", "012-875-2-103333-3"]) {
    assert(!texts.some((t) => t.trim() === v), `${v} 不单独成段：${show}`);
    const run = [...xml.matchAll(/<w:r>(?:(?!<\/w:r>)[\s\S])*<\/w:r>/g)].map((m) => m[0]).find((r) => text(r) === v);
    assert(run && /<w:u w:val="single"\/>/.test(run), `${v} 带下划线：${run?.slice(0, 300)}`);
  }
  assert(!texts.some((t) => /_{5,}(?:BANK|SWIFT|012)/.test(t) && !/_{1,4}012/.test(t)), `值不接在整串下划线后面：${show}`);
  // 标签单独一行、线上写着值的：标签与线各成一段（标签行没有制表符）
  const pairs: Array<[string, RegExp]> = [
    ["Bank:", /^BANK OF EXAMPLE \(HONG KONG\) LIMITED_+$/],
    ["Name of Branch:", /^SWIFT: EXMPHKHHXXX_+ No\. of Branch: _*012_+$/],
    ["Shekel Account No.", /^012-875-2-103333-3_+$/],
    ["Foreign Currency Account No.", /^_*012-875-2-103333-3_+$/],
  ];
  for (const [label, line] of pairs) {
    const k = texts.indexOf(label);
    assert(k >= 0, `"${label}" 单独一段、没有制表符：${show}`);
    assert(line.test(texts[k + 1] ?? ""), `"${label}" 下一段是它的线：${texts[k + 1]}`);
  }
  assert(!texts.some((t) => /\w\t\w/.test(t.replace(/^\d+\.\t/, ""))), `词与词之间没有制表符：${show}`);
  // 2.1 款：编号与首词在同一片段，续行从编号后的正文处起排
  assert(at(/^2\.1 We hereby request you to close our accounts after we shall have fully and accurately carried out all the actions required by you, provided that all acts are done by ____ \/ ____ \/ ____\.$/) >= 0, `2.1 款一段：${show}`);
  // 带下划线的标题单独一段；正文连同手动换行前拉满的 "transferee account:" 是一段
  assert(at(/^5\.\tCredit Balances in Current Accounts$/) >= 0, `第 5 条标题单独一段：${show}`);
  assert(at(/^Whereas it has been proposed to us to receive the balance standing to our credit by a bank transfer to the transferee account: If by the date of expiry of the transition period we shall not have withdrawn all of the balance, we instruct you to transfer the balances to the transferee account\.$/) >= 0, `第 5 条正文一段：${show}`);
  // 右栏：填写项一段；与左栏共用基线的正文一段（不与左栏一行一行交错）
  assert(at(/^Type of Deposit Account: _+ Model No\.: _+ Principal Amount: _+$/) >= 0, `右栏的填写项一段：${show}`);
  assert(at(/^we hereby instruct you to cancel the standing orders for making deposits to the deposit accounts and also not to renew the deposits for an additional period, and to withdraw the balances standing to our credit in the deposit accounts and to credit our current account held with you therewith\.$/) >= 0, `右栏正文一段：${show}`);
});

await test("拍照页上浅的标点与竖列上方的短行（scan-photo-points.pdf，2026-12-11 会话 6efe8934 ABB 登记摘录）：小数点、千分位逗号、斜杠、冒号比墨迹浅，块图上都画着；“Ref”一栏编号排成的一长条不把上方隔得很远的“to:”一起去掉，“to:”在块里、底图上没有它", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { extractPdf } = await import("../src/services/pdfConvert/extract.js");
  const pdf = await fixture("scan-photo-points.pdf");
  const truth = JSON.parse(String(await fixture("scan-photo-points.truth.json"))) as { to: [number, number]; points: Array<{ char: string; box: [number, number, number, number] }> };
  const [page] = await extractPdf(pdf, { scanBlocks: true });
  assert((page.faintInk ?? 0) >= 150, `浅笔画加深：${page.faintInk}`);
  const { data } = await pdfToDocx(pdf, { mode: "flow", scanBlocks: true });
  const zip = new ZipPackage(data);
  const xml = docXml(data);
  // 块图在框里的位置与大小：表格的格里的块，框比块图宽（frame），块图仍在块的原位置、原大小
  const blocks = boxesOf(xml, "pdf2word-block 1.").map((b) => {
    const a = xml.slice(xml.lastIndexOf("<wp:anchor", xml.indexOf(`name="${b.name}"`)), xml.indexOf("</wp:anchor>", xml.indexOf(`name="${b.name}"`)));
    const inner = /<wp:inline\b[^>]*><wp:extent cx="(\d+)" cy="(\d+)"/.exec(a)!;
    return { ...b, pw: Number(inner[1]) / 12700, ph: Number(inner[2]) / 12700, img: decodeGrayPng(pictureOf(zip, b.name.replace("block", "text"))) };
  });
  const [tx, ty] = truth.to;
  const to = blocks.find((b) => b.x <= tx + 1 && b.x + b.pw >= tx + 5 && b.y <= ty + 3 && b.y + b.ph >= ty + 6);
  assert(to, `"to:" 在块里：${JSON.stringify(blocks.map((b) => [b.name, Math.round(b.x), Math.round(b.y)]))}`);
  const base = zip.read(`word/${new RegExp(`Id="${/r:embed="([^"]+)"/.exec(xml.slice(xml.indexOf('name="pdf2word-scan 1"')))![1]}"[^>]*Target="([^"]+)"`).exec(zip.readText("word/_rels/document.xml.rels"))![1]}`);
  const bg = base[25] === 0 ? decodeGrayPng(base) : (() => { const c = decodeRgbPng(base); const one = new Uint8Array(c.w * c.h); for (let i = 0; i < one.length; i++) one[i] = c.data[3 * i + 1]; return { w: c.w, h: c.h, data: one }; })();
  const s = bg.w / page.width;
  let darkest = 255;
  for (let y = Math.floor(ty * s); y < Math.ceil((ty + 7) * s); y++) for (let x = Math.floor(tx * s); x < Math.ceil((tx + 6) * s); x++) darkest = Math.min(darkest, bg.data[y * bg.w + x]);
  assert(darkest >= 200, `底图上没有 "to:"：最深 ${darkest}`);
  const missing: string[] = [];
  for (const p of truth.points) {
    const cx = (p.box[0] + p.box[2]) / 2, cy = (p.box[1] + p.box[3]) / 2;
    const b = blocks.find((q) => cx >= q.x && cx <= q.x + q.pw && cy >= q.y && cy <= q.y + q.ph);
    if (!b) { missing.push(`${p.char}@${cx.toFixed(1)},${cy.toFixed(1)} 不在块里`); continue; }
    const sx = b.img.w / b.pw, sy = b.img.h / b.ph;
    let v = 255;
    for (let y = Math.max(0, Math.floor((p.box[1] - b.y) * sy)); y < Math.min(b.img.h, Math.ceil((p.box[3] - b.y) * sy) + 1); y++)
      for (let x = Math.max(0, Math.floor((p.box[0] - b.x) * sx)); x < Math.min(b.img.w, Math.ceil((p.box[2] - b.x) * sx) + 1); x++) v = Math.min(v, b.img.data[y * b.img.w + x]);
    if (v >= 235) missing.push(`${p.char}@${cx.toFixed(1)},${cy.toFixed(1)}（${b.name}）`);
  }
  eq(missing.length, 0, `浅标点都画进块图：缺 ${missing.join("、")}`);
});

await test("信函末尾的 \"Yours faithfully,\"（letter-close-columns.pdf，2026-12-11 会话 0ed9a68d Bank Leumi 销户指示第 11 页）：左栏第 19 条的话接到右栏顶上，两栏之下左栏范围里的 \"Yours faithfully,\" 排在两栏之后，不夹在第 19 条中间；第 19 条正文是一段；对照页左栏末尾以句号收尾、下面隔空行的一段仍在右栏之前", async () => {
  const { pdfToDocx } = await import("../src/services/pdfConvert/index.js");
  const { data } = await pdfToDocx(await fixture("letter-close-columns.pdf"), { mode: "flow" });
  const xml = docXml(data);
  const texts = [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((m) => [...m[0].matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((t) => t[1]).join("")).filter((t) => t.trim());
  const show = JSON.stringify(texts.map((t) => t.slice(0, 50)));
  const at = (re: RegExp) => texts.findIndex((t) => re.test(t));
  const yours = at(/^Yours faithfully,$/), last = at(/^All the confirmations and instructions/), name = at(/^Name$/);
  assert(yours >= 0 && last >= 0, `两处都在：${show}`);
  assert(yours > last, `"Yours faithfully," 在第 22 条之后：${show}`);
  assert(name < 0 || name > yours, `签署表在 "Yours faithfully," 之后：${show}`);
  assert(at(/^The address to which any notices will be sent in connection with our accounts after the closure thereof will be our last address recorded in the Bank’s records\./) >= 0, `第 19 条正文是一段：${show}`);
  // 对照页：左栏末尾以句号收尾，隔空行的一段比右栏低，仍按栏读（先左栏后右栏）
  const left = at(/^Final left paragraph/), right = at(/^The Bank may correct an error/);
  assert(left >= 0 && right > left, `对照页仍按栏读：${show}`);
});

// ---------------------------------------------------------------------------
console.log("\n上传时转换：图片、PowerPoint、纯文本");
// ---------------------------------------------------------------------------

const uploadDefaults = { mode: "default" as const, trackChanges: false, author: "测试" };
const paraTexts = (buf: Buffer) => [...docXml(buf).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((m) => ({
  style: /<w:pStyle w:val="(\w+)"/.exec(m[0])?.[1] ?? "", ilvl: /<w:ilvl w:val="(\d)"/.exec(m[0])?.[1],
  text: [...m[0].matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((t) => t[1]).join(""), image: m[0].includes("<w:drawing>"),
}));

await test("uploadKind：png / jpg / jpeg / pptx / ppt 上传时转换，其他类型不转换", async () => {
  const { uploadKind } = await import("../src/services/uploadConvert/index.js");
  eq(uploadKind("a.PNG"), "image", "png"); eq(uploadKind("a.jpg"), "image", "jpg"); eq(uploadKind("a.jpeg"), "image", "jpeg");
  eq(uploadKind("a.pptx"), "pptx", "pptx"); eq(uploadKind("a.ppt"), "ppt", "ppt");
  for (const f of ["a.docx", "a.md", "a.txt", "a.html", "a.pdf", "a.doc"]) eq(uploadKind(f), null, f);
});

for (const [name, w, h, ext] of [["photo.png", 640, 400, "png"], ["photo.jpg", 300, 900, "jpeg"]] as const) {
  await test(`图片上传（${name}）：转换为嵌入原图的 Word 会话，原图字节不变、可下载原件，横竖向按图片比例`, async () => {
    const img = await fixture(name);
    const s = await Session.create(img, name, uploadDefaults);
    eq(s.meta.format, "docx", "格式");
    eq(s.meta.filename, "photo.docx", "文件名");
    eq(s.meta.sourceExt, name.split(".")[1], "原件扩展名");
    assert(s.meta.versions[0].label.startsWith("由图片转换"), `版本说明：${s.meta.versions[0].label}`);
    const up = await s.uploaded();
    assert(up.data.equals(img) && up.filename === name, "原件原样保存");
    const pkg = new ZipPackage(s.current());
    const media = pkg.names().filter((n) => n.startsWith("word/media/"));
    eq(media.length, 1, "一张图片");
    assert(pkg.read(media[0]).equals(img), "图片不重新压缩");
    assert(pkg.readText("[Content_Types].xml").includes(`Extension="${ext}"`), "内容类型登记图片扩展名");
    const xml = docXml(s.current());
    eq(xml.includes('w:orient="landscape"'), w > h, "页面方向");
    const cx = Number(/<wp:extent cx="(\d+)" cy="(\d+)"/.exec(xml)?.[1]), cy = Number(/<wp:extent cx="(\d+)" cy="(\d+)"/.exec(xml)?.[2]);
    assert(Math.abs(cx / cy - w / h) < 0.01, `保持宽高比：${cx}/${cy}`);
    assert(cy <= (w > h ? 595.3 : 841.9) * 12700, "不超出页面");
    assert(s.meta.origin?.report.includes(`${w}×${h}`), `转换报告：${s.meta.origin?.report}`);
  });
}

await test("图片上传：内容不是 PNG / JPEG 时给出明确的错误", async () => {
  let msg = "";
  try { await Session.create(Buffer.from("not an image at all"), "坏图.png", uploadDefaults); } catch (e: any) { msg = e.message; }
  assert(/不是 PNG \/ JPEG/.test(msg), `错误信息：${msg}`);
});

// ---- pdf2word 1.5.0：PNG / JPEG 输入先包成一页 PDF（imagePdf.ts），再按扫描页转换 ----
{
  const { imageToPdf, sniffImage } = await import("../src/services/pdfConvert/imagePdf.js");
  /** 包成的 PDF 里那张图的字典与解压后的像素 */
  const pdfImage = (pdf: Buffer) => {
    const s = pdf.toString("latin1");
    const m = /\/Subtype \/Image ([^\n]*?)\/Length (\d+) >>\nstream\n/.exec(s)!;
    const at = m.index + m[0].length;
    const data = pdf.subarray(at, at + Number(m[2]));
    return { dict: m[1], data, pixels: /FlateDecode/.test(m[1]) ? zlibSync.inflateSync(data) : data, mediaBox: /MediaBox \[([^\]]*)\]/.exec(s)![1], content: /cm \/Im0 Do/.test(s) ? /q ([^\n]*) cm/.exec(s)![1] : "" };
  };
  /** 最小的 PNG 编码器：每行依次用 0–4 五种过滤，覆盖去过滤的每个分支 */
  const pngOf = (w: number, h: number, color: number, depth: number, rows: Buffer[], extra: Array<[string, Buffer]> = []) => {
    const chunk = (type: string, data: Buffer) => {
      const len = Buffer.alloc(4); len.writeUInt32BE(data.length);
      const crc = Buffer.alloc(4); crc.writeUInt32BE(zlibSync.crc32(Buffer.concat([Buffer.from(type, "latin1"), data])) >>> 0);
      return Buffer.concat([len, Buffer.from(type, "latin1"), data, crc]);
    };
    const ch = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 }[color]!;
    const bpp = Math.max(1, (ch * depth) >> 3);
    const filtered: Buffer[] = [];
    rows.forEach((row, y) => {
      const ft = y % 5, prev = y ? rows[y - 1] : Buffer.alloc(row.length), out = Buffer.alloc(row.length + 1);
      out[0] = ft;
      for (let x = 0; x < row.length; x++) {
        const a = x >= bpp ? row[x - bpp] : 0, b = prev[x], c = x >= bpp ? prev[x - bpp] : 0;
        const p = a + b - c, pa = Math.abs(p - a), pb = Math.abs(p - b), pc = Math.abs(p - c);
        const pred = [0, a, b, (a + b) >> 1, pa <= pb && pa <= pc ? a : pb <= pc ? b : c][ft];
        out[x + 1] = (row[x] - pred) & 0xff;
      }
      filtered.push(out);
    });
    const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = depth; ihdr[9] = color;
    return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk("IHDR", ihdr), ...extra.map(([t, d]) => chunk(t, d)), chunk("IDAT", zlibSync.deflateSync(Buffer.concat(filtered))), chunk("IEND", Buffer.alloc(0))]);
  };

  await test("图片转 PDF：按内容识别 PNG / JPEG；JPEG 原样嵌入", async () => {
    eq(sniffImage(await fixture("photo.png")), "png", "png");
    eq(sniffImage(await fixture("photo.jpg")), "jpeg", "jpeg");
    eq(sniffImage(Buffer.from("%PDF-1.4")), null, "pdf 不是图片");
    const jpg = await fixture("photo.jpg");
    const r = imageToPdf(jpg);
    const im = pdfImage(r.pdf);
    assert(im.data.equals(jpg) && /DCTDecode/.test(im.dict), "JPEG 不重新压缩");
    assert(r.fitted && r.width === 300 && r.height === 900, `尺寸：${r.width}×${r.height}`);
    const [, , W, H] = im.mediaBox.split(" ").map(Number);
    assert(Math.abs(H - 841.89) < 0.01 && Math.abs(W / H - 300 / 900) < 0.001, `没有分辨率时缩放到 A4：${im.mediaBox}`);
  });

  await test("图片转 PDF：PNG 五种行过滤、RGBA 合成白底、调色板 + tRNS、1 位黑白保留位深", async () => {
    const w = 7, h = 11;
    // RGBA 8 位：合成到白底
    const rgba = Array.from({ length: h }, (_, y) => Buffer.from(Array.from({ length: w * 4 }, (_, i) => (i % 4 === 3 ? (y * 23 + i) & 0xff : (y * 37 + i * 11) & 0xff))));
    let im = pdfImage(imageToPdf(pngOf(w, h, 6, 8, rgba)).pdf);
    assert(/DeviceRGB \/BitsPerComponent 8/.test(im.dict), im.dict);
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) for (let k = 0; k < 3; k++) {
      const v = rgba[y][x * 4 + k], a = rgba[y][x * 4 + 3];
      eq(im.pixels[(y * w + x) * 3 + k], Math.round((v * a + 255 * (255 - a)) / 255), `RGBA (${x},${y}) 分量 ${k}`);
    }
    // 调色板 4 位，第 1 色透明：透明处变白，其余照调色板
    const pal = Buffer.from([10, 20, 30, 200, 0, 0, 0, 0, 255, 90, 90, 90]);
    const idx = Array.from({ length: h }, (_, y) => Array.from({ length: w }, (_, x) => (x + y) % 4));
    const packed = idx.map((r) => { const b = Buffer.alloc(Math.ceil(w / 2)); r.forEach((v, x) => (b[x >> 1] |= v << (x & 1 ? 0 : 4))); return b; });
    im = pdfImage(imageToPdf(pngOf(w, h, 3, 4, packed, [["PLTE", pal], ["tRNS", Buffer.from([255, 0])]])).pdf);
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
      const i = idx[y][x], want = i === 1 ? [255, 255, 255] : [...pal.subarray(i * 3, i * 3 + 3)];
      eq([...im.pixels.subarray((y * w + x) * 3, (y * w + x) * 3 + 3)].join(), want.join(), `调色板 (${x},${y})`);
    }
    // 1 位黑白、不透明：扫描行原样，仍是 1 位
    const bits = Array.from({ length: h }, (_, y) => Buffer.from([(0xa5 * (y + 1)) & 0xfe]));
    im = pdfImage(imageToPdf(pngOf(w, h, 0, 1, bits)).pdf);
    assert(/DeviceGray \/BitsPerComponent 1/.test(im.dict), im.dict);
    assert(im.pixels.equals(Buffer.concat(bits)), "1 位扫描行原样");
  });

  await test("图片转 PDF：Adam7 隔行与不隔行解出相同的像素（16 位 RGBA、2 位灰度）", async () => {
    for (const kind of ["rgba", "gray2"]) {
      const a = pdfImage(imageToPdf(await fixture(`interlaced-${kind}.png`)).pdf), b = pdfImage(imageToPdf(await fixture(`plain-${kind}.png`)).pdf);
      eq(a.dict, b.dict, `${kind} 图像字典`);
      assert(a.pixels.equals(b.pixels), `${kind} 像素不一致`);
    }
  });

  await test("PNG 扫描页 → Word：页面按 pHYs 的 150 dpi，与 scan-turned.pdf 第 1 页的结果逐字节相同；EXIF 方向 6 的 JPEG 转正后同样分 15 块", async () => {
    const ref = await pdfToDocx(await fixture("scan-turned.pdf"), { engine: "builtin", mode: "flow", pages: "1", scanBlocks: true });
    const png = imageToPdf(await fixture("scan-page.png"));
    assert(!png.fitted && pdfImage(png.pdf).mediaBox === "0 0 612 792", `页面：${pdfImage(png.pdf).mediaBox}`);
    const fromPng = await pdfToDocx(png.pdf, { engine: "builtin", mode: "flow", scanBlocks: true });
    eq(JSON.stringify(fromPng.report.scanPages), JSON.stringify({ text: [], picture: [], unread: [1], blocks: [1] }), "scanPages");
    assert(docXml(fromPng.data) === docXml(ref.data), "与 PDF 扫描页的 document.xml 不一致");
    const jpg = imageToPdf(await fixture("scan-page-exif.jpg"));
    eq(jpg.orientation, 6, "EXIF 方向");
    eq(`${jpg.width}×${jpg.height}`, "1275×1650", "转正后的尺寸");
    const fromJpg = await pdfToDocx(jpg.pdf, { engine: "builtin", mode: "flow", scanBlocks: true });
    eq((docXml(fromJpg.data).match(/name="pdf2word-block 1\.\d+"/g) ?? []).length, 15, "原位文本框个数");
  });
}

await test(".pptx 上传：每张幻灯片标题 → 标题 1 并分页，项目符号与级别、加粗 / 颜色、表格、图片、备注、隐藏幻灯片都转换", async () => {
  const pptx = await fixture("slides.pptx");
  const s = await Session.create(pptx, "汇报.pptx", uploadDefaults);
  eq(s.meta.format, "docx", "格式");
  eq(s.meta.filename, "汇报.docx", "文件名");
  assert((await s.uploaded()).data.equals(pptx), "原件原样保存");
  const data = s.current();
  const pkg = new ZipPackage(data);
  for (const n of pkg.names().filter((x) => /\.(xml|rels)$/.test(x))) {
    const bad = wellFormed(pkg.readText(n));
    assert(!bad, `${n} 不是良构的 XML：${bad}`);
  }
  const ps = paraTexts(data);
  const show = JSON.stringify(ps.map((p) => `${p.style}${p.ilvl ?? ""}:${p.text}`));
  eq(ps.filter((p) => p.style === "Heading1").map((p) => p.text).join("|"), "季度研究汇报|主要进展|实验结果|备用材料（隐藏的幻灯片）", "标题");
  eq(count(docXml(data), "<w:pageBreakBefore/>"), 3, "第 2 张起分页");
  const at = (t: string) => ps.find((p) => p.text === t);
  eq(at("完成数据采集")?.ilvl, "0", `一级项目符号：${show}`);
  eq(at("共 1200 份样本")?.ilvl, "1", `二级项目符号：${show}`);
  eq(at("课题组 · 2026 年第四季度")?.ilvl, undefined, `副标题不是列表：${show}`);
  assert(/<w:b\/><w:bCs\/><w:color w:val="C00000"\/>[\s\S]{0,80}92%/.test(docXml(data)), "加粗红色的 92%");
  assert(at("备注：这里强调样本量足够。"), `演讲者备注：${show}`);
  assert(at("注：精度为五次实验的平均值。"), `文本框：${show}`);
  eq(count(docXml(data), "<w:tbl>"), 1, "表格");
  for (const t of ["方法", "精度", "基线", "85%", "本文"]) assert(at(t), `表格单元格 ${t}`);
  eq(ps.filter((p) => p.image).length, 1, "图片");
  eq(s.meta.origin?.coverage, 1, "文字完整");
  assert(pkg.readText("word/numbering.xml").includes('w:numFmt w:val="bullet"'), "项目符号是 Word 编号");
  // 转换结果可以直接编辑
  assert(s.doc.summary().headings.length === 4, "可按 Word 文档读取");
});

await test(".ppt（PowerPoint 97-2003）内置引擎：按幻灯片顺序取出标题、正文、表格文字、文本框和备注，标出隐藏的幻灯片", async () => {
  const { pptToDocxBuiltin } = await import("../src/services/uploadConvert/ppt.js");
  const r = pptToDocxBuiltin(await fixture("slides.ppt"), "slides.ppt");
  eq(r.engine, "builtin", "引擎");
  const ps = paraTexts(r.data);
  const show = JSON.stringify(ps.map((p) => `${p.style}:${p.text}`));
  eq(ps.filter((p) => p.style === "Heading1").map((p) => p.text).join("|"), "季度研究汇报|主要进展|实验结果|备用材料（隐藏的幻灯片）", `标题：${show}`);
  const texts = ps.map((p) => p.text);
  const order = ["课题组 · 2026 年第四季度", "完成数据采集", "共 1200 份样本", "模型精度提升到 92%", "备注：这里强调样本量足够。", "方法", "92%", "注：精度为五次实验的平均值。", "不在会上展示"].map((t) => texts.indexOf(t));
  assert(order.every((i, k) => i >= 0 && (k === 0 || i > order[k - 1])), `文字齐全、顺序正确：${show}`);
  assert(!texts.some((t) => /Click to edit|\*$/.test(t)), `不带母版占位文字：${show}`);
  eq(r.coverage, 1, "文字完整");
});

await test(".ppt 上传（自动选择引擎）：会话为 Word，原件可下载", async () => {
  const ppt = await fixture("slides.ppt");
  const s = await Session.create(ppt, "旧汇报.ppt", uploadDefaults);
  eq(s.meta.format, "docx", "格式");
  eq(s.meta.sourceExt, "ppt", "原件扩展名");
  assert((await s.uploaded()).data.equals(ppt), "原件原样保存");
  assert(docText(s.current()).includes("模型精度提升到 92%"), "正文");
  assert(s.meta.versions[0].label.includes("PowerPoint 97-2003"), `版本说明：${s.meta.versions[0].label}`);
});

await test(".txt / .md / .html 上传：直接打开编辑（不转换）", async () => {
  for (const [name, fmt] of [["说明.txt", "markdown"], ["说明.md", "markdown"], ["说明.html", "html"]] as const) {
    const body = fmt === "html" ? "<html><body><p>第一段文字。</p></body></html>" : "第一段文字。\n\n第二段文字。\n";
    const s = await Session.create(Buffer.from(body), name, uploadDefaults);
    eq(s.meta.format, fmt, name);
    eq(s.meta.sourceExt, undefined, `${name} 不转换`);
    assert(s.current().equals(Buffer.from(body)), `${name} 原样保存`);
  }
});

const failed = results.filter((r) => !r.ok);
console.log(`\n${results.length - failed.length}/${results.length} 通过`);
if (failed.length) {
  for (const f of failed) console.log(`\n\x1b[31m${f.name}\x1b[0m\n${f.err}`);
  process.exit(1);
}
