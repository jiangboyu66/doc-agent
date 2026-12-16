/**
 * 图片（.png / .jpg / .jpeg）→ .docx：图片原样嵌进一页 Word（不重新压缩），按原始尺寸、超出版心时等比缩小；
 * 横向图片用横向页面。之后可以在图片前后补充文字、图注，或导出为 PDF / HTML。
 */

import { imageInfo } from "../../documents/docx/build.js";
import { DocError } from "../../documents/types.js";
import { A4_LANDSCAPE, A4_PORTRAIT, buildDocx } from "./docxWriter.js";
import type { UploadConversion } from "./index.js";

export function imageToDocx(buf: Buffer, filename: string): UploadConversion {
  const info = imageInfo(buf);
  const ext = filename.slice(filename.lastIndexOf(".") + 1).toLowerCase();
  if (!info || (info.ext !== "png" && info.ext !== "jpeg")) {
    throw new DocError(`无法读取这张图片：文件内容不是 PNG / JPEG（扩展名是 .${ext}，文件可能已损坏或是其他格式）。`, "unsupported");
  }
  if (!info.width || !info.height) throw new DocError("无法读取图片尺寸，文件可能已损坏。", "unsupported");
  const landscape = info.width > info.height * 1.15;
  const built = buildDocx(
    [
      { kind: "image", data: buf, info, descr: filename },
      { kind: "para", runs: [] },
    ],
    { page: landscape ? A4_LANDSCAPE : A4_PORTRAIT, title: filename.replace(/\.[^.]+$/, "") },
  );
  const notes: string[] = [];
  if (info.ext !== (ext === "jpg" ? "jpeg" : ext)) notes.push(`文件实际是 ${info.ext.toUpperCase()} 图片（扩展名是 .${ext}），已按实际格式嵌入。`);
  return {
    data: built.data,
    engine: "builtin",
    coverage: 1,
    report:
      `图片（${info.ext.toUpperCase()}，${info.width}×${info.height} 像素）已原样嵌入 Word 文档（${landscape ? "横向" : "纵向"} A4 页面，超出版心时等比缩小）。` +
      `图片里的文字不会被识别为可编辑文字，可以在图片前后补充说明、图注。` +
      (notes.length ? `\n${notes.join("\n")}` : ""),
  };
}
