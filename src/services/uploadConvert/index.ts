/**
 * 上传时先转换为 Word（.docx）再编辑的文件类型：图片（.png / .jpg / .jpeg）、演示文稿（.pptx / .ppt）。
 * 与旧版 .doc 一样，上传的原件原样保存在会话里（"下载原始文件"得到的就是它），转换结果作为版本 0 和保真基准。
 */

export interface UploadConversion {
  data: Buffer;
  engine: string;
  report: string;
  coverage: number;
}

export type UploadKind = "image" | "pptx" | "ppt";

export function uploadKind(filename: string): UploadKind | null {
  const m = /\.([a-z0-9]+)$/i.exec(filename);
  const ext = m?.[1].toLowerCase();
  if (ext === "png" || ext === "jpg" || ext === "jpeg") return "image";
  if (ext === "pptx" || ext === "pptm" || ext === "ppsx") return "pptx";
  if (ext === "ppt" || ext === "pps") return "ppt";
  return null;
}

/** 版本 0 的说明 */
export const UPLOAD_LABEL: Record<UploadKind, string> = {
  image: "由图片转换",
  pptx: "由 PowerPoint 演示文稿转换",
  ppt: "由 PowerPoint 97-2003 演示文稿转换",
};

export async function convertUpload(buf: Buffer, filename: string): Promise<UploadConversion & { filename: string; kind: UploadKind }> {
  const kind = uploadKind(filename);
  if (!kind) throw new Error(`不需要转换的文件类型：${filename}`);
  const docxName = filename.replace(/\.[^.]+$/, "") + ".docx";
  let r: UploadConversion;
  if (kind === "image") r = (await import("./image.js")).imageToDocx(buf, filename);
  else if (kind === "pptx") r = (await import("./pptx.js")).pptxToDocx(buf, filename);
  else r = await (await import("./ppt.js")).pptToDocx(buf, filename);
  return { ...r, filename: docxName, kind };
}
