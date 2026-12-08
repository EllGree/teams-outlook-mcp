// File attachments for mail_send. Graph takes small attachments inline in the sendMail request as
// base64 fileAttachments; a request much above 4 MB is refused, and base64 grows the bytes by a third,
// so the files of one message may total at most 3 MB. Bigger files would need an upload session.
import { readFileSync, statSync } from "node:fs";
import { basename, extname } from "node:path";

export const MAX_ATTACHMENT_BYTES = 3 * 1024 * 1024;

const TYPES = {
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".webp": "image/webp",
  ".pdf": "application/pdf",
  ".txt": "text/plain",
  ".md": "text/markdown",
  ".csv": "text/csv",
  ".json": "application/json",
  ".html": "text/html",
  ".zip": "application/zip",
  ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
};

export function attachmentType(path) {
  return TYPES[extname(String(path)).toLowerCase()] || "application/octet-stream";
}

/** Pure part: files already read ({ name, type, bytes }) → Graph fileAttachment objects. */
export function fileAttachments(files) {
  const total = files.reduce((n, f) => n + f.bytes.length, 0);
  if (total > MAX_ATTACHMENT_BYTES) {
    throw new Error(
      `Attachments total ${(total / 1048576).toFixed(1)} MB; one message carries at most ${MAX_ATTACHMENT_BYTES / 1048576} MB`,
    );
  }
  return files.map((f) => ({
    "@odata.type": "#microsoft.graph.fileAttachment",
    name: f.name,
    contentType: f.type,
    contentBytes: Buffer.from(f.bytes).toString("base64"),
  }));
}

/** Reads local files for fileAttachments. A missing path or a directory stops the send. */
export function readAttachments(paths) {
  return (paths || []).map((p) => {
    if (!statSync(p).isFile()) throw new Error(`Not a file: ${p}`);
    return { name: basename(p), type: attachmentType(p), bytes: readFileSync(p) };
  });
}
