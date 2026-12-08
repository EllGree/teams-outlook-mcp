import { test } from "node:test";
import assert from "node:assert/strict";
import { attachmentType, fileAttachments, MAX_ATTACHMENT_BYTES } from "./attachments.js";

test("fileAttachments builds Graph fileAttachments in order", () => {
  const out = fileAttachments([
    { name: "a.jpg", type: "image/jpeg", bytes: Buffer.from("ab") },
    { name: "b.pdf", type: "application/pdf", bytes: Buffer.from("cd") },
  ]);
  assert.deepEqual(out, [
    { "@odata.type": "#microsoft.graph.fileAttachment", name: "a.jpg", contentType: "image/jpeg", contentBytes: "YWI=" },
    { "@odata.type": "#microsoft.graph.fileAttachment", name: "b.pdf", contentType: "application/pdf", contentBytes: "Y2Q=" },
  ]);
});

test("fileAttachments refuses more than the limit in total", () => {
  const half = Buffer.alloc(MAX_ATTACHMENT_BYTES / 2 + 1);
  assert.throws(() => fileAttachments([{ name: "x", type: "a/b", bytes: half }, { name: "y", type: "a/b", bytes: half }]), /at most 3 MB/);
});

test("attachmentType falls back to octet-stream", () => {
  assert.equal(attachmentType("C:/x/Photo.JPG"), "image/jpeg");
  assert.equal(attachmentType("x.unknown"), "application/octet-stream");
});
