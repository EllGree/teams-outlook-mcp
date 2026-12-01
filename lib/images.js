// Inline images for a message being sent. Teams shows an image inside a message only when it travels
// as a hosted content of that same message: the body points at "../hostedContents/<id>/$value" and the
// bytes go along in `hostedContents`, keyed by a temporary id. A link to a file elsewhere renders as a
// link, not as a picture.
import { readFileSync, statSync } from "node:fs";
import { extname, basename } from "node:path";

const TYPES = { ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".gif": "image/gif", ".webp": "image/webp" };

// Graph refuses a message much above 4 MB, and base64 grows the bytes by a third.
export const MAX_IMAGE_BYTES = 3 * 1024 * 1024;

export function imageType(path) {
  const type = TYPES[extname(String(path)).toLowerCase()];
  if (!type) throw new Error(`Not an image Teams can show inline: ${path} (png, jpg, gif or webp)`);
  return type;
}

const escapeAttr = (s) => String(s).replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

/**
 * Pure part: given images already read ({ name, type, bytes }), the HTML to append and the
 * hostedContents array. Each image gets its own paragraph, in the order given.
 */
export function inlineImages(images) {
  const total = images.reduce((n, i) => n + i.bytes.length, 0);
  if (total > MAX_IMAGE_BYTES) {
    throw new Error(`Images total ${(total / 1048576).toFixed(1)} MB; a Teams message carries at most ${MAX_IMAGE_BYTES / 1048576} MB`);
  }
  const html = images.map((img, i) => `<p><img src="../hostedContents/${i + 1}/$value" alt="${escapeAttr(img.name)}"></p>`).join("");
  const hostedContents = images.map((img, i) => ({
    "@microsoft.graph.temporaryId": String(i + 1),
    contentBytes: Buffer.from(img.bytes).toString("base64"),
    contentType: img.type,
  }));
  return { html, hostedContents };
}

/** Reads local image files for inlineImages. A missing or non-image file stops the send. */
export function readImages(paths) {
  return (paths || []).map((p) => {
    const type = imageType(p);
    if (!statSync(p).isFile()) throw new Error(`Not a file: ${p}`);
    return { name: basename(p), type, bytes: readFileSync(p) };
  });
}
