import { test } from "node:test";
import assert from "node:assert/strict";
import { inlineImages, imageType, MAX_IMAGE_BYTES } from "./images.js";

test("inlineImages numbers each image and points the body at its hosted content", () => {
  const { html, hostedContents } = inlineImages([
    { name: "a.png", type: "image/png", bytes: Buffer.from("AAA") },
    { name: 'b "x".jpg', type: "image/jpeg", bytes: Buffer.from("BB") },
  ]);
  assert.equal(html, '<p><img src="../hostedContents/1/$value" alt="a.png"></p><p><img src="../hostedContents/2/$value" alt="b &quot;x&quot;.jpg"></p>');
  assert.deepEqual(hostedContents.map((h) => [h["@microsoft.graph.temporaryId"], h.contentType, h.contentBytes]), [
    ["1", "image/png", Buffer.from("AAA").toString("base64")],
    ["2", "image/jpeg", Buffer.from("BB").toString("base64")],
  ]);
});

test("inlineImages with no images adds nothing", () => {
  assert.deepEqual(inlineImages([]), { html: "", hostedContents: [] });
});

test("inlineImages refuses more than a message can carry", () => {
  assert.throws(() => inlineImages([{ name: "big.png", type: "image/png", bytes: Buffer.alloc(MAX_IMAGE_BYTES + 1) }]), /at most/);
});

test("imageType knows the inline formats and refuses the rest", () => {
  assert.equal(imageType("C:/x/Shot 1.PNG"), "image/png");
  assert.equal(imageType("a.jpeg"), "image/jpeg");
  assert.throws(() => imageType("notes.pdf"), /png, jpg, gif or webp/);
});
