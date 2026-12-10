import { test } from "node:test";
import assert from "node:assert/strict";
import { textToHtml } from "./html.js";

const GAP = "<p>&nbsp;</p>";

test("**bold** becomes <strong>", () => {
  assert.equal(textToHtml("a **b** c"), "<p>a <strong>b</strong> c</p>");
});

test("a URL inside backticks stays code and keeps the backtick pairs intact", () => {
  const html = textToHtml("redirect `http://localhost:*`. Same as `octopus-news` on kc.api, checks `https://x.eu` at start");
  assert.equal(
    html,
    "<p>redirect <code>http://localhost:*</code>. Same as <code>octopus-news</code> on kc.api, checks <code>https://x.eu</code> at start</p>",
  );
  assert.ok(!html.includes("`"));
});

test("bare URLs are still linked, trailing punctuation outside", () => {
  assert.equal(
    textToHtml("see https://a.eu/x."),
    '<p>see <a href="https://a.eu/x">https://a.eu/x</a>.</p>',
  );
});

test("code spans are escaped and not bolded", () => {
  assert.equal(textToHtml("`<b>**x**</b>`"), "<p><code>&lt;b&gt;**x**&lt;/b&gt;</code></p>");
});

test("paragraphs are separated by a visible empty line; single newlines are <br/>", () => {
  assert.equal(textToHtml("one\ntwo\n\nthree"), `<p>one<br/>two</p>${GAP}<p>three</p>`);
});

test("fenced code blocks sit between paragraphs with the same gap", () => {
  assert.equal(
    textToHtml("before\n```\na b\n```\nafter"),
    `<p>before</p>${GAP}<codeblock><code>a&nbsp;b</code></codeblock>${GAP}<p>after</p>`,
  );
});
