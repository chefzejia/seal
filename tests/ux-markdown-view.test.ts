import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import path from "node:path";
import {
  isSafeExternalHref,
  parseMarkdownBlocks,
  type MarkdownInline,
} from "../src/workbench/markdown-view.js";
import { zh, en } from "../src/shells/dsh/client-locale.js";
import { readDshClientSources } from "./helpers/client-sources.js";

function flattenText(inlines: readonly MarkdownInline[]): string {
  return inlines
    .map((node) => {
      switch (node.kind) {
        case "text":
        case "codespan":
          return node.text;
        case "br":
          return "\n";
        case "strong":
        case "em":
        case "del":
        case "link":
          return flattenText(node.children);
      }
    })
    .join("");
}

test("parseMarkdownBlocks parses headings, tight lists, inline formatting, tables, blockquotes, code, and hr", () => {
  const sample = [
    "# 示范企业档案",
    "",
    "## 基本信息（依据换发营业执照）",
    "",
    "- **名称**：示范科技有限公司",
    "- 注册资本：`人民币 2000 万元`",
    "- 官网：[公司主页](https://example.com/about) · 补充 *斜体* ~~旧称~~",
    "",
    "| 项目 | 参数 | 对齐 |",
    "| :--- | :---: | ---: |",
    "| 年限 | **10年** | 100% |",
    "",
    "> 仅作**公开**资质展示。",
    "",
    "```json",
    '{"ok": true}',
    "```",
    "",
    "---",
  ].join("\n");

  const blocks = parseMarkdownBlocks(sample);
  assert.equal(blocks[0].kind, "heading");
  if (blocks[0].kind === "heading") {
    assert.equal(blocks[0].depth, 1);
    assert.equal(flattenText(blocks[0].children), "示范企业档案");
  }

  assert.equal(blocks[1].kind, "heading");
  if (blocks[1].kind === "heading") {
    assert.equal(blocks[1].depth, 2);
  }

  assert.equal(blocks[2].kind, "list");
  if (blocks[2].kind === "list") {
    assert.equal(blocks[2].ordered, false);
    assert.equal(blocks[2].items.length, 3);
    const firstItemPara = blocks[2].items[0].children[0];
    assert.equal(firstItemPara.kind, "paragraph");
    if (firstItemPara.kind === "paragraph") {
      assert.equal(firstItemPara.children[0].kind, "strong");
      assert.equal(flattenText(firstItemPara.children), "名称：示范科技有限公司");
    }
    const thirdItemPara = blocks[2].items[2].children[0];
    assert.equal(thirdItemPara.kind, "paragraph");
    if (thirdItemPara.kind === "paragraph") {
      const linkNode = thirdItemPara.children.find((n) => n.kind === "link");
      assert.ok(linkNode && linkNode.kind === "link");
      assert.equal(linkNode.href, "https://example.com/about");
      assert.ok(thirdItemPara.children.some((n) => n.kind === "em"));
      assert.ok(thirdItemPara.children.some((n) => n.kind === "del"));
    }
  }

  assert.equal(blocks[3].kind, "table");
  if (blocks[3].kind === "table") {
    assert.deepEqual(blocks[3].align, ["left", "center", "right"]);
    assert.equal(blocks[3].headers.length, 3);
    assert.equal(blocks[3].rows.length, 1);
    assert.equal(blocks[3].rows[0][1][0].kind, "strong");
  }

  assert.equal(blocks[4].kind, "blockquote");
  assert.equal(blocks[5].kind, "code");
  if (blocks[5].kind === "code") {
    assert.equal(blocks[5].lang, "json");
    assert.equal(blocks[5].text, '{"ok": true}');
  }
  assert.equal(blocks[6].kind, "hr");
});

test("parseMarkdownBlocks strips unsafe HTML and non-HTTP(S) link protocols", () => {
  assert.equal(isSafeExternalHref("https://example.com/a?b=1"), true);
  assert.equal(isSafeExternalHref("http://example.com"), true);
  assert.equal(isSafeExternalHref("javascript:alert(1)"), false);
  assert.equal(isSafeExternalHref("data:text/html,<script>alert(1)</script>"), false);
  assert.equal(isSafeExternalHref("file:///etc/passwd"), false);
  assert.equal(isSafeExternalHref("/relative/path"), false);
  assert.equal(isSafeExternalHref(""), false);

  const unsafe = [
    '<script>alert(1)</script>',
    "",
    "正文含内联 <img src=x onerror=alert(1)> 与 [危险链接](javascript:alert(1)) 及 [数据链接](data:text/plain,hi) 和 ![证件示意图](https://example.com/cert.png)。",
  ].join("\n");

  const blocks = parseMarkdownBlocks(unsafe);
  const serialized = JSON.stringify(blocks);
  assert.ok(!serialized.includes('"kind":"link"'), "unsafe protocols must not emit link nodes");
  assert.equal(blocks[0].kind, "paragraph");
  if (blocks[0].kind === "paragraph") {
    assert.match(flattenText(blocks[0].children), /<script>alert\(1\)<\/script>/);
  }
  assert.equal(blocks[1].kind, "paragraph");
  if (blocks[1].kind === "paragraph") {
    const plain = flattenText(blocks[1].children);
    assert.match(plain, /危险链接/);
    assert.match(plain, /\[图片：证件示意图\]/);
  }

  // Deep nesting beyond MAX_DEPTH gracefully degrades without throwing
  const deepQuote = `${"> ".repeat(20)}最内层内容`;
  const deepBlocks = parseMarkdownBlocks(deepQuote);
  assert.ok(deepBlocks.length > 0);
  assert.deepEqual(parseMarkdownBlocks("   \n\t "), []);
});

test("client UI avoids dangerouslySetInnerHTML and defines drawer/markdown locale strings", async () => {
  const clientSource = await readDshClientSources();
  assert.ok(
    !clientSource.includes("dangerouslySetInnerHTML"),
    "client.ts must render Markdown via pure React elements, never dangerouslySetInnerHTML",
  );

  for (const key of [
    "bodyViewReadable",
    "bodyViewSource",
    "drawerPrevItem",
    "drawerNextItem",
  ] as const) {
    assert.ok(typeof zh[key] === "string" && zh[key].trim().length > 0, `zh.${key}`);
    assert.ok(typeof en[key] === "string" && en[key].trim().length > 0, `en.${key}`);
  }
});
