import { test, type TestContext } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import path from "node:path";
import { randomUUID } from "node:crypto";
import { compareDocuments } from "../src/core/docx/package-compare.js";
import { auditImageLayout } from "../src/core/docx/layout.js";
import { markdownBlocks } from "../src/core/docx/markdown.js";
import { validatePackageStructure } from "../src/core/docx/package-structure.js";
import { readDocument } from "../src/core/docx/read-document.js";
import { sealCopyRanges, sealRanges } from "../src/core/docx/seal-ranges.js";
import { editTextDocumentWithMeta } from "../src/core/docx/text-document.js";
import {
  TYPOGRAPHY_FORMAT,
  buildParagraphPrXml,
  buildRunPrXml,
  mergeParagraphPrXml,
  parseTypographySpec,
  validateTypographySpec,
  type TypographySpec,
} from "../src/core/docx/typography.js";
import { sha256Hex, writeZip } from "../src/core/docx/zip.js";
import { KnowledgeBase } from "../src/core/kb/index.js";
import { readProjectSnapshot, readTypographyState, runProject } from "../src/shells/cli/project-v2.js";
import { WorkbenchHost, registerWorkbenchRoutes } from "../src/shells/dsh/workbench-host.js";
import { NodeHostPort } from "../src/shells/node-host.js";
import { buildTypographySummary, formatPtSize } from "../src/workbench/typography.js";

const enc = new TextEncoder();
const dec = new TextDecoder("utf-8", { fatal: true });

async function setupSandbox(t: TestContext, prefix: string) {
  await fs.mkdir(".tmp", { recursive: true });
  const sandbox = await fs.mkdtemp(path.resolve(".tmp", `${prefix}-${randomUUID()}-`));
  const prev = process.env.SEAL_HOME;
  process.env.SEAL_HOME = path.join(sandbox, "seal-home");
  t.after(async () => {
    if (prev === undefined) delete process.env.SEAL_HOME;
    else process.env.SEAL_HOME = prev;
    await fs.rm(sandbox, { recursive: true, force: true });
  });
  return { sandbox, home: process.env.SEAL_HOME, host: new NodeHostPort() };
}

async function buildDocx(options: {
  bodyXml: string;
  stylesXml?: string;
}): Promise<Uint8Array> {
  const parts = new Map<string, Uint8Array>([
    [
      "[Content_Types].xml",
      enc.encode(
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
          '<Default Extension="xml" ContentType="application/xml"/>' +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-package.wordprocessingml.document.main+xml"/>' +
          (options.stylesXml
            ? '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-package.wordprocessingml.styles+xml"/>'
            : "") +
          "</Types>",
      ),
    ],
    [
      "_rels/.rels",
      enc.encode(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
          "</Relationships>",
      ),
    ],
    [
      "word/document.xml",
      enc.encode(
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
          `<w:body>${options.bodyXml}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/></w:sectPr></w:body>` +
          "</w:document>",
      ),
    ],
  ]);
  if (options.stylesXml) {
    parts.set(
      "word/_rels/document.xml.rels",
      enc.encode(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
          "</Relationships>",
      ),
    );
    parts.set("word/styles.xml", enc.encode(options.stylesXml));
  }
  return writeZip(parts);
}

function registerTestRoutes(service: WorkbenchHost) {
  const routes: Array<{
    path: string;
    methods: string[];
    fetch(request: Request): Promise<Response>;
  }> = [];
  registerWorkbenchRoutes(
    {
      fetch: {
        register(route) {
          routes.push(route);
          return async () => {};
        },
      },
    },
    service,
  );
  const actionRoute = routes.find((r) => r.path === "/api/seal/action")!;
  return async (payload: Record<string, unknown>) => {
    const req = new Request("http://127.0.0.1/api/seal/action", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const res = await actionRoute.fetch(req);
    return { status: res.status, data: (await res.json()) as Record<string, unknown> };
  };
}

function assertXmlChildOrder(xml: string, expectedTags: readonly string[]): void {
  let prev = -1;
  for (const tag of expectedTags) {
    const pos = xml.indexOf(`<${tag}`);
    assert.ok(pos > prev, `Expected <${tag}> after index ${prev} in XML: ${xml}`);
    prev = pos;
  }
}

test("slice4: schema validation, canonical digest, and fail-closed symlink/corrupt guards", async (t) => {
  const rawA = {
    sourceNote: "  招标文件第四章格式要求  ",
    image: { defaultAlignment: "center" },
    table: {
      cellPaddingHorizontalPt: 8,
      cellPaddingVerticalPt: 3,
      borderSizeEighthPt: 6,
      borderColor: "#4472c4",
      header: { fillColor: "#d9e1f2", alignment: "center", bold: true },
      body: { eastAsiaFont: "宋体", fontSizePt: 10.5, lineRule: "auto", lineSpacing: 1.15 },
    },
    list: { firstLineIndentChars: 0, lineSpacing: 1.5 },
    headings: {
      "2": { eastAsiaFont: "黑体", fontSizePt: 14, bold: true },
      "1": { eastAsiaFont: "黑体", fontSizePt: 16, alignment: "center", spaceBeforePt: 12, spaceAfterPt: 6 },
    },
    body: {
      eastAsiaFont: "宋体",
      asciiFont: "Times New Roman",
      fontSizePt: 12,
      color: "#1f4e79",
      alignment: "both",
      lineRule: "auto",
      lineSpacing: 1.5,
      firstLineIndentChars: 2,
    },
  };
  const validated = validateTypographySpec(rawA);
  assert.equal(validated.format, TYPOGRAPHY_FORMAT);
  assert.equal(validated.sourceNote, "招标文件第四章格式要求");
  assert.equal(validated.body?.color, "1F4E79");
  assert.equal(validated.table?.header?.fillColor, "D9E1F2");
  assert.equal(validated.table?.borderColor, "4472C4");

  const reordered = {
    format: TYPOGRAPHY_FORMAT,
    body: {
      firstLineIndentChars: 2,
      lineSpacing: 1.5,
      lineRule: "auto",
      alignment: "both",
      color: "1F4E79",
      fontSizePt: 12,
      asciiFont: "Times New Roman",
      eastAsiaFont: "宋体",
    },
    headings: { "1": rawA.headings["1"], "2": rawA.headings["2"] },
    list: rawA.list,
    table: {
      body: rawA.table.body,
      header: rawA.table.header,
      borderColor: "4472C4",
      borderSizeEighthPt: 6,
      cellPaddingVerticalPt: 3,
      cellPaddingHorizontalPt: 8,
    },
    image: rawA.image,
    sourceNote: "招标文件第四章格式要求",
  };
  const stateA = parseTypographySpec(JSON.stringify(rawA));
  const stateB = parseTypographySpec(JSON.stringify(reordered));
  assert.equal(stateA.kind, "value");
  assert.equal(stateB.kind, "value");
  assert.equal(stateA.digest, stateB.digest);

  // Strict whitelist & domain bounds rejections
  assert.throws(() => validateTypographySpec(null), /必须是对象/);
  assert.throws(() => validateTypographySpec([]), /必须是对象/);
  assert.throws(() => validateTypographySpec({}), /至少需要配置/);
  assert.throws(() => validateTypographySpec({ format: "seal-typography-2", body: { fontSizePt: 12 } }), /format/);
  assert.throws(() => validateTypographySpec({ body: { fontSizePt: 12 }, unknownTop: 1 }), /不支持的字段/);
  assert.throws(() => validateTypographySpec({ body: { unknownField: 1 } }), /不支持的字段/);
  assert.throws(() => validateTypographySpec({ body: {} }), /至少需要配置/);
  assert.throws(() => validateTypographySpec({ headings: {} }), /至少需要配置/);
  assert.throws(() => validateTypographySpec({ headings: { "7": { fontSizePt: 12 } } }), /不支持的字段/);
  assert.throws(() => validateTypographySpec({ body: { fontSizePt: 4.5 } }), /5\.\.72/);
  assert.throws(() => validateTypographySpec({ body: { fontSizePt: 73 } }), /5\.\.72/);
  assert.throws(() => validateTypographySpec({ body: { fontSizePt: Number.NaN } }), /有限数字/);
  assert.throws(() => validateTypographySpec({ body: { lineRule: "exact" } }), /必须同时提供 lineSpacing/);
  assert.throws(() => validateTypographySpec({ body: { lineSpacing: 0.7 } }), /0\.8\.\.4/);
  assert.throws(() => validateTypographySpec({ body: { lineRule: "exact", lineSpacing: 5 } }), /6\.\.120/);
  assert.throws(() => validateTypographySpec({ body: { firstLineIndentChars: 8.5 } }), /0\.\.8/);
  assert.throws(() => validateTypographySpec({ body: { spaceBeforePt: -1 } }), /0\.\.120/);
  assert.throws(() => validateTypographySpec({ body: { color: "red" } }), /6 位十六进制/);
  assert.throws(() => validateTypographySpec({ table: { borderSizeEighthPt: 1 } }), /2\.\.24/);
  assert.throws(() => validateTypographySpec({ table: { borderSizeEighthPt: 4.5 } }), /整数/);
  assert.throws(() => validateTypographySpec({ table: { cellPaddingVerticalPt: 25 } }), /0\.\.24/);
  assert.throws(() => validateTypographySpec({ table: { cellPaddingHorizontalPt: 37 } }), /0\.\.36/);
  assert.throws(() => validateTypographySpec({ body: { eastAsiaFont: "宋体\u0007" } }), /控制字符/);
  assert.throws(() => validateTypographySpec({ sourceNote: "坏字符\u0000", body: { fontSizePt: 12 } }), /XML/);
  assert.throws(() => validateTypographySpec({ image: { defaultAlignment: "justify" } }), /left、center 或 right/);

  // Fail-closed runtime guards on corrupt JSON and symlinked typography.json
  const { sandbox, home, host } = await setupSandbox(t, "slice4-guards");
  const tenderBytes = await buildDocx({
    bodyXml: "<w:p><w:r><w:t>投标人：______</w:t></w:r></w:p>",
  });
  const tenderPath = path.join(sandbox, "tender.docx");
  await fs.writeFile(tenderPath, tenderBytes);

  const projRoot = path.join(home, "projects", "p-guard");
  await runProject(host, [
    "init",
    "--root", projRoot,
    "--name", "排版防篡改项目",
    "--deadline", "2028-10-01",
    "--workflow-mode", "direct",
    "--tender", tenderPath,
  ]);
  await runProject(host, [
    "extract",
    "--project", projRoot,
    "--tender", "tender/1.docx",
    "--draft", "main",
    "--ranges", JSON.stringify([{ from: "p:0", to: "p:0" }]),
  ]);

  const draftBefore = await fs.readFile(path.join(projRoot, "draft/main.docx"));
  const typoPath = path.join(projRoot, "typography.json");

  await fs.writeFile(typoPath, "{ not-valid-json", "utf8");
  const corruptState = await readTypographyState(projRoot);
  assert.equal(corruptState.kind, "error");
  const cliErr = (await runProject(host, ["typography", "--project", projRoot, "--action", "get"])) as { kind: string };
  assert.equal(cliErr.kind, "error");

  await assert.rejects(
    () =>
      runProject(host, [
        "edit",
        "--project", projRoot,
        "--draft", "main",
        "--ops", JSON.stringify([{ op: "replace", at: "p:0", blank: 0, value: "测试公司" }]),
      ]),
    /typography\.json 损坏/,
  );
  assert.deepEqual(await fs.readFile(path.join(projRoot, "draft/main.docx")), draftBefore);

  // Symlink outside project must fail closed on read, edit, save, and clear
  await fs.unlink(typoPath);
  const outsideFile = path.join(sandbox, "outside-typo.json");
  await fs.writeFile(outsideFile, JSON.stringify({ body: { fontSizePt: 12 } }), "utf8");
  await fs.symlink(outsideFile, typoPath);
  const symlinkState = await readTypographyState(projRoot);
  assert.equal(symlinkState.kind, "error");
  assert.match(symlinkState.reason, /普通文件/);

  await assert.rejects(
    () =>
      runProject(host, [
        "edit",
        "--project", projRoot,
        "--draft", "main",
        "--ops", JSON.stringify([{ op: "replace", at: "p:0", blank: 0, value: "测试公司" }]),
      ]),
    /不是项目内的普通文件/,
  );
  await assert.rejects(
    () =>
      runProject(host, [
        "typography",
        "--project", projRoot,
        "--action", "save",
        "--spec", JSON.stringify({ body: { fontSizePt: 12 } }),
      ]),
    /不是项目内的普通文件/,
  );
  await assert.rejects(
    () => runProject(host, ["typography", "--project", projRoot, "--action", "clear"]),
    /不是项目内的普通文件/,
  );
});

test("slice4: pure OOXML builders, legacy byte-identity, and markdownBlocks styling rules", () => {
  const sampleMd = [
    "# 一级标题",
    "",
    "正文含**加粗**与*斜体*以及[链接](https://example.com)。",
    "",
    "- 列表第一项",
    "1. 有序列表项",
    "",
    "| 项目 | 状态 | 备注 |",
    "| :--- | :---: | ---: |",
    "| 指标 | 合格 | 正常 |",
  ].join("\n");

  const headingStyles = new Map<number, string>([[1, "Heading1"]]);
  const legacyOmitted = markdownBlocks(sampleMd, { headingStyles, widthTwips: 8306 });
  const legacyUndefined = markdownBlocks(sampleMd, { headingStyles, widthTwips: 8306, typography: undefined });
  assert.equal(legacyOmitted.xml, legacyUndefined.xml);
  assert.deepEqual(legacyOmitted.missingHeadings, legacyUndefined.missingHeadings);

  // Strict ECMA-376 XSD child order and unit math
  const rPrFull = buildRunPrXml(
    { eastAsiaFont: "宋体", asciiFont: "Times New Roman", fontSizePt: 12, color: "1F4E79", italic: false },
    { bold: true },
  );
  assertXmlChildOrder(rPrFull, ["w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:color", "w:sz", "w:szCs"]);
  assert.match(rPrFull, /w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"/);
  assert.match(rPrFull, /<w:b\/><w:bCs\/><w:i w:val="0"\/><w:iCs w:val="0"\/>/);
  assert.match(rPrFull, /<w:sz w:val="24"\/><w:szCs w:val="24"\/>/);

  const pPrStyled = buildParagraphPrXml(
    {
      eastAsiaFont: "黑体",
      fontSizePt: 16,
      spaceBeforePt: 12,
      spaceAfterPt: 6,
      lineRule: "exact",
      lineSpacing: 24,
      firstLineIndentChars: 2,
      alignment: "center",
    },
    { pStyle: "Heading1", outlineLvl: 0, defaultKeepNext: true },
  );
  assertXmlChildOrder(pPrStyled, ["w:pStyle", "w:keepNext", "w:snapToGrid", "w:spacing", "w:ind", "w:jc", "w:rPr"]);
  assert.doesNotMatch(pPrStyled, /<w:outlineLvl/);
  assert.match(pPrStyled, /w:before="240" w:after="120" w:line="480" w:lineRule="exact"/);
  assert.match(pPrStyled, /w:firstLineChars="200" w:firstLine="640"/);

  const pPrUnstyled = buildParagraphPrXml(
    { keepNext: false, lineRule: "atLeast", lineSpacing: 20, firstLineIndentChars: 0 },
    { outlineLvl: 1, defaultKeepNext: true },
  );
  assertXmlChildOrder(pPrUnstyled, ["w:keepNext", "w:snapToGrid", "w:spacing", "w:ind", "w:outlineLvl"]);
  assert.match(pPrUnstyled, /<w:keepNext w:val="0"\/>/);
  assert.match(pPrUnstyled, /w:line="400" w:lineRule="atLeast"/);
  assert.match(pPrUnstyled, /<w:ind w:firstLineChars="0" w:firstLine="0"\/>/);

  // Markdown blocks with full typography + regression: list overriding lineSpacing without lineRule resets to auto
  const spec: TypographySpec = {
    format: TYPOGRAPHY_FORMAT,
    body: {
      eastAsiaFont: "宋体",
      asciiFont: "Times New Roman",
      fontSizePt: 12,
      color: "222222",
      alignment: "both",
      lineRule: "exact",
      lineSpacing: 24,
      firstLineIndentChars: 2,
    },
    headings: {
      "1": { eastAsiaFont: "黑体", fontSizePt: 16, alignment: "center", spaceBeforePt: 12, spaceAfterPt: 6 },
      "2": { eastAsiaFont: "黑体", fontSizePt: 14, bold: false },
    },
    list: { lineSpacing: 1.5, firstLineIndentChars: 0 },
    table: {
      body: { fontSizePt: 10.5, alignment: "center", lineRule: "auto", lineSpacing: 1.2 },
      header: { fillColor: "D9E1F2", alignment: "center" },
      borderColor: "4472C4",
      borderSizeEighthPt: 6,
      cellPaddingVerticalPt: 4,
      cellPaddingHorizontalPt: 8,
    },
  };

  const rendered = markdownBlocks(`${sampleMd}\n\n## 无样式二级标题`, { headingStyles, widthTwips: 8306, typography: spec });
  // H1 with style keeps pStyle, keepNext, omits outlineLvl, adds alignment & black font 16pt
  assert.match(rendered.xml, /<w:pStyle w:val="Heading1"\/><w:keepNext\/><w:spacing w:before="240" w:after="120"\/><w:jc w:val="center"\/>/);
  // H2 without style emits keepNext + outlineLvl="1", and bold:false produces explicit w:val="0"
  assert.match(rendered.xml, /<w:pPr><w:keepNext\/><w:outlineLvl w:val="1"\/><w:rPr><w:rFonts[^>]*w:eastAsia="黑体"[^>]*\/><w:b w:val="0"\/><w:bCs w:val="0"\/><w:sz w:val="28"\/><w:szCs w:val="28"\/><\/w:rPr><\/w:pPr>/);
  // Body inline bold & italic preserve eastAsiaFont & color & sz=24
  assert.match(rendered.xml, /<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"\/><w:b\/><w:bCs\/><w:color w:val="222222"\/><w:sz w:val="24"\/><w:szCs w:val="24"\/><\/w:rPr><w:t xml:space="preserve">加粗<\/w:t><\/w:r>/);
  assert.match(rendered.xml, /<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"\/><w:i\/><w:iCs\/><w:color w:val="222222"\/><w:sz w:val="24"\/><w:szCs w:val="24"\/><\/w:rPr><w:t xml:space="preserve">斜体<\/w:t><\/w:r>/);
  // List prefix run carries font + size, and list spacing resets to auto (360) instead of inheriting body exact
  assert.match(rendered.xml, /<w:snapToGrid w:val="0"\/><w:spacing w:line="360" w:lineRule="auto"\/><w:ind w:firstLineChars="0" w:firstLine="0"\/><w:jc w:val="both"\/>/);
  assert.match(rendered.xml, /<w:r><w:rPr><w:rFonts[^>]*w:eastAsia="宋体"[^>]*\/><w:color w:val="222222"\/><w:sz w:val="24"\/><w:szCs w:val="24"\/><\/w:rPr><w:t xml:space="preserve">• <\/w:t><\/w:r>/);
  // Table borders, shading, padding, body font fallback, 10.5pt (21 half-pt), and NO firstLineIndent inside table
  assert.match(rendered.xml, /<w:top w:val="single" w:sz="6" w:space="0" w:color="4472C4"\/>/);
  assert.match(rendered.xml, /<w:top w:w="80" w:type="dxa"\/><w:left w:w="160" w:type="dxa"\/><w:bottom w:w="80" w:type="dxa"\/><w:right w:w="160" w:type="dxa"\/>/);
  assert.match(rendered.xml, /<w:shd w:val="clear" w:color="auto" w:fill="D9E1F2"\/>/);
  const tblSlice = rendered.xml.slice(rendered.xml.indexOf("<w:tbl>"));
  assert.match(tblSlice, /w:eastAsia="宋体"/);
  assert.match(tblSlice, /<w:sz w:val="21"\/><w:szCs w:val="21"\/>/);
  assert.match(tblSlice, /<w:spacing w:line="288" w:lineRule="auto"\/>/);
  assert.doesNotMatch(tblSlice, /w:firstLine/);
});

test("slice4 regression P2: mergeParagraphPrXml and markdownBlocks overlay anchor styles instead of dropping them", async () => {
  const anchorPPr =
    '<w:pPr><w:pStyle w:val="CustomBody"/><w:spacing w:before="100" w:afterLines="50"/><w:ind w:left="420" w:hanging="210"/><w:jc w:val="left"/><w:rPr><w:u w:val="single"/><w:color w:val="0000FF"/></w:rPr></w:pPr>';

  const mergedPartial = mergeParagraphPrXml(anchorPPr, {
    fontSizePt: 12,
    spaceAfterPt: 6,
    firstLineIndentChars: 2,
  });
  assert.equal((mergedPartial.match(/<w:spacing\b/g) ?? []).length, 1);
  assert.equal((mergedPartial.match(/<w:ind\b/g) ?? []).length, 1);
  assert.equal((mergedPartial.match(/<w:jc\b/g) ?? []).length, 1);
  assert.equal((mergedPartial.match(/<w:rPr\b/g) ?? []).length, 1);
  assert.match(mergedPartial, /<w:pStyle w:val="CustomBody"\/>/);
  assert.match(mergedPartial, /<w:spacing[^>]*w:before="100"[^>]*w:after="120"/);
  assert.doesNotMatch(mergedPartial, /w:afterLines=/);
  assert.match(mergedPartial, /<w:ind[^>]*w:left="420"[^>]*w:firstLineChars="200"[^>]*w:firstLine="480"/);
  assert.doesNotMatch(mergedPartial, /w:hanging/);
  assert.match(mergedPartial, /<w:jc w:val="left"\/>/);
  assert.match(mergedPartial, /<w:u w:val="single"\/>/);
  assert.match(mergedPartial, /<w:color w:val="0000FF"\/>/);
  assert.match(mergedPartial, /<w:sz w:val="24"\/><w:szCs w:val="24"\/>/);
  assertXmlChildOrder(mergedPartial, ["w:pStyle", "w:spacing", "w:ind", "w:jc", "w:rPr"]);

  const mdRendered = markdownBlocks("普通正文段落。\n\n- 列表项一", {
    paragraphProperties: anchorPPr,
    typography: {
      format: TYPOGRAPHY_FORMAT,
      body: { fontSizePt: 12, spaceAfterPt: 6, firstLineIndentChars: 2, alignment: "both" },
      list: { firstLineIndentChars: 0 },
    },
  });
  assert.equal((mdRendered.xml.match(/<w:pStyle w:val="CustomBody"\/>/g) ?? []).length, 2);
  assert.equal((mdRendered.xml.match(/<w:jc w:val="both"\/>/g) ?? []).length, 2);
  assert.doesNotMatch(mdRendered.xml, /<w:jc w:val="left"\/>/);
  assert.match(mdRendered.xml, /<w:ind[^>]*w:left="420"[^>]*w:firstLineChars="0"[^>]*w:firstLine="0"/);

  // Full editTextDocumentWithMeta flow inserting Markdown after a custom-styled tender body paragraph
  const docWithCustomBody = await buildDocx({
    stylesXml:
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:style w:type="paragraph" w:styleId="CustomBody"><w:name w:val="CustomBody"/><w:pPr><w:spacing w:line="300" w:lineRule="auto"/></w:pPr></w:style>' +
      "</w:styles>",
    bodyXml:
      '<w:p><w:pPr><w:pStyle w:val="CustomBody"/><w:spacing w:before="100"/><w:ind w:left="420"/></w:pPr><w:r><w:t>定制正文样式锚点</w:t></w:r></w:p>',
  });
  const editedDoc = await editTextDocumentWithMeta(
    docWithCustomBody,
    [{ op: "insert", at: "p:0", position: "after", markdown: "叠加字号的新增正文。" }],
    {},
    undefined,
    { format: TYPOGRAPHY_FORMAT, body: { fontSizePt: 12 } },
  );
  const editedParts = await validatePackageStructure(editedDoc.bytes);
  const editedXml = dec.decode(editedParts.get("word/document.xml")!);
  const insertedStart = editedXml.indexOf("<w:p>", editedXml.indexOf("定制正文样式锚点"));
  const insertedEnd = editedXml.indexOf("</w:p>", insertedStart) + "</w:p>".length;
  const insertedPara = editedXml.slice(insertedStart, insertedEnd);
  assert.match(insertedPara, /<w:pStyle w:val="CustomBody"\/>/);
  assert.match(insertedPara, /<w:spacing w:before="100"\/>/);
  assert.match(insertedPara, /<w:ind w:left="420"\/>/);
  assert.match(insertedPara, /<w:sz w:val="24"\/><w:szCs w:val="24"\/>/);
});

test("slice4: end-to-end project flow leaves templates & verbatim DOCX copies untouched, zero C06/C10/C16/C17, and finalize preserves typography", async (t) => {
  const { sandbox, home, host } = await setupSandbox(t, "slice4-e2e");
  const service = new WorkbenchHost(host);
  const kb = new KnowledgeBase(host, path.join(home, "vaults"));
  const vault = await kb.createVault({ vaultId: "kb-typo", name: "排版闭环知识库" });

  await kb.save(vault.vaultId, { action: "update", kind: "subject", fields: { legalName: "示例科技有限公司" } });
  await kb.verify(vault.vaultId, "subject", "subject", ["legalName"]);

  const certPngPath = path.resolve("tests/fixtures/evidence-2x1.png");
  const createdCert = await kb.save(vault.vaultId, {
    action: "create",
    kind: "record",
    fields: { type: "营业执照", title: "企业营业执照", validUntil: "长期", holder: "示例科技有限公司" },
  });
  await kb.save(vault.vaultId, {
    action: "attach_file",
    kind: "record",
    id: createdCert.id,
    file: { fileName: "license.png", bytes: new Uint8Array(await fs.readFile(certPngPath)) },
  });
  const certRec = await kb.verify(vault.vaultId, "record", createdCert.id, ["type", "title", "validUntil", "holder", "files"]);

  const verbatimSourceDocx = await buildDocx({
    stylesXml:
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:style w:type="paragraph" w:styleId="VendorVerbatim"><w:name w:val="VendorVerbatim"/><w:rPr><w:rFonts w:eastAsia="仿宋"/><w:color w:val="7030A0"/><w:sz w:val="28"/></w:rPr></w:style>' +
      "</w:styles>",
    bodyXml:
      '<w:p><w:pPr><w:pStyle w:val="VendorVerbatim"/></w:pPr><w:r><w:t>原文照搬承诺条款，项目负责人：张三。</w:t></w:r></w:p>',
  });
  const verbatimSrcPath = path.join(sandbox, "verbatim-src.docx");
  await fs.writeFile(verbatimSrcPath, verbatimSourceDocx);
  const ingested = await kb.ingestMaterials(
    vault.vaultId,
    [{ kind: "docx", sourcePath: verbatimSrcPath, originalPath: verbatimSrcPath }],
    path.join(sandbox, "kb-stage"),
  );
  const cand = await kb.getCandidate(vault.vaultId, ingested.candidates[0]!.id);
  const matVerbatim = await kb.save(vault.vaultId, {
    action: "create",
    kind: "material",
    fields: {
      title: "固定专项承诺",
      files: cand.fields.files,
      sourceDocx: cand.fields.sourceDocx,
      sourceRange: cand.fields.sourceRange,
    },
    body: cand.body,
    dismissCandidateIds: [cand.id],
  });
  await kb.setPolicy(vault.vaultId, "material", matVerbatim.id, {
    inclusion: "always",
    reuseMode: "verbatim",
  });

  const tenderBytes = await buildDocx({
    bodyXml:
      '<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:color w:val="111111"/></w:rPr><w:t>投标人名称：__________</w:t></w:r></w:p>' +
      "<w:p><w:r><w:t>一、自拟技术方案</w:t></w:r></w:p>" +
      '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="5500"/></w:tblGrid>' +
      "<w:tr><w:tc><w:p><w:r><w:t>营业执照</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>________</w:t></w:r></w:p></w:tc></w:tr></w:tbl>" +
      "<w:p><w:r><w:t>二、专项承诺引用</w:t></w:r></w:p>",
  });
  const tenderPath = path.join(sandbox, "tender.docx");
  await fs.writeFile(tenderPath, tenderBytes);

  const projId = "proj-e2e";
  const projRoot = path.join(home, "projects", projId);
  await runProject(host, [
    "init",
    "--root", projRoot,
    "--name", "排版规范全链路",
    "--deadline", "2028-11-01",
    "--vault", vault.vaultId,
    "--workflow-mode", "direct",
    "--tender", tenderPath,
  ]);

  const typographyInput = {
    sourceNote: "第四章投标文件格式与自拟技术方案排版要求",
    body: {
      eastAsiaFont: "宋体",
      asciiFont: "Times New Roman",
      fontSizePt: 12,
      lineRule: "auto",
      lineSpacing: 1.5,
      firstLineIndentChars: 2,
      alignment: "both",
    },
    headings: {
      "1": { eastAsiaFont: "黑体", fontSizePt: 16, alignment: "center", spaceBeforePt: 12, spaceAfterPt: 6 },
    },
    list: { fontSizePt: 12, firstLineIndentChars: 0 },
    table: {
      body: { fontSizePt: 10.5 },
      header: { fillColor: "#d9e1f2" },
    },
    image: { defaultAlignment: "center" },
  };
  const savedTypo = (await runProject(host, [
    "typography",
    "--project", projRoot,
    "--action", "save",
    "--spec", JSON.stringify(typographyInput),
  ])) as { saved: boolean; format: string; digest: string; spec: TypographySpec };
  assert.equal(savedTypo.saved, true);
  assert.equal(savedTypo.format, TYPOGRAPHY_FORMAT);
  assert.equal(savedTypo.spec.table?.header?.fillColor, "D9E1F2");

  const gotTypo = (await runProject(host, [
    "typography",
    "--project", projRoot,
    "--action", "get",
  ])) as { kind: string; digest: string };
  assert.equal(gotTypo.kind, "value");
  assert.equal(gotTypo.digest, savedTypo.digest);

  await runProject(host, [
    "extract",
    "--project", projRoot,
    "--tender", "tender/1.docx",
    "--draft", "main",
    "--ranges", JSON.stringify([{ from: "p:0", to: "p:2" }]),
  ]);

  const certKbImageRef = `kb:${certRec.id}/${(certRec.fields.files as string[])[0]}`;
  const authoredMarkdown = [
    "# 一级自拟标题",
    "",
    "遵循要求采用标准段落排版。",
    "",
    `![企业证照](${certKbImageRef})`,
    "",
    "- 响应要点一",
    "",
    "| 指标 | 响应情况 |",
    "| :--- | :--- |",
    "| 供货周期 | 满足 |",
  ].join("\n");

  await runProject(host, [
    "edit",
    "--project", projRoot,
    "--draft", "main",
    "--ops",
    JSON.stringify([
      { op: "replace", at: "p:0", find: "__________", value: "{{subject.legalName}}" },
      { op: "insert", at: "p:1", position: "after", markdown: authoredMarkdown },
      { op: "copy_from_kb", at: "p:2", position: "after", kbId: matVerbatim.id, mode: "docx" },
      {
        op: "insert_image",
        at: "t:0/r:0/c:1",
        image: certKbImageRef,
        replaceText: "________",
      },
    ]),
  ]);

  const midView = await readDocument(await fs.readFile(path.join(projRoot, "draft/main.docx")), {
    mode: "blocks",
    from: "p:0",
    limit: 30,
  });
  const p2Node = midView.items.find((b) => b.address && b.text.includes("二、专项承诺引用"))!;
  const p1Node = midView.items.find((b) => b.address && b.text.includes("一、自拟技术方案"))!;
  assert.ok(p2Node?.address && p1Node?.address);

  await runProject(host, [
    "edit",
    "--project", projRoot,
    "--draft", "main",
    "--ops",
    JSON.stringify([
      {
        op: "insert",
        at: p1Node.address,
        position: "after",
        markdown: "质保承诺：免费质保两年。",
        pending: { category: "质保", note: "质保年限待最终确认" },
      },
      {
        op: "insert_image",
        at: p2Node.address,
        image: certKbImageRef,
        alignment: "right",
      },
    ]),
  ]);

  const draftBytes = await fs.readFile(path.join(projRoot, "draft/main.docx"));
  const baseBytes = await fs.readFile(path.join(projRoot, "draft/main.base.docx"));
  const draftParts = await validatePackageStructure(draftBytes);
  const draftXml = dec.decode(draftParts.get("word/document.xml")!);
  const draftStylesXml = dec.decode(draftParts.get("word/styles.xml") ?? new Uint8Array());

  // 1. Original tender paragraph p:0 stays free of typography mutations
  const draftView = await readDocument(draftBytes, { mode: "blocks", from: "p:0", limit: 30 });
  const p0SliceStart = draftXml.indexOf("投标人名称：");
  const p0Start = draftXml.lastIndexOf("<w:p>", p0SliceStart);
  const p0End = draftXml.indexOf("</w:p>", p0SliceStart) + "</w:p>".length;
  const p0Xml = draftXml.slice(p0Start, p0End);
  assert.match(p0Xml, /<w:color w:val="111111"\/>/);
  assert.doesNotMatch(p0Xml, /w:eastAsia="宋体"/);
  assert.doesNotMatch(p0Xml, /w:firstLineChars="200"/);

  // 2. Verbatim DOCX copy keeps SealCopy_*_VendorVerbatim untouched by typography
  const copyRange = sealCopyRanges(draftXml)[0];
  assert.ok(copyRange, "Expected _Seal_C_ range for verbatim copy");
  const copyXml = draftXml.slice(copyRange.startXml, copyRange.endXml);
  assert.match(copyXml, /<w:pStyle w:val="SealCopy_[0-9a-f]+_VendorVerbatim"\/>/);
  assert.match(draftStylesXml, /VendorVerbatim[\s\S]*w:eastAsia="仿宋"/);
  assert.doesNotMatch(copyXml, /w:eastAsia="宋体"/);

  // 3. Markdown heading / body / list / table carry configured typography XML
  assert.match(draftXml, /<w:jc w:val="center"\/><w:outlineLvl w:val="0"\/><w:rPr><w:rFonts[^>]*w:eastAsia="黑体"[^>]*\/><w:sz w:val="32"\/><w:szCs w:val="32"\/><\/w:rPr><\/w:pPr><w:r><w:rPr><w:rFonts[^>]*w:eastAsia="黑体"[^>]*\/><w:b\/><w:bCs\/><w:sz w:val="32"\/><w:szCs w:val="32"\/><\/w:rPr><w:t[^>]*>一级自拟标题/);
  assert.match(draftXml, /<w:spacing w:line="360" w:lineRule="auto"\/><w:ind w:firstLineChars="200" w:firstLine="480"\/><w:jc w:val="both"\/><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"\/><w:sz w:val="24"\/><w:szCs w:val="24"\/><\/w:rPr><\/w:pPr><w:r><w:rPr><w:rFonts[^>]*w:eastAsia="宋体"[^>]*\/><w:sz w:val="24"\/><w:szCs w:val="24"\/><\/w:rPr><w:t[^>]*>遵循要求采用标准段落排版。/);
  assert.match(draftXml, /<w:shd w:val="clear" w:color="auto" w:fill="D9E1F2"\/>/);

  // 4. Image defaultAlignment="center" applies to both Markdown image & insert_image without alignment; explicit alignment="right" overrides
  const drawingParaAlignment = (keyword: string) => {
    const idx = draftXml.indexOf(keyword);
    assert.ok(idx > 0, `Expected ${keyword} in draft XML`);
    const prevP = draftXml.lastIndexOf("<w:p>", idx);
    const nextEndP = draftXml.indexOf("</w:p>", idx);
    return draftXml.slice(prevP, nextEndP);
  };
  assert.ok(draftView.items.length > 0);
  // Markdown inline image sits in a paragraph right after "遵循要求采用标准段落排版。"
  const mdImgParaStart = draftXml.indexOf("<w:p>", draftXml.indexOf("遵循要求采用标准段落排版。"));
  const mdImgParaEnd = draftXml.indexOf("</w:p>", mdImgParaStart);
  assert.match(draftXml.slice(mdImgParaStart, mdImgParaEnd), /<w:jc w:val="center"\/>/);
  // Table cell insert_image (no explicit alignment) -> center
  const cellEnd = draftXml.indexOf("</w:tc>", draftXml.indexOf("营业执照</w:t>")) + "</w:tc>".length;
  const secondCellStart = draftXml.indexOf("<w:tc>", cellEnd);
  const secondCellEnd = draftXml.indexOf("</w:tc>", secondCellStart);
  assert.match(draftXml.slice(secondCellStart, secondCellEnd), /<w:jc w:val="center"\/>/);
  // Explicit alignment="right" on insert_image after p:2 -> right
  const rightSection = draftXml.indexOf("二、专项承诺引用");
  const rightImgStart = draftXml.indexOf("<w:p>", rightSection);
  const rightImgEnd = draftXml.indexOf("</w:p>", rightImgStart);
  assert.match(draftXml.slice(rightImgStart, rightImgEnd), /<w:jc w:val="right"\/>/);
  assert.deepEqual(auditImageLayout(draftXml, draftStylesXml), []);

  // 5. Compare & check C06=0, C10=0, C16=0, C17=0
  const cmp = await compareDocuments(baseBytes, draftBytes);
  assert.equal(cmp.some((d) => d.kind === "modified" || d.kind === "deleted"), false);
  const checkBeforeConfirm = (await runProject(host, ["check", "--project", projRoot, "--json"])) as {
    ready: boolean;
    blockingCounts: Record<string, number>;
  };
  assert.equal(checkBeforeConfirm.ready, false);
  assert.equal(checkBeforeConfirm.blockingCounts.C04, 1);
  assert.equal(checkBeforeConfirm.blockingCounts.C06, 0);
  assert.equal(checkBeforeConfirm.blockingCounts.C10, 0);
  assert.equal(checkBeforeConfirm.blockingCounts.C16, 0);
  assert.equal(checkBeforeConfirm.blockingCounts.C17, 0);

  // 6. Confirm pending via WorkbenchHost and finalize: yellow highlight stripped, typography preserved
  const revPre = (await service.review({ projectId: projId })) as {
    revision: string;
    groups: Array<{ id: string; items: Array<{ key: string }> }>;
  };
  const pendingGroup = revPre.groups.find((g) => g.id.startsWith("pending:"));
  assert.ok(pendingGroup && pendingGroup.items.length === 1);
  await service.act({
    projectId: projId,
    revision: revPre.revision,
    action: "confirm",
    keys: pendingGroup.items.map((item) => item.key),
  });
  const revReady = (await service.review({ projectId: projId })) as { revision: string; ready: boolean };
  assert.equal(revReady.ready, true);
  await service.finalize({ projectId: projId, revision: revReady.revision });

  const finalBytes = await fs.readFile(path.join(projRoot, "final/main.docx"));
  const finalParts = await validatePackageStructure(finalBytes);
  const finalXml = dec.decode(finalParts.get("word/document.xml")!);
  assert.equal(sealRanges(finalXml).length, 0);
  assert.equal(sealCopyRanges(finalXml).length, 0);
  assert.doesNotMatch(finalXml, /w:val="yellow"/);
  const pendingPara = drawingParaAlignment("免费质保两年。");
  assert.match(pendingPara, /w:eastAsia="宋体"/);
  assert.match(pendingPara, /<w:sz w:val="24"\/><w:szCs w:val="24"\/>/);
});

test("slice4: Workbench summary view model, projectStamp invalidation, and typography_clear route", async (t) => {
  assert.deepEqual(buildTypographySummary({ kind: "missing" }, "zh"), {
    status: "missing",
    badges: [],
    rows: [],
  });
  assert.deepEqual(buildTypographySummary({ kind: "error", reason: "坏规范" }, "zh"), {
    status: "error",
    error: "坏规范",
    badges: [],
    rows: [],
  });
  assert.equal(formatPtSize(12, "zh"), "12pt（小四）");
  assert.equal(formatPtSize(10.5, "zh"), "10.5pt（五号）");
  assert.equal(formatPtSize(16, "zh"), "16pt（三号）");
  assert.equal(formatPtSize(12, "en"), "12pt");

  const fullState = parseTypographySpec(
    JSON.stringify({
      sourceNote: "格式规范来源说明",
      body: { eastAsiaFont: "宋体", fontSizePt: 12, lineSpacing: 1.5, firstLineIndentChars: 2, alignment: "both" },
      headings: { "1": { eastAsiaFont: "黑体", fontSizePt: 16, alignment: "center" } },
      list: { firstLineIndentChars: 0 },
      table: { body: { fontSizePt: 10.5 }, header: { fillColor: "#D9E1F2" } },
      image: { defaultAlignment: "center" },
    }),
  );
  const zhSummary = buildTypographySummary(fullState, "zh");
  assert.equal(zhSummary.status, "configured");
  assert.equal(zhSummary.sourceNote, "格式规范来源说明");
  assert.ok(zhSummary.badges.some((b) => b.includes("12pt（小四）")));
  assert.ok(zhSummary.badges.some((b) => b.includes("标题 H1")));
  assert.ok(zhSummary.badges.some((b) => b.includes("10.5pt（五号）")));
  assert.ok(zhSummary.badges.some((b) => b.includes("图片默认居中")));
  assert.equal(zhSummary.rows.length, 5);
  assert.match(zhSummary.rows.find((r) => r.key === "heading_1")!.value, /16pt（三号）/);

  const enSummary = buildTypographySummary(fullState, "en");
  assert.equal(enSummary.status, "configured");
  assert.ok(enSummary.badges.some((b) => b.includes("12pt")));
  assert.ok(enSummary.badges.some((b) => b.includes("Images Center")));

  const { sandbox, home, host } = await setupSandbox(t, "slice4-wb");
  const service = new WorkbenchHost(host);
  const callAction = registerTestRoutes(service);

  const tenderBytes = await buildDocx({ bodyXml: "<w:p><w:r><w:t>示例正文</w:t></w:r></w:p>" });
  const tenderPath = path.join(sandbox, "tender.docx");
  await fs.writeFile(tenderPath, tenderBytes);

  const projId = "proj-wb";
  const projRoot = path.join(home, "projects", projId);
  await runProject(host, [
    "init",
    "--root", projRoot,
    "--name", "工作台排版交互",
    "--deadline", "2028-12-01",
    "--workflow-mode", "direct",
    "--tender", tenderPath,
  ]);

  const rev0 = (await service.review({ projectId: projId })) as {
    revision: string;
    typography?: { kind: string };
  };
  assert.equal(rev0.typography?.kind, "missing");
  const stamp0 = (await service.projectStamp({ projectId: projId })) as { stamp: string };

  await runProject(host, [
    "typography",
    "--project", projRoot,
    "--action", "save",
    "--spec", JSON.stringify({ body: { eastAsiaFont: "宋体", fontSizePt: 12 }, image: { defaultAlignment: "center" } }),
  ]);

  const rev1 = (await service.review({ projectId: projId })) as {
    revision: string;
    typography?: { kind: string; spec?: TypographySpec };
  };
  assert.equal(rev1.typography?.kind, "value");
  assert.equal(rev1.typography?.spec?.body?.eastAsiaFont, "宋体");
  assert.notEqual(rev1.revision, rev0.revision);
  const stamp1 = (await service.projectStamp({ projectId: projId })) as { stamp: string };
  assert.notEqual(stamp1.stamp, stamp0.stamp);

  // Stale revision must be rejected with 409 conflict
  const staleRes = await callAction({
    operation: "typography_clear",
    projectId: projId,
    revision: "stale-rev",
  });
  assert.equal(staleRes.status, 409);
  assert.match(String(staleRes.data.error), /版本冲突/);

  // Matching revision clears typography.json and invalidates projectStamp
  const clearRes = await callAction({
    operation: "typography_clear",
    projectId: projId,
    revision: rev1.revision,
  });
  assert.equal(clearRes.status, 200);
  assert.equal(clearRes.data.cleared, true);

  const stamp2 = (await service.projectStamp({ projectId: projId })) as { stamp: string };
  assert.notEqual(stamp2.stamp, stamp1.stamp);

  const rev2 = (await service.review({ projectId: projId })) as {
    typography?: { kind: string };
  };
  assert.equal(rev2.typography?.kind, "missing");

  const snapAfter = await readProjectSnapshot(host, projRoot);
  assert.equal(snapAfter.typography.kind, "missing");

  // Idempotent second clear returns { cleared: false }
  const clearTwice = (await runProject(host, [
    "typography",
    "--project", projRoot,
    "--action", "clear",
  ])) as { cleared: boolean };
  assert.equal(clearTwice.cleared, false);
});
