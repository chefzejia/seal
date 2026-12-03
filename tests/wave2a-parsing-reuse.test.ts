import { test } from "node:test";
import assert from "node:assert/strict";
import {
  editTextDocumentWithMeta,
} from "../src/core/docx/text-document.js";
import { validatePackageStructure } from "../src/core/docx/package-structure.js";
import {
  extractReadableData,
  readableParagraphs,
  readOnlyHints,
} from "../src/core/docx/read-document.js";
import {
  compareDocumentParts,
  compareDocuments,
} from "../src/core/docx/package-compare.js";
import { sha256Hex, writeZip } from "../src/core/docx/zip.js";
import { checkDraft } from "../src/core/bid/check.js";
import { sealLedger } from "../src/core/bid/ledger-integrity.js";
import type { BidLedger } from "../src/core/bid/project.js";
import type { HostPort } from "../src/core/host.js";
import { mapWithConcurrency } from "../src/shells/shell-shared.js";

const enc = new TextEncoder();

async function buildSampleDocx(bodyText: string, headerText: string): Promise<Uint8Array> {
  return writeZip(
    new Map([
      [
        "[Content_Types].xml",
        enc.encode(
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
            '<Default Extension="xml" ContentType="application/xml"/>' +
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
            '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' +
            "</Types>",
        ),
      ],
      [
        "word/document.xml",
        enc.encode(
          '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
            `<w:body><w:p><w:r><w:t>${bodyText}</w:t></w:r></w:p>` +
            '<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/></w:sectPr></w:body></w:document>',
        ),
      ],
      [
        "word/header1.xml",
        enc.encode(
          '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
            `<w:p><w:r><w:t>${headerText}</w:t></w:r></w:p></w:hdr>`,
        ),
      ],
      [
        "word/_rels/document.xml.rels",
        enc.encode(
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="rIdH1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>' +
            "</Relationships>",
        ),
      ],
    ]),
  );
}

test("extractReadableData and compareDocumentParts extract expected content and match legacy entrypoints", async () => {
  const baseBytes = await buildSampleDocx("投标人：____；金额：2028-02-30（100元）", "页眉空白：____");
  const draftBytes = await buildSampleDocx("投标人：测试企业；金额：2028-02-30（100元）", "页眉空白：____");

  const baseParts = await validatePackageStructure(baseBytes);
  const draftParts = await validatePackageStructure(draftBytes);

  const readable = extractReadableData(draftParts);
  assert.equal(readable.paragraphs.length, 2);
  assert.equal(readable.paragraphs[0].address, "p:0");
  assert.ok(readable.paragraphs[0].text.includes("测试企业"));
  assert.equal(readable.paragraphs[1].text, "页眉空白：____");
  assert.equal(readable.readonlyHints.length, 1);
  assert.equal(readable.readonlyHints[0].location, "word/header1.xml#p:0");
  assert.deepEqual(readable, {
    paragraphs: readableParagraphs(draftParts),
    readonlyHints: readOnlyHints(draftParts),
  });

  assert.deepEqual(compareDocumentParts(baseParts, baseParts), []);
  const diffs = compareDocumentParts(baseParts, draftParts);
  assert.equal(diffs.length, 1);
  assert.equal(diffs[0].kind, "filled");
  assert.match(diffs[0].before ?? "", /____/);
  assert.match(diffs[0].after ?? "", /测试企业/);
  assert.deepEqual(diffs, await compareDocuments(baseBytes, draftBytes));
});

test("checkDraft and editTextDocumentWithMeta reuse prevalidatedParts without re-unzipping source bytes", async () => {
  const baseBytes = await buildSampleDocx("原文：甲（2028年2月30日）", "页眉：____");
  const draftBytes = await buildSampleDocx("原文：乙（2028年2月30日）", "页眉：____");
  const draftParts = await validatePackageStructure(draftBytes);
  const baseParts = await validatePackageStructure(baseBytes);

  const root = "/synthetic-project";
  const secret = new Uint8Array(32).fill(7);
  const project = {
    format: "seal-project-1" as const,
    name: "wave2a-test",
    deadline: "2028-12-31",
    vaultId: null,
    tenders: [],
    drafts: ["bid"],
    createdAt: "2028-01-01",
  };
  const ledger: BidLedger = {
    format: "seal-ledger-1",
    fills: [],
    pending: [],
    dismissals: [],
    acceptedChanges: [],
    requirements: [],
    drafts: { bid: sha256Hex(draftBytes) },
    bases: { bid: sha256Hex(baseBytes) },
  };
  await sealLedger(ledger, root, secret);

  const withoutPrevalidated = await checkDraft({} as HostPort, {
    name: "bid",
    root,
    draft: draftBytes,
    base: baseBytes,
    ledger,
    project,
    secret,
    anchor: ledger.integrity,
  });
  const withPrevalidated = await checkDraft({} as HostPort, {
    name: "bid",
    root,
    draft: draftBytes,
    base: baseBytes,
    draftParts,
    baseParts,
    ledger,
    project,
    secret,
    anchor: ledger.integrity,
  });

  assert.deepEqual(withPrevalidated, withoutPrevalidated);
  assert.equal(withPrevalidated.results.C06.length, 1);
  assert.equal(withPrevalidated.results.C11.length, 1);

  // Proof of non-re-parsing: invalid ZIP bytes are ignored when valid prevalidated parts are supplied
  const unparsedSentinel = enc.encode("not-a-zip");
  const reusedLedger: BidLedger = {
    ...ledger,
    drafts: { bid: sha256Hex(unparsedSentinel) },
    bases: { bid: sha256Hex(unparsedSentinel) },
  };
  await sealLedger(reusedLedger, root, secret);
  const reusedCheck = await checkDraft({} as HostPort, {
    name: "bid",
    root,
    draft: unparsedSentinel,
    base: unparsedSentinel,
    draftParts,
    baseParts,
    ledger: reusedLedger,
    project,
    secret,
    anchor: reusedLedger.integrity,
  });
  assert.equal(reusedCheck.complete, true);
  assert.equal(reusedCheck.results.C01.length, 0);
  assert.equal(reusedCheck.results.C06.length, 1);

  const edited = await editTextDocumentWithMeta(
    unparsedSentinel,
    [{ op: "replace", at: "p:0", find: "乙", value: "丙" }],
    {},
    undefined,
    undefined,
    draftParts,
  );
  assert.ok(edited.documentXml.includes("丙"));
  assert.ok(edited.validatedParts.has("word/document.xml"));
  assert.ok(
    new TextDecoder().decode(draftParts.get("word/document.xml")!).includes("乙"),
    "caller's readonly prevalidated map must remain unmutated",
  );

  const corrupt = await checkDraft({} as HostPort, {
    name: "bid",
    root,
    draft: unparsedSentinel,
    base: baseBytes,
    ledger,
    project,
    secret,
    anchor: ledger.integrity,
  });
  assert.equal(corrupt.complete, false);
  assert.ok(corrupt.results.C01.length >= 1);
});

test("mapWithConcurrency caps concurrency, preserves input order, and handles empty input", async () => {
  assert.deepEqual(await mapWithConcurrency([], 4, async () => 1), []);

  const delays = [60, 10, 40, 5, 30, 15];
  let active = 0;
  let maxActive = 0;
  const result = await mapWithConcurrency(delays, 2, async (delay, index) => {
    active++;
    maxActive = Math.max(maxActive, active);
    await new Promise((resolve) => setTimeout(resolve, delay));
    active--;
    return `${index}:${delay}`;
  });

  assert.equal(maxActive, 2);
  assert.deepEqual(result, ["0:60", "1:10", "2:40", "3:5", "4:30", "5:15"]);
});
