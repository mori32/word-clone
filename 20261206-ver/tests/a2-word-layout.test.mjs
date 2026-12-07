import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import { basename, join } from "node:path";
import test from "node:test";
import { strToU8, unzipSync, zipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture } from "./docx-fixture.mjs";
import { pageCount, scrollToPage } from "./pagination-ui.mjs";

const baseline = process.env.WORD_CLONE_A7_BASELINE;
const wordReport = process.env.WORD_CLONE_A2_WORD_LAYOUT;
const complete = '#pages[data-layout="complete"]';
// Captured from the fixed document in Word 16.0.20625.20174.
const fixedBaseline = {
  sourceSha256: "439fe508c1e573ae4462632be7a79fddc9e88e033386718a66063634ceb398f4",
  pages: 200,
  lines: 7467,
  pageStartsSha256: "75d7ee1b0acf92a6a6c6f21dee65ef19a19341866f853befc9c30e9f9085ac32",
  lineEndsSha256: "f0a159462e908206613d9dc18d0e6fcfbced503ced46c8125cb9b8be2a82d7f8",
};

function digest(data) {
  return createHash("sha256").update(data).digest("hex");
}

async function open(t) {
  const { page, url, errors, external } = await startChrome(t);
  await page.goto(url);
  await page.locator('main[data-state="ready"]').waitFor();
  t.after(() => {
    assert.deepEqual(errors, []);
    assert.deepEqual(external, []);
  });
  return page;
}

async function load(page, name, bytes) {
  await page.locator("#document-file").setInputFiles({ name, mimeType: docType, buffer: Buffer.from(bytes) });
  await page.locator("#document-name").filter({ hasText: name }).waitFor();
  await page.locator(complete).waitFor();
}

function equalOffsets(name, actual, expected) {
  assert.equal(actual.length, expected.length, `${name} count`);
  const mismatch = actual.findIndex((position, index) => position !== expected[index]);
  assert.equal(mismatch, -1, `${name} ${mismatch + 1}: Chrome ${actual[mismatch]}, Word ${expected[mismatch]}`);
}

test("A2 Word comparison: every line end and page start matches the unchanged baseline", { timeout: 90_000, skip: !baseline }, async (t) => {
  const bytes = await readFile(baseline);
  const sourceSha256 = digest(bytes);
  const word = wordReport && JSON.parse(await readFile(wordReport, "utf8"));
  if (word) assert.equal(sourceSha256, word.sourceSha256);
  if (!word && sourceSha256 !== fixedBaseline.sourceSha256) {
    t.skip("The alternate document needs a Word layout report.");
    return;
  }
  const page = await open(t);
  await load(page, basename(baseline), bytes);
  const pages = await pageCount(page);
  const pageStarts = [];
  const lineEnds = [];
  let offset = 0;
  for (let number = 1; number <= pages; number += 1) {
    const paper = await scrollToPage(page, number);
    pageStarts.push(offset);
    const lines = await paper.locator(".printed-body > .doc-row").evaluateAll((rows) => rows.map((row) => row.textContent.length));
    for (const length of lines) {
      offset += length;
      lineEnds.push(offset);
    }
  }
  const evidence = await mkdtemp(join(run, "a2-pagination-"));
  const chrome = page.context().browser().version();
  await writeFile(join(evidence, "chrome-layout.json"), JSON.stringify({ sourceSha256, chrome, pages, pageStarts, lineEnds }), { flag: "wx" });
  t.diagnostic(evidence);
  if (word) {
    assert.equal(pages, word.pages);
    equalOffsets("Line end", lineEnds, word.lineEnds);
    equalOffsets("Page start", pageStarts, word.pageStarts);
  }
  if (sourceSha256 === fixedBaseline.sourceSha256) {
    assert.equal(pages, fixedBaseline.pages);
    assert.equal(lineEnds.length, fixedBaseline.lines);
    assert.equal(digest(JSON.stringify(lineEnds)), fixedBaseline.lineEndsSha256);
    assert.equal(digest(JSON.stringify(pageStarts)), fixedBaseline.pageStartsSha256);
  }
});

function eastAsianDocument(body) {
  const files = unzipSync(fixture(body, { width: 1935 }));
  files["word/_rels/document.xml.rels"] = strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="settings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>');
  files["word/settings.xml"] = strToU8('<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:compat><w:useFELayout/></w:compat></w:settings>');
  return zipSync(files);
}

test("A2 Japanese text: keeps fractional advances and honors the paragraph hanging punctuation switch", { timeout: 35_000 }, async (t) => {
  const page = await open(t);
  const body = (text, properties = "") => `<w:p><w:pPr>${properties}</w:pPr><w:r><w:rPr>` +
    '<w:rFonts w:ascii="Meiryo" w:eastAsia="Meiryo"/><w:sz w:val="22"/>' +
    `</w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  await load(page, "japanese-width.docx", eastAsianDocument(
    body("漢字仮名交じ続き") + body("漢字仮名交じ。続き") + body("漢字仮名交じ。続き", '<w:overflowPunct w:val="0"/>'),
  ));
  assert.deepEqual(await page.locator(".printed-body > .doc-row").allTextContents(), [
    "漢字仮名交じ", "続き", "漢字仮名交じ。", "続き", "漢字仮名交", "じ。続き",
  ]);
});

test("A2 automatic pagination: widow control defaults to on and accepts a paragraph override", { timeout: 35_000 }, async (t) => {
  const page = await open(t);
  const paragraph = (lines, properties = "") => `<w:p><w:pPr>${properties}<w:spacing w:line="300" w:lineRule="exact" w:after="0"/></w:pPr>` +
    `<w:r><w:t>${lines.join("</w:t><w:br/><w:t>")}</w:t></w:r></w:p>`;
  for (const [name, option, expected] of [
    ["default-widow.docx", "", ["先頭1先頭2", "一二三"]],
    ["widow-disabled.docx", '<w:widowControl w:val="0"/>', ["先頭1先頭2一", "二三"]],
  ]) {
    await load(page, name, fixture(paragraph(["先頭1", "先頭2"]) + paragraph(["一", "二", "三"], option), { height: 1650 }));
    assert.deepEqual(await page.locator(".printed-body").allTextContents(), expected, name);
  }
});
