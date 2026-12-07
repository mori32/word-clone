import assert from "node:assert/strict";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { startChrome } from "./chrome.mjs";
import { docType, fixture } from "./docx-fixture.mjs";
import { pageCount, scrollToPage } from "./pagination-ui.mjs";

const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const complete = '#pages[data-layout="complete"]';
const atLeast = '<w:spacing w:line="400" w:lineRule="atLeast"/>';

function paragraph(text, properties = atLeast) {
  return `<w:p><w:pPr>${properties}</w:pPr><w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
}

function row(content, rowProperties = "") {
  return `<w:tr><w:trPr>${rowProperties}</w:trPr><w:tc>${content}</w:tc></w:tr>`;
}

function table(rows, properties = "") {
  return `<w:tbl><w:tblPr>${properties}</w:tblPr><w:tblGrid><w:gridCol w:w="5400"/></w:tblGrid>${rows.join("")}</w:tbl>`;
}

function gridDocument(body, { compat = "1", type = "lines", pitch = 360, height = 3480 } = {}) {
  const files = unzipSync(fixture(body, { height }));
  const lineGrid = `<w:docGrid${type ? ` w:type="${type}"` : ""} w:linePitch="${pitch}"/>`;
  files["word/document.xml"] = strToU8(strFromU8(files["word/document.xml"]).replace("</w:sectPr>", `${lineGrid}</w:sectPr>`));
  files["word/_rels/document.xml.rels"] = strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="settings" Type="${relationships}/settings" Target="settings.xml"/>` +
    `<Relationship Id="styles" Type="${relationships}/styles" Target="styles.xml"/></Relationships>`);
  const adjust = compat === null ? "" : `<w:adjustLineHeightInTable w:val="${compat}"/>`;
  files["word/settings.xml"] = strToU8(`<w:settings xmlns:w="${word}"><w:compat>${adjust}</w:compat></w:settings>`);
  files["word/styles.xml"] = strToU8(`<w:styles xmlns:w="${word}"><w:style w:type="paragraph" w:styleId="Off">` +
    '<w:pPr><w:snapToGrid w:val="0"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Inherited">' +
    '<w:basedOn w:val="Off"/></w:style></w:styles>');
  return Buffer.from(zipSync(files));
}

async function open(t) {
  const { page, url, errors } = await startChrome(t);
  await page.goto(url);
  await page.locator('main[data-state="ready"]').waitFor();
  t.after(() => assert.deepEqual(errors, []));
  return page;
}

async function load(page, name, buffer) {
  await page.locator("#document-file").setInputFiles({ name, mimeType: docType, buffer });
  await page.locator("#document-name").filter({ hasText: name }).waitFor();
  await page.locator(complete).waitFor();
}

test("C7 grid: rounds table lines to the section pitch and repeats the heading at each break", { timeout: 35_000 }, async (t) => {
  const page = await open(t);
  const rows = Array.from({ length: 8 }, (_, index) => row(paragraph(`Grid ${index + 1}`), index === 0 ? "<w:tblHeader/>" : ""));
  await load(page, "grid-pages.docx", gridDocument(table(rows)));
  assert.equal(await pageCount(page), 3);
  const actual = [];
  for (let number = 1; number <= 3; number += 1) {
    const paper = await scrollToPage(page, number);
    actual.push(await paper.locator(".doc-table-row").evaluateAll((items) => items.map((item) => [
      Number(item.querySelector("[data-table-row]").dataset.tableRow) + 1,
      item.classList.contains("doc-table-repeat"),
      item.querySelector("table").getBoundingClientRect().height,
    ])));
  }
  assert.deepEqual(actual, [
    [[1, false, 48], [2, false, 48], [3, false, 48], [4, false, 48]],
    [[1, true, 48], [5, false, 48], [6, false, 48], [7, false, 48]],
    [[1, true, 48], [8, false, 48]],
  ]);
});

test("C7 grid: requires the table compatibility setting and an active line grid", { timeout: 35_000 }, async (t) => {
  const page = await open(t);
  const body = paragraph("Body") + table([row(paragraph("Cell"))]);
  const unsnapped = 400 / 15;
  const legacyCellHeight = unsnapped + 6;
  for (const [name, options, tablePitch, bodyPitch] of [
    ["explicit-off.docx", { compat: "0" }, legacyCellHeight, 48],
    ["absent.docx", { compat: null }, legacyCellHeight, 48],
    ["default-grid.docx", { type: "" }, legacyCellHeight, unsnapped],
    ["line-grid.docx", { type: "linesAndChars", pitch: 450 }, 30, 30],
  ]) {
    await load(page, name, gridDocument(body, options));
    const heights = await page.locator(".printed-body > .doc-row").evaluateAll((items) => items.map((item) => item.getBoundingClientRect().height));
    assert.ok(Math.abs(heights[0] - bodyPitch) < 0.02, `${name} body: ${heights[0]}`);
    assert.ok(Math.abs(heights[1] - tablePitch) < 0.02, `${name} table: ${heights[1]}`);
  }
});

test("C7 grid: honors direct and inherited snapToGrid and exact line spacing", { timeout: 35_000 }, async (t) => {
  const page = await open(t);
  const inherited = atLeast + '<w:pStyle w:val="Inherited"/>';
  const body = table([
    row(paragraph("Direct off", atLeast + '<w:snapToGrid w:val="0"/>')),
    row(paragraph("Inherited off", inherited)),
    row(paragraph("Override on", inherited + "<w:snapToGrid/>")),
    row(paragraph("Exact spacing", '<w:spacing w:line="300" w:lineRule="exact"/>')),
  ]);
  await load(page, "paragraph-grid.docx", gridDocument(body));
  const heights = await page.locator(".doc-table-row table").evaluateAll((tables) => tables.map((element) => element.getBoundingClientRect().height));
  assert.ok(Math.abs(heights[0] - 400 / 15) < 0.02);
  assert.equal(heights[1], heights[0]);
  assert.deepEqual(heights.slice(2), [48, 20]);
});

test("C7 grid: keeps snapped cell lines and padding when a row continues on the next page", { timeout: 35_000 }, async (t) => {
  const page = await open(t);
  const body = table([
    row(paragraph("Heading"), "<w:tblHeader/>"),
    row(Array.from({ length: 4 }, (_, index) => paragraph(`Cell line ${index + 1}`)).join("")),
  ], '<w:tblCellMar><w:top w:type="dxa" w:w="75"/><w:bottom w:type="dxa" w:w="105"/></w:tblCellMar>');
  await load(page, "split-grid.docx", gridDocument(body, { height: 3300 }));
  assert.equal(await pageCount(page), 2);
  const actual = [];
  for (let number = 1; number <= 2; number += 1) {
    const paper = await scrollToPage(page, number);
    const cell = paper.locator('[data-table-row="1"]');
    actual.push(await cell.evaluate((element) => {
      const style = getComputedStyle(element);
      const heights = [...element.querySelectorAll(".doc-cell-line")].map((line) => line.getBoundingClientRect().height);
      return [style.paddingTop, style.paddingBottom, heights, element.textContent];
    }));
  }
  assert.deepEqual(actual, [
    ["5px", "0px", [48, 48], "Cell line 1Cell line 2"],
    ["0px", "7px", [48, 48], "Cell line 3Cell line 4"],
  ]);
});
