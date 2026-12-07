import assert from "node:assert/strict";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

const ready = '#pages[data-layout="complete"]';
const timeout = 35_000;

function docx(body, geometry) {
  const files = unzipSync(fixture(body, geometry));
  files["[Content_Types].xml"] = strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  return zipSync(files);
}

async function open(t, bytes) {
  const directory = await mkdtemp(join(run, "c1-chrome-"));
  const app = await startChrome(t, { downloadsPath: directory });
  await app.page.goto(app.url);
  await app.page.locator('main[data-state="ready"]').waitFor();
  await load(app.page, bytes);
  return { ...app, directory };
}

async function load(page, bytes, name = "C1.docx") {
  await page.locator("#document-file").setInputFiles({ name, mimeType: docType, buffer: Buffer.from(bytes) });
  await page.locator("#document-name").filter({ hasText: name }).waitFor();
  await page.locator(ready).waitFor();
}

async function command(page, name) {
  await page.getByRole("tab", { name: name === "insert" ? "挿入" : "テーブル レイアウト", exact: true }).click();
  await page.locator(`[data-table-command="${name}"]`).click();
}
const cell = (page, row, column) => page.locator(`[data-table-row="${row}"][data-table-column="${column}"]`).first();

async function edit(page, target, value) {
  await target.click();
  await command(page, "cell");
  await page.getByLabel("セルの本文").fill(value);
  await page.getByRole("button", { name: "適用", exact: true }).click();
  await page.locator(ready).waitFor();
}

async function save(page) {
  const pending = page.waitForEvent("download");
  await page.getByRole("button", { name: "保存", exact: true }).click();
  return readFile(await (await pending).path());
}

test("C1 Chrome: inserts a table, edits a cell, adds and removes rows and columns, and reopens the result", { timeout }, async (t) => {
  const { page, errors, directory } = await open(t, docx(paragraph("本文")));
  await page.getByText("本文", { exact: true }).click();
  await command(page, "insert");
  await page.getByRole("button", { name: "挿入", exact: true }).click();
  await cell(page, 1, 1).waitFor();
  await edit(page, cell(page, 0, 0), "新規セル");
  await cell(page, 0, 0).getByText("新規セル", { exact: true }).waitFor();
  await command(page, "row-add");
  await cell(page, 2, 1).waitFor();
  await cell(page, 0, 0).click();
  await command(page, "column-add");
  await cell(page, 2, 2).waitFor();
  await cell(page, 2, 2).click();
  await command(page, "row-remove");
  await cell(page, 2, 2).waitFor({ state: "detached" });
  await cell(page, 0, 2).click();
  await command(page, "column-remove");
  await cell(page, 0, 2).waitFor({ state: "detached" });
  const result = await save(page);
  await writeFile(join(directory, "edited-table.docx"), result, { flag: "wx" });
  await load(page, result, "表編集後.docx");
  assert.equal(await page.locator(".doc-table-cell").count(), 4);
  assert.equal(await cell(page, 0, 0).textContent(), "新規セル");
  assert.deepEqual(errors, []);
  t.diagnostic(directory);
});

test("C1 Chrome: search and one undo cover matching table cells and ordinary body text", { timeout }, async (t) => {
  const table = `<w:tbl><w:tr><w:tc>${paragraph("対象本文")}</w:tc><w:tc>${paragraph("別セル")}</w:tc></w:tr></w:tbl>`;
  const { page, errors } = await open(t, docx(paragraph("本文にも対象") + table));
  await page.keyboard.press("Control+h");
  await page.locator("#search-query").fill("対象");
  assert.equal(await page.locator("#search-count").textContent(), "1 / 2 件");
  await page.locator("#search-next").click();
  assert.equal(await page.locator("#search-count").textContent(), "2 / 2 件");
  assert.deepEqual(await page.evaluate(() => [...CSS.highlights.get("document-search")].map((range) => range.toString())), ["対象"]);
  await page.locator("#replace-value").fill("変更");
  await page.locator("#replace-all").click();
  await page.locator(ready).waitFor();
  assert.equal(await cell(page, 0, 0).textContent(), "変更本文");
  assert.equal(await page.getByText("本文にも変更", { exact: true }).count(), 1);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  await page.locator(ready).waitFor();
  assert.equal(await cell(page, 0, 0).textContent(), "対象本文");
  assert.equal(await page.getByText("本文にも対象", { exact: true }).count(), 1);
  assert.deepEqual(errors, []);
});

test("C1 Chrome: repeats the heading and preserves row-split settings across a long row", { timeout }, async (t) => {
  const content = Array.from({ length: 18 }, (_, index) => `行内容${String(index).padStart(2, "0")}`);
  const table = `<w:tbl><w:tblGrid><w:gridCol w:w="3500"/></w:tblGrid><w:tr><w:tc>${paragraph("ヘッダー")}</w:tc></w:tr>` +
    `<w:tr><w:tc>${content.map(paragraph).join("")}</w:tc></w:tr></w:tbl>`;
  const { page, errors } = await open(t, docx(table + paragraph("末尾"), { height: 2400, margin: 300 }));
  await cell(page, 0, 0).click();
  await command(page, "repeat");
  await page.locator(ready).waitFor();
  const headers = page.locator(".doc-table-repeat");
  assert.ok(await headers.count() > 0);
  assert.ok((await headers.allTextContents()).every((text) => text === "ヘッダー"));
  await cell(page, 1, 0).click();
  await command(page, "split");
  await page.locator(ready).waitFor();
  const slices = page.locator('[data-table-row="1"] .doc-cell-line');
  assert.ok(await slices.count() >= 10);
  const archive = unzipSync(await save(page));
  const xml = strFromU8(archive["word/document.xml"]);
  assert.match(xml, /<w:tblHeader\/>/u);
  assert.match(xml, /<w:cantSplit\/>/u);
  assert.deepEqual([...xml.matchAll(/行内容\d+/gu)].map(([text]) => text), content);
  assert.deepEqual(errors, []);
});
