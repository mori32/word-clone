import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, unzipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { pageCount, scrollToPage } from "./pagination-ui.mjs";

const source = process.env.WORD_CLONE_RELEASE_FIXTURE;
const wordTable = process.env.WORD_CLONE_C7_WORD_TABLE;
const complete = '#pages[data-layout="complete"]';

async function tableRowStarts(page, lastPage) {
  const starts = new Map();
  for (let number = 1; number <= lastPage; number += 1) {
    const paper = await scrollToPage(page, number);
    const rows = await paper.locator('.doc-table-row:not(.doc-table-repeat) [data-table-column="0"]')
      .evaluateAll((cells) => cells.map((cell) => Number(cell.dataset.tableRow) + 1));
    for (const row of rows) if (!starts.has(row)) starts.set(row, number);
  }
  return [...starts].map(([row, page]) => ({ row, page }));
}

test("C7 Chrome: edits a 200-page Word fixture with a spanning table and wrapped picture during reflow", {
  timeout: 90_000, skip: !source,
}, async (t) => {
  const evidence = await mkdtemp(join(run, "c7-evidence-"));
  const { page, url, errors, external } = await startChrome(t, { downloadsPath: evidence });
  await page.addInitScript(() => {
    const WorkerClass = window.Worker;
    const queue = [];
    window.c7Gate = { hold: false, queued: 0, release() {
      this.hold = false;
      for (const resume of queue.splice(0)) resume();
    } };
    window.Worker = class extends WorkerClass {
      constructor(...args) {
        super(...args);
        this.addEventListener("message", (event) => {
          if (window.c7Gate.hold && event.data.type === "pages" && event.data.baseVersion !== undefined) {
            event.stopImmediatePropagation();
            window.c7Gate.queued += 1;
            queue.push(() => this.dispatchEvent(new MessageEvent("message", { data: event.data })));
          }
        });
      }
    };
  });
  await page.goto(url);
  await page.locator('main[data-state="ready"]').waitFor();
  const started = performance.now();
  await page.locator("#document-file").setInputFiles(source);
  await page.locator(complete).waitFor({ timeout: 30_000 });
  const initialMs = performance.now() - started;
  const count = await pageCount(page);
  const word = wordTable && JSON.parse(await readFile(wordTable, "utf8"));
  const sourceSha256 = createHash("sha256").update(await readFile(source)).digest("hex");
  const lastTablePage = word ? Math.max(...word.rows.map(({ page }) => page)) : 5;
  const rows = await tableRowStarts(page, lastTablePage + 1);
  const first = await scrollToPage(page, 1);
  const rowHeightPx = await first.locator(".doc-table-row table").first().evaluate((table) => table.getBoundingClientRect().height);
  const chrome = page.context().browser().version();
  await writeFile(join(evidence, "table-pages.json"), JSON.stringify({ sourceSha256, chrome, pages: count, rows, rowHeightPx }, null, 2), { flag: "wx" });
  t.diagnostic(evidence);
  assert.equal(rowHeightPx, 48);
  assert.equal(count, 200);
  assert.equal(rows.length, 80);
  if (word) {
    assert.equal(sourceSha256, word.sourceSha256);
    assert.equal(count, word.pages);
    assert.deepEqual(rows, word.rows);
  }
  const image = first.locator(".doc-floating-picture");
  assert.equal(await image.count(), 1);
  const sides = await image.evaluate((picture) => {
    const line = picture.closest(".doc-row");
    const left = line.firstElementChild.getBoundingClientRect();
    const right = line.querySelector(".doc-wrap-right")?.getBoundingClientRect();
    const box = picture.getBoundingClientRect();
    return left.right <= box.left && right?.left >= box.right;
  });
  assert.ok(sides, "The first body line should flow on both sides of the picture.");
  const before = await image.evaluate((node) => [node.clientWidth, node.clientHeight]);
  await page.evaluate(() => { window.c7Gate.hold = true; });
  await image.click();
  await page.getByRole("tab", { name: "図の形式" }).click();
  await page.locator("#size-picture").click();
  await page.getByLabel("幅 (px)").fill("112");
  await page.getByLabel("高さ (px)").fill("80");
  await page.getByRole("button", { name: "サイズを適用", exact: true }).click();
  await page.waitForFunction(() => window.c7Gate.queued >= 1);

  const scrollStarted = performance.now();
  await scrollToPage(page, Math.floor(count / 2));
  const scrollMs = performance.now() - scrollStarted;
  assert.equal(await page.locator("#pages").getAttribute("data-layout"), "pending");
  await scrollToPage(page, rows.find(({ row }) => row === 35).page);
  const editedCell = page.getByText("確認用のテキスト35", { exact: true }).first();
  await editedCell.click();
  await page.getByRole("tab", { name: "テーブル レイアウト" }).click();
  await page.getByRole("button", { name: "セルを編集", exact: true }).click();
  await page.getByLabel("セルの本文").fill("C7セル変更");
  await page.getByRole("button", { name: "適用", exact: true }).click();
  await page.waitForFunction(() => window.c7Gate.queued >= 2);
  assert.equal(await page.locator("#pages").getAttribute("data-layout"), "pending");

  const last = await scrollToPage(page, count);
  await last.locator('.doc-row[contenteditable="plaintext-only"]').first().click();
  await page.keyboard.press("End");
  await page.keyboard.insertText("C7本文変更");
  await page.waitForFunction(() => window.c7Gate.queued >= 3);
  await page.evaluate(() => window.c7Gate.release());
  await page.locator(complete).waitFor();
  const pageAfter = await pageCount(page);
  const firstAfter = await scrollToPage(page, 1);
  const after = await firstAfter.locator(".doc-floating-picture").evaluate((node) => [node.clientWidth, node.clientHeight]);
  assert.deepEqual(after, [112, 80]);
  const rowsAfter = await tableRowStarts(page, lastTablePage + 1);
  assert.deepEqual(rowsAfter, rows);
  const pending = page.waitForEvent("download");
  await page.locator("#save-document").click();
  const bytes = await readFile(await (await pending).path());
  const xml = strFromU8(unzipSync(bytes)["word/document.xml"]);
  assert.match(xml, /C7セル変更/u);
  assert.match(xml, /C7本文変更/u);
  assert.match(xml, /cx="1066800" cy="762000"/u);
  assert.deepEqual(errors, []);
  assert.deepEqual(external, []);
  await writeFile(join(evidence, "release-edited.docx"), bytes, { flag: "wx" });
  await writeFile(join(evidence, "chrome.json"), JSON.stringify({ before, after, count, pageAfter, rowsAfter, initialMs, scrollMs }, null, 2), { flag: "wx" });
});
