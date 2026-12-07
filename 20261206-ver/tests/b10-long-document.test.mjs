import assert from "node:assert/strict";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import { basename, join } from "node:path";
import test from "node:test";
import { strFromU8, unzipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";
import { pageCount, scrollToPage } from "./pagination-ui.mjs";

const baseline = process.env.WORD_CLONE_A7_BASELINE;
const objects = process.env.WORD_CLONE_B10_OBJECTS;

function synthetic() {
  return fixture(Array.from({ length: 200 }, (_, index) => paragraph(`ページ ${index + 1} の本文です。`)
    .replace("<w:p>", "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>")).join(""));
}

test("B10 Chrome: opens a long document and accepts head, middle and tail edits while layout is pending", { timeout: 60_000 }, async (t) => {
  const evidence = await mkdtemp(join(run, "b10-evidence-"));
  const { page, url, errors, external } = await startChrome(t, { downloadsPath: evidence });
  await page.addInitScript(() => {
    const NativeWorker = window.Worker;
    const queued = [];
    window.b10Measure = { hold: false, packets: [], results: [], dispatch() {
      this.hold = false;
      for (const deliver of queued.splice(0)) deliver();
    } };
    window.Worker = class extends NativeWorker {
      constructor(...args) {
        super(...args);
        this.addEventListener("message", (event) => {
          const data = event.data;
          if (data.type !== "pages") return;
          window.b10Measure.results.push({ version: data.version, bounds: data.bounds.length / 4, done: data.done, at: performance.now() });
          if (window.b10Measure.hold && data.baseVersion !== undefined) {
            event.stopImmediatePropagation();
            queued.push(() => this.dispatchEvent(new MessageEvent("message", { data })));
          }
        });
      }
      postMessage(message, ...rest) {
        if (message.type === "appendMeasurements" || message.type === "applyChanges") {
          window.b10Measure.packets.push({ version: message.version, rows: message.items.length / 6, kind: message.type, at: performance.now() });
        }
        super.postMessage(message, ...rest);
      }
    };
  });
  await page.goto(url);
  await page.locator('main[data-state="ready"]').waitFor();
  const openStarted = await page.evaluate(() => performance.now());
  const source = baseline ? await readFile(baseline) : synthetic();
  await page.locator("#document-file").setInputFiles({ name: baseline ? basename(baseline) : "200-page-test.docx", mimeType: docType, buffer: Buffer.from(source) });
  await page.locator('#pages[data-layout="complete"]').waitFor({ timeout: 25_000 });
  const initial = await page.evaluate((start) => {
    const { packets, results } = window.b10Measure;
    return { initialMs: performance.now() - start, measurements: packets.reduce((sum, packet) => sum + packet.rows, 0),
      measurementPackets: packets.length, firstPageMs: results[0].at - start, bounds: results.reduce((sum, result) => sum + result.bounds, 0) };
  }, openStarted);
  const pages = await pageCount(page);
  assert.equal(initial.bounds, pages);
  assert.ok(pages >= 200);
  const commonParagraphFirstLine = baseline ? await page.locator(".doc-row")
    .filter({ hasText: "試運転を終えた" }).first().textContent() : undefined;
  const landmarks = [];
  for (const number of [1, 100, 150, 200, pages].filter((number, index, list) => list.indexOf(number) === index)) {
    const target = await scrollToPage(page, number);
    const rows = await target.locator(".doc-row").allTextContents();
    landmarks.push({ page: number, firstLine: rows[0], lastLine: rows.at(-1), rows: rows.length });
  }

  const edits = [[1, "〔冒頭試験〕"], [Math.floor(pages / 2), "〔中間試験〕"], [pages, "〔末尾試験〕"]];
  await page.evaluate(() => { window.b10Measure.hold = true; });
  for (const [index, [number, phrase]] of edits.entries()) {
    const target = await scrollToPage(page, number);
    const row = target.locator('.doc-row[contenteditable="plaintext-only"]').first();
    await row.click();
    await page.keyboard.press("Home");
    await page.keyboard.insertText(phrase);
    await page.waitForFunction((count) => window.b10Measure.results.filter((entry) => entry.version > 1).length >= count, index + 1);
    assert.equal(await page.locator("#pages").getAttribute("data-layout"), "pending");
    assert.ok((await row.textContent()).includes(phrase));
  }
  await page.evaluate(() => window.b10Measure.dispatch());
  await page.locator('#pages[data-layout="complete"]').waitFor();
  const pending = page.waitForEvent("download");
  await page.getByRole("button", { name: "保存", exact: true }).click();
  const saved = await readFile(await (await pending).path());
  const body = strFromU8(unzipSync(saved)["word/document.xml"]);
  for (const [, phrase] of edits) assert.equal(body.split(phrase).length, 2);
  const delta = await page.evaluate(() => window.b10Measure.packets.filter((packet) => packet.kind === "applyChanges").map(({ version, rows }) => ({ version, rows })));
  assert.equal(delta.length, 3);
  assert.ok(delta.every(({ rows }) => rows > 0 && rows < initial.measurements));
  assert.deepEqual(errors, []);
  assert.deepEqual(external, []);
  const report = { browser: await page.evaluate(() => navigator.userAgent), pages, ...initial, commonParagraphFirstLine, landmarks, delta };
  await writeFile(join(evidence, "chrome.json"), JSON.stringify(report, null, 2), { flag: "wx" });
  t.diagnostic(evidence);
});

test("B10 Chrome: records table and image placement using the same document as Word", { timeout: 30_000, skip: !objects }, async (t) => {
  const evidence = await mkdtemp(join(run, "b10-objects-"));
  const { page, url, errors } = await startChrome(t, { downloadsPath: evidence });
  await page.goto(url);
  await page.locator('main[data-state="ready"]').waitFor();
  await page.locator("#document-file").setInputFiles(objects);
  await page.locator('#pages[data-layout="complete"]').waitFor();
  const values = await page.evaluate(() => {
    const table = document.querySelector(".doc-display-table");
    const image = document.querySelector(".doc-picture");
    const pageNumber = (node) => Number(node.closest(".printed-page").dataset.pageNumber);
    return {
      tableColumnsPx: [...table.querySelectorAll("td")].map((item) => item.getBoundingClientRect().width),
      tablePage: pageNumber(table), imagePage: pageNumber(image), imageWidthPx: image.clientWidth, imageHeightPx: image.clientHeight,
    };
  });
  assert.equal(values.imageWidthPx, 48);
  assert.equal(values.imageHeightPx, 32);
  assert.deepEqual(errors, []);
  await writeFile(join(evidence, "chrome-objects.json"), JSON.stringify(values, null, 2), { flag: "wx" });
  t.diagnostic(evidence);
});
