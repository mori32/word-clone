import assert from "node:assert/strict";
import test from "node:test";
import { startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";
import { pageCount, scrollToPage } from "./pagination-ui.mjs";

const dimensions = { width: 5000, height: 3300 };
const numbered = (index) => `本文${String(index + 1).padStart(3, "0")}を読みます。`;

async function open(page, name, text, options = dimensions) {
  const bytes = fixture(text.map(paragraph).join(""), options);
  await page.locator("#document-file").setInputFiles({
    name, mimeType: docType, buffer: Buffer.from(bytes),
  });
  await page.locator("#document-name").filter({ hasText: name }).waitFor();
  await complete(page);
}

async function complete(page) {
  await page.locator('#pages[data-layout="complete"]').waitFor();
}

async function editor(t) {
  const { page, url, errors } = await startChrome(t);
  await page.addInitScript(() => {
    const NativeWorker = window.Worker;
    const queue = [];
    window.layoutTrace = {
      requests: [], results: [], hold: false, staleBase: false,
      get held() { return queue.length; },
      release() {
        this.hold = false;
        for (const { worker, data } of queue.splice(0)) {
          worker.dispatchEvent(new MessageEvent("message", { data }));
        }
      },
    };
    window.Worker = class extends NativeWorker {
      constructor(url, options) {
        super(url, options);
        this.addEventListener("message", (event) => {
          const { data } = event;
          if (data.type === "baseMismatch") layoutTrace.results.push({ ...data });
          if (data.type !== "pages") return;
          layoutTrace.results.push({ ...data, bounds: [...data.bounds] });
          if (layoutTrace.hold && data.baseVersion !== undefined) {
            event.stopImmediatePropagation();
            queue.push({ worker: this, data });
          }
        });
      }

      postMessage(data, ...options) {
        layoutTrace.requests.push({
          type: data.type, sessionId: data.sessionId, version: data.version,
          base: data.baseVersion, ranges: data.ranges ? [...data.ranges] : undefined,
        });
        if (data.type === "applyChanges" && layoutTrace.staleBase) {
          layoutTrace.staleBase = false;
          data = { ...data, baseVersion: -1 };
        }
        super.postMessage(data, ...options);
      }
    };
    window.compositionEnds = 0;
    document.addEventListener("compositionend", () => { window.compositionEnds += 1; });
  });
  await page.goto(url);
  await page.locator('main[data-state="ready"]').waitFor();
  return { page, errors };
}

async function caret(row, end = false) {
  await row.evaluate((element, alignEnd) => {
    const selection = getSelection();
    const range = document.createRange();
    element.focus({ preventScroll: true });
    range.selectNodeContents(element);
    range.collapse(!alignEnd);
    selection.removeAllRanges();
    selection.addRange(range);
  }, end);
}

test("B1: a long document scrolls to the middle and end with a bounded number of mounted pages", { timeout: 30_000 }, async (t) => {
  const { page } = await editor(t);
  await open(page, "long.docx", Array.from({ length: 480 }, (_, index) => numbered(index)));
  const total = await pageCount(page);
  assert.ok(total > 40);
  const mounted = page.locator(".printed-page");
  assert.ok(await mounted.count() <= 10);

  const middle = await scrollToPage(page, Math.floor(total / 2));
  assert.match(await middle.textContent(), /本文\d{3}/u);
  assert.equal(await mounted.filter({ hasText: "本文001" }).count(), 0);
  assert.ok(await mounted.count() <= 10);
  const last = await scrollToPage(page, total);
  assert.match(await last.textContent(), /本文480/u);
  assert.ok(await mounted.count() <= 10);
});

test("B1: applying a measured page patch produces the same boundaries as a fresh full calculation", { timeout: 30_000 }, async (t) => {
  const { page, errors } = await editor(t);
  const source = Array.from({ length: 300 }, (_, index) => numbered(index));
  await open(page, "original.docx", source);
  const anchor = await scrollToPage(page, 12);
  const row = anchor.locator(".doc-row").first();
  const original = await row.textContent();
  const longer = "長い変更".repeat(12);
  await caret(row, true);
  await page.keyboard.insertText(longer);
  await complete(page);

  const first = await page.evaluate(() => ({ results: layoutTrace.results, requests: layoutTrace.requests }));
  const base = first.results.filter((r) => r.type === "pages" && r.baseVersion === undefined).flatMap((r) => r.bounds);
  const patch = first.results.find((r) => r.baseVersion !== undefined);
  assert.ok(patch.start > 0);
  const editRequest = first.requests.find((r) => r.type === "applyChanges");
  const changedAt = source.indexOf(original);
  assert.notEqual(changedAt, -1);
  assert.deepEqual(editRequest.ranges.slice(0, 2), [changedAt, 1]);
  assert.equal(editRequest.ranges.length, 3);
  assert.equal(first.requests.filter((r) => r.type === "reset").length, 1);
  const expected = base.slice();
  expected.splice(patch.start * 4, patch.removed * 4, ...patch.bounds);
  assert.equal(await pageCount(page), expected.length / 4);

  source[changedAt] = original + longer;
  const control = open(page, "control.docx", source);
  await page.getByRole("button", { name: "変更を破棄して開く", exact: true }).click();
  await control;
  const full = await page.evaluate((sessionId) => layoutTrace.results
    .filter((r) => r.type === "pages" && r.sessionId !== sessionId).flatMap((r) => r.bounds), patch.sessionId);
  assert.deepEqual(expected, full);
  assert.deepEqual(errors, []);
});

test("B1: delayed results from a cancelled edit cannot overwrite a newer edit", { timeout: 25_000 }, async (t) => {
  const { page, errors } = await editor(t);
  await open(page, "edits.docx", ["元の文"]);
  const row = page.locator(".doc-row").first();
  await caret(row, true);
  await page.evaluate(() => { layoutTrace.hold = true; });
  await page.keyboard.insertText("前");
  await page.waitForFunction(() => layoutTrace.held === 1);
  await page.keyboard.insertText("後");
  await page.waitForFunction(() => layoutTrace.held === 2);
  await page.evaluate(() => layoutTrace.release());
  await complete(page);
  assert.equal(await row.textContent(), "元の文前後");
  const requests = await page.evaluate(() => layoutTrace.requests);
  const edits = requests.filter(({ type }) => type === "applyChanges");
  assert.deepEqual(edits.map(({ base, version }) => [base, version]), [[1, 2], [1, 3]]);
  assert.ok(requests.some(({ type, version }) => type === "cancel" && version === 2));
  assert.ok(!requests.some(({ type, version }) => type === "accept" && version === 2));
  assert.equal(await page.locator("#pages").getAttribute("data-layout-version"), "3");
  assert.deepEqual(errors, []);
});

test("B1: when the Worker rejects a base version, a full reset recovers without losing editing", { timeout: 25_000 }, async (t) => {
  const { page, errors } = await editor(t);
  await open(page, "fallback.docx", ["元の本文"]);
  const row = page.locator(".doc-row").first();
  await page.evaluate(() => { layoutTrace.staleBase = true; });
  await caret(row, true);
  await page.keyboard.insertText("回復");
  await complete(page);
  assert.equal(await row.textContent(), "元の本文回復");
  await page.keyboard.insertText("後");
  await complete(page);
  assert.equal(await row.textContent(), "元の本文回復後");
  const traced = await page.evaluate(() => ({ requests: layoutTrace.requests, results: layoutTrace.results }));
  assert.ok(traced.results.some(({ type }) => type === "baseMismatch"));
  assert.equal(traced.requests.filter(({ type }) => type === "reset").length, 2);
  assert.equal(traced.requests.filter(({ type }) => type === "applyChanges").length, 2);
  assert.deepEqual(errors, []);
});

test("B1: scrolling away and back during reflow keeps an edit visible after remounting", { timeout: 25_000 }, async (t) => {
  const { page } = await editor(t);
  await open(page, "remount.docx", Array.from({ length: 220 }, (_, index) => numbered(index)));
  const first = page.locator('.printed-page[data-page-number="1"] .doc-row').first();
  await caret(first);
  await page.evaluate(() => { layoutTrace.hold = true; });
  await page.keyboard.insertText("保留中");
  await page.waitForFunction(() => layoutTrace.held === 1);
  await page.locator("#open-document").focus();
  await scrollToPage(page, await pageCount(page));
  assert.equal(await first.count(), 0);
  await scrollToPage(page, 1);
  assert.match(await first.textContent(), /^保留中本文001/u);
  await page.evaluate(() => layoutTrace.release());
  await complete(page);
  assert.match(await first.textContent(), /^保留中本文001/u);
});

test("B1: scrolling beyond the render window keeps a Japanese composition active", { timeout: 25_000 }, async (t) => {
  const { page, errors } = await editor(t);
  await open(page, "ime-scroll.docx", Array.from({ length: 220 }, (_, index) => numbered(index)));
  const first = page.locator('.printed-page[data-page-number="1"] .doc-row').first();
  await caret(first);
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "にほんご", selectionStart: 4, selectionEnd: 4 });
  await page.evaluate(() => { window.activeImeRow = document.activeElement; });
  const last = await scrollToPage(page, await pageCount(page));
  assert.match(await last.textContent(), /本文220/u);
  assert.equal(await page.evaluate(() =>
    activeImeRow.isConnected && activeImeRow === document.activeElement && compositionEnds === 0), true);
  await cdp.send("Input.imeSetComposition", { text: "日本語", selectionStart: 3, selectionEnd: 3 });
  await cdp.send("Input.insertText", { text: "日本語" });
  await complete(page);
  assert.match(await first.textContent(), /^日本語本文001/u);
  assert.equal(await page.evaluate(() => compositionEnds), 1);
  assert.deepEqual(errors, []);
});
