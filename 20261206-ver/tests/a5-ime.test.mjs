import assert from "node:assert/strict";
import test from "node:test";
import { startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

const sample = `<w:p><w:r><w:t>前の文</w:t></w:r>
  <w:r><w:rPr><w:b/></w:rPr><w:t>後半</w:t></w:r></w:p>`;

async function openEditor(t, body = sample, dimensions) {
  const { page, url, errors } = await startChrome(t);
  await page.addInitScript(() => {
    const nativeWorker = window.Worker;
    let held = [];
    window.layoutProbe = {
      calculations: 0,
      hold: false,
      get completed() { return held.some(({ data }) => data.done); },
      release() {
        this.hold = false;
        const ready = held;
        held = [];
        for (const { worker, data } of ready) worker.dispatchEvent(new MessageEvent("message", { data }));
      },
    };
    window.Worker = class extends nativeWorker {
      constructor(...arguments_) {
        super(...arguments_);
        this.addEventListener("message", (event) => {
          if (layoutProbe.hold && event.data.type === "pages") {
            event.stopImmediatePropagation();
            held.push({ worker: this, data: event.data });
          }
        });
      }

      postMessage(message, ...options) {
        if (message.type === "reset" || message.type === "applyChanges") layoutProbe.calculations += 1;
        super.postMessage(message, ...options);
      }
    };
    window.imeLog = [];
    for (const type of ["compositionstart", "compositionupdate", "compositionend", "input"]) {
      document.addEventListener(type, (event) => {
        if (!event.target.matches(".doc-row")) return;
        imeLog.push({ type, data: event.data, composing: event.isComposing, trusted: event.isTrusted });
      });
    }
  });
  await page.goto(url);
  await page.locator('main[data-state="ready"]').waitFor();
  await page.locator("#document-file").setInputFiles({
    name: "ime.docx", mimeType: docType, buffer: Buffer.from(fixture(body, dimensions)),
  });
  await waitLayout(page);
  const rows = page.locator('.doc-row[contenteditable="plaintext-only"]');
  const cdp = await page.context().newCDPSession(page);
  return { page, rows, cdp, errors };
}

async function waitLayout(page) {
  await page.locator('#pages[data-layout="complete"]').waitFor();
}

async function selectText(row, start, end = start) {
  await row.evaluate((element, { start, end }) => {
    function point(offset) {
      const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
      let current;
      while ((current = walker.nextNode())) {
        if (offset <= current.length) return [current, offset];
        offset -= current.length;
      }
      return [element, element.childNodes.length];
    }
    element.focus();
    getSelection().setBaseAndExtent(...point(start), ...point(end));
  }, { start, end });
}

async function compose(cdp, text) {
  await cdp.send("Input.imeSetComposition", { text, selectionStart: text.length, selectionEnd: text.length });
}

async function confirm(cdp, text) {
  await cdp.send("Input.insertText", { text });
}

async function calculationCount(page) {
  return page.evaluate(() => layoutProbe.calculations);
}

async function pendingLayoutFromEdit(page, row) {
  await page.evaluate(() => { layoutProbe.hold = true; });
  await selectText(row, 0);
  await page.keyboard.insertText("・");
  await page.waitForFunction(() => layoutProbe.completed);
  assert.equal(await row.textContent(), "・前の文後半");
}

test("A5 Chrome: candidate updates stay provisional and confirmation edits the model once", { timeout: 25_000 }, async (t) => {
  const { page, rows, cdp, errors } = await openEditor(t);
  const row = rows.first();
  const calculations = await calculationCount(page);
  await selectText(row, 1, 3);
  await compose(cdp, "にほん");
  assert.equal(await row.textContent(), "前にほん後半");
  await compose(cdp, "日本");
  assert.equal(await row.textContent(), "前日本後半");
  assert.equal(await calculationCount(page), calculations);

  await confirm(cdp, "日本");
  await waitLayout(page);
  assert.equal(await row.textContent(), "前日本後半");
  assert.equal(await calculationCount(page), calculations + 1);
  assert.equal(await row.locator("span").last().evaluate((span) => getComputedStyle(span).fontWeight), "700");
  const events = await page.evaluate(() => imeLog);
  assert.equal(events.filter(({ type }) => type === "compositionend").length, 1);
  assert.ok(events.some(({ type, composing, trusted }) => type === "input" && composing && trusted));
  assert.equal(await row.evaluate((element) => element === document.activeElement), true);
  await page.keyboard.insertText("・");
  await waitLayout(page);
  assert.equal(await row.textContent(), "前日本・後半");
  assert.deepEqual(errors, []);
});

test("A5 Chrome: cancelling restores the original selected characters and selection", { timeout: 25_000 }, async (t) => {
  const { page, rows, cdp, errors } = await openEditor(t);
  const row = rows.first();
  const calculations = await calculationCount(page);
  await selectText(row, 1, 3);
  await compose(cdp, "きゃんせる");
  assert.equal(await row.textContent(), "前きゃんせる後半");
  await compose(cdp, "");
  assert.equal(await row.textContent(), "前の文後半");
  assert.equal(await page.evaluate(() => getSelection().toString()), "の文");
  assert.equal(await calculationCount(page), calculations);
  await page.keyboard.insertText("確定");
  await waitLayout(page);
  assert.equal(await row.textContent(), "前確定後半");
  assert.equal(await calculationCount(page), calculations + 1);
  assert.deepEqual(errors, []);
});

test("A5 Chrome: a Worker result arriving mid-composition keeps the editable node and candidate active", { timeout: 25_000 }, async (t) => {
  const { page, rows, cdp, errors } = await openEditor(t);
  const row = rows.first();
  await pendingLayoutFromEdit(page, row);
  const calculations = await calculationCount(page);
  await selectText(row, 1);
  await compose(cdp, "こうほ");
  await page.evaluate(() => {
    window.composingRow = document.activeElement;
    layoutProbe.release();
  });
  assert.equal(await row.textContent(), "・こうほ前の文後半");
  assert.equal(await page.locator("#pages").getAttribute("data-layout"), "pending");
  assert.equal(await page.evaluate(() => composingRow.isConnected && composingRow === document.activeElement), true);
  assert.equal(await page.evaluate(() => imeLog.filter(({ type }) => type === "compositionend").length), 0);

  await compose(cdp, "候補");
  assert.equal(await row.textContent(), "・候補前の文後半");
  await confirm(cdp, "候補");
  await waitLayout(page);
  assert.equal(await row.textContent(), "・候補前の文後半");
  assert.equal(await calculationCount(page), calculations + 1);
  assert.equal(await page.evaluate(() => composingRow.isConnected), false);
  assert.deepEqual(errors, []);
});

test("A5 Chrome: a deferred Worker result is applied after cancellation without recording an edit", { timeout: 25_000 }, async (t) => {
  const { page, rows, cdp } = await openEditor(t);
  const row = rows.first();
  await pendingLayoutFromEdit(page, row);
  const calculations = await calculationCount(page);
  await selectText(row, 2, 4);
  await compose(cdp, "とりけし");
  await page.evaluate(() => {
    window.composingRow = document.activeElement;
    layoutProbe.release();
  });
  assert.equal(await page.evaluate(() => composingRow.isConnected), true);
  await compose(cdp, "");
  await waitLayout(page);
  assert.equal(await page.evaluate(() => composingRow.isConnected), false);
  assert.equal(await row.textContent(), "・前の文後半");
  assert.equal(await page.evaluate(() => getSelection().toString()), "の文");
  assert.equal(await calculationCount(page), calculations);
});

test("A5 Chrome: confirms Japanese text in a wrapped row at its position in the paragraph", { timeout: 25_000 }, async (t) => {
  const text = "前😀あいうえおかきくけこさしすせそ。".repeat(5);
  const { page, rows, cdp } = await openEditor(t, paragraph(text), { width: 2700 });
  const before = await rows.allTextContents();
  assert.ok(before.length >= 3);
  await selectText(rows.nth(1), 0);
  await compose(cdp, "にほんご");
  await confirm(cdp, "日本語");
  await waitLayout(page);
  const offset = before[0].length;
  assert.equal((await rows.allTextContents()).join(""), text.slice(0, offset) + "日本語" + text.slice(offset));
});

test("A5 Chrome: confirms text in an empty paragraph", { timeout: 25_000 }, async (t) => {
  const { page, rows, cdp } = await openEditor(t, "<w:p/>");
  const row = rows.first();
  await row.click();
  await compose(cdp, "から");
  await confirm(cdp, "空欄");
  await waitLayout(page);
  assert.equal(await row.textContent(), "空欄");
});

test("A5 Chrome: subsequent edits use current paragraph offsets while pagination is pending", { timeout: 25_000 }, async (t) => {
  const text = "資料室で大型の地図を広げて記録を確認する。".repeat(4);
  const { page, rows, cdp } = await openEditor(t, paragraph(text), { width: 3000 });
  const before = await rows.allTextContents();
  assert.ok(before.length >= 3);
  await page.evaluate(() => { layoutProbe.hold = true; });
  await selectText(rows.first(), 0, before[0].length);
  await page.keyboard.press("Backspace");
  assert.equal(await rows.first().textContent(), "");
  await page.keyboard.insertText("新");
  assert.equal(await rows.first().textContent(), "新");
  await selectText(rows.nth(1), 0);
  await compose(cdp, "にほん");
  await confirm(cdp, "日本");
  await page.evaluate(() => layoutProbe.release());
  await waitLayout(page);
  assert.equal((await rows.allTextContents()).join(""), "新日本" + text.slice(before[0].length));
});
