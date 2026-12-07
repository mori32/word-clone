import assert from "node:assert/strict";
import { mkdtemp, readFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, unzipSync } from "fflate";
import { chromium } from "playwright";
import { run, serveEditor } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

const ready = 'main[data-state="ready"]';
const complete = '#pages[data-layout="complete"]';

test("C6 Chrome: restarts offline in the same profile and opens, edits, reviews and downloads a local DOCX", { timeout: 45_000 }, async (t) => {
  const { url, requests } = await serveEditor(t);
  const profile = await mkdtemp(join(run, "c6-profile-"));
  const downloadsPath = await mkdtemp(join(run, "c6-downloads-"));
  const launch = (offline = false) => chromium.launchPersistentContext(profile, { channel: "chrome", offline, downloadsPath });
  const seed = { name: "オフライン試験.docx", mimeType: docType, buffer: Buffer.from(fixture(paragraph("オフラインで編集する。"))) };
  let context = await launch();
  try {
    let page = context.pages()[0];
    await page.goto(url);
    await page.locator(ready).waitFor();
    await page.waitForFunction(() => Boolean(navigator.serviceWorker.controller));
    await page.locator("#document-file").setInputFiles(seed);
    await page.locator(complete).waitFor();
    await page.getByRole("tab", { name: "校閲" }).click();
    await page.locator("#open-review").click();
    await page.getByLabel("作成者名").fill("オフライン担当");
    await context.close();

    const requestCount = requests.length;
    context = await launch(true);
    page = context.pages()[0];
    await page.goto(url);
    await page.locator(ready).waitFor();
    assert.equal(await page.locator("#document-name").isHidden(), true);
    assert.equal(await page.locator(".doc-row").count(), 0);
    await page.locator("#document-file").setInputFiles(seed);
    await page.locator(complete).waitFor();
    await page.getByRole("tab", { name: "校閲" }).click();
    await page.locator("#open-review").click();
    assert.equal(await page.getByLabel("作成者名").inputValue(), "オフライン担当");
    await page.locator(".doc-row").first().click();
    await page.keyboard.press("End");
    await page.keyboard.insertText("追記");
    await page.locator(complete).waitFor();
    await page.keyboard.press("Control+a");
    await page.getByRole("button", { name: "コメントを追加", exact: true }).click();
    await page.getByLabel("コメント本文").fill("通信なしで確認");
    await page.getByRole("button", { name: "追加", exact: true }).click();
    await page.locator("#review-records").getByText(/オフライン担当.*通信なしで確認/u).waitFor();

    const waiting = page.waitForEvent("download");
    await page.locator("#save-document").click();
    const download = await waiting;
    assert.equal(await download.failure(), null);
    const archive = unzipSync(await readFile(await download.path()));
    assert.match(strFromU8(archive["word/document.xml"]), /追記/u);
    assert.match(strFromU8(archive["word/editor-comments.xml"]), /通信なしで確認/u);
    assert.equal(requests.length, requestCount);
    const stored = await page.evaluate(async () => {
      const cachesEntries = [];
      for (const key of await caches.keys()) {
        const cache = await caches.open(key);
        for (const entry of await cache.keys()) cachesEntries.push(new URL(entry.url).pathname);
      }
      return { local: Object.keys(localStorage), session: Object.keys(sessionStorage), databases: await indexedDB.databases(), cachesEntries };
    });
    assert.deepEqual(stored.local, ["word-clone-review-author"]);
    assert.deepEqual(stored.session, []);
    assert.deepEqual(stored.databases, []);
    assert.ok(stored.cachesEntries.includes(new URL("wasm/word_clone_bg.wasm", url).pathname));
    assert.ok(stored.cachesEntries.every((path) => /(?:\/$|\.(?:html|wasm|js|css|txt)$)/u.test(path)));
  } finally {
    await context.close();
  }
});
