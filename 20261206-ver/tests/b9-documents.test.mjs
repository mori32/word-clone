import assert from "node:assert/strict";
import { mkdtemp, readFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, unzipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

const timeout = 30_000;
const complete = '#pages[data-layout="complete"]';
const unsaved = '#unsaved-dialog[open]';

async function start(t, options) {
  const downloadsPath = await mkdtemp(join(run, "b9-chrome-"));
  const app = await startChrome(t, { ...options, downloadsPath });
  await app.page.goto(app.url);
  await app.page.locator('main[data-state="ready"]').waitFor();
  return app;
}

async function chooseFile(page, name, content = fixture(paragraph(name))) {
  await page.locator("#document-file").setInputFiles({ name, mimeType: docType, buffer: Buffer.from(content) });
}

async function active(page, name) {
  await page.locator("#document-name").getByText(name, { exact: true }).waitFor();
  await page.locator(complete).waitFor();
}

async function append(page, value) {
  await page.locator(".doc-row").first().click();
  await page.keyboard.press("End");
  await page.keyboard.insertText(value);
  await page.locator(complete).waitFor();
}

async function choice(page, label) {
  await page.locator(unsaved).getByRole("button", { name: label, exact: true }).click();
  await page.locator(unsaved).waitFor({ state: "hidden" });
}

test("B9 Chrome: names, edits, downloads and reopens a new DOCX", { timeout }, async (t) => {
  const { page, errors, external } = await start(t);
  await page.getByRole("button", { name: "新規文書", exact: true }).click();
  await page.getByLabel("文書名").fill("試作原稿");
  await page.getByRole("button", { name: "作成", exact: true }).click();
  await active(page, "試作原稿.docx");
  assert.equal(await page.locator("main").getAttribute("data-unsaved"), "true");
  await append(page, "新規の本文");
  const pending = page.waitForEvent("download");
  await page.getByRole("button", { name: "保存", exact: true }).click();
  const result = await pending;
  const bytes = await readFile(await result.path());
  assert.equal(result.suggestedFilename(), "試作原稿.docx");
  assert.match(strFromU8(unzipSync(bytes)["word/document.xml"]), /新規の本文/u);
  assert.equal(await page.locator("main").getAttribute("data-unsaved"), "false");
  await chooseFile(page, "再読込.docx", bytes);
  await active(page, "再読込.docx");
  assert.equal(await page.locator(".doc-row").first().textContent(), "新規の本文");
  assert.equal(await page.getByRole("button", {name: "元に戻す"}).isEnabled(), false);
  assert.deepEqual(errors, []);
  assert.deepEqual(external, []);
});

test("B9 Chrome: cancel and failed discard keep the document and Undo history; discard can be retried", { timeout }, async (t) => {
  const { page } = await start(t);
  await chooseFile(page, "現在.docx");
  await active(page, "現在.docx");
  await append(page, "追記");
  await chooseFile(page, "次.docx");
  await choice(page, "キャンセル");
  await page.locator("#open-document:not([disabled])").waitFor();
  assert.equal(await page.locator(".doc-row").first().textContent(), "現在.docx追記");
  await chooseFile(page, "破損.docx", new Uint8Array([1, 2, 3]));
  await choice(page, "変更を破棄して開く");
  await page.getByText("DOCXを読み込めませんでした。ファイルを確認してください。").waitFor();
  assert.equal(await page.locator("main").getAttribute("data-unsaved"), "true");
  assert.equal(await page.getByRole("button", {name: "元に戻す"}).isEnabled(), true);
  await chooseFile(page, "次.docx");
  await choice(page, "変更を破棄して開く");
  await active(page, "次.docx");
  assert.equal(await page.locator("main").getAttribute("data-unsaved"), "false");
});

test("B9 Chrome: download-and-open can retry a failed save before switching", { timeout }, async (t) => {
  const { page } = await start(t, { unavailableOnce: "save-worker.js" });
  await chooseFile(page, "元.docx");
  await active(page, "元.docx");
  await append(page, "変更");
  await chooseFile(page, "次.docx");
  await choice(page, "ダウンロードして開く");
  await page.locator('main[data-save-state="error"]').waitFor();
  assert.equal(await page.locator("#document-name").textContent(), "元.docx");
  assert.equal(await page.locator(".doc-row").first().textContent(), "元.docx変更");
  assert.equal(await page.locator("main").getAttribute("data-unsaved"), "true");
  await chooseFile(page, "次.docx");
  const waiting = page.waitForEvent("download");
  await choice(page, "ダウンロードして開く");
  const result = await waiting;
  assert.equal(result.suggestedFilename(), "元.docx");
  assert.match(strFromU8(unzipSync(await readFile(await result.path()))["word/document.xml"]), /元\.docx変更/u);
  await active(page, "次.docx");
});

test("B9 Chrome: canceled beforeunload retains dirty edits; Undo to the saved revision removes the prompt", { timeout }, async (t) => {
  const { page, url } = await start(t);
  await chooseFile(page, "確認.docx");
  await active(page, "確認.docx");
  await append(page, "入力");
  const seen = [];
  page.on("dialog", (dialog) => { seen.push(dialog.type()); });
  const pending = page.waitForEvent("dialog");
  const cdp = await page.context().newCDPSession(page);
  const reload = cdp.send("Page.reload");
  await (await pending).dismiss();
  await reload;
  assert.deepEqual(seen, ["beforeunload"]);
  assert.equal(await page.locator(".doc-row").first().textContent(), "確認.docx入力");
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  await page.locator(complete).waitFor();
  assert.equal(await page.locator("main").getAttribute("data-unsaved"), "false");
  page.on("dialog", (dialog) => dialog.dismiss());
  await page.goto(url + "?reload=2");
  await page.locator('main[data-state="ready"]').waitFor();
  assert.deepEqual(seen, ["beforeunload"]);
});
