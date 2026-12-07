import assert from "node:assert/strict";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

const complete = '#pages[data-layout="complete"]';
const timeout = 35_000;

function wordInput() {
  const pkg = unzipSync(fixture(paragraph("前日本後")));
  pkg["[Content_Types].xml"] = strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  return zipSync(pkg);
}

async function open(t, bytes = wordInput()) {
  const directory = await mkdtemp(join(run, "c3-chrome-"));
  const app = await startChrome(t, { downloadsPath: directory });
  await app.page.goto(app.url);
  await app.page.locator('main[data-state="ready"]').waitFor();
  await load(app.page, bytes, "C3.docx");
  await app.page.getByRole("tab", { name: "校閲" }).click();
  await app.page.locator("#open-review").click();
  await app.page.getByLabel("作成者名").fill("作成者A");
  return { ...app, directory };
}

async function load(page, bytes, name) {
  await page.locator("#document-file").setInputFiles({ name, mimeType: docType, buffer: Buffer.from(bytes) });
  await page.locator("#document-name").filter({ hasText: name }).waitFor();
  await page.locator(complete).waitFor();
}

async function chooseText(page) {
  await page.locator(".doc-row").first().evaluate((row) => {
    row.focus();
    const text = row.querySelector("span").firstChild;
    getSelection().setBaseAndExtent(text, 1, text, 3);
  });
}

async function save(page) {
  const pending = page.waitForEvent("download");
  await page.getByRole("button", { name: "保存", exact: true }).click();
  return readFile(await (await pending).path());
}

test("C3 Chrome: saves a comment and reply with the names from their creation and reloads them", { timeout }, async (t) => {
  const { page, errors, directory } = await open(t);
  await chooseText(page);
  await page.getByRole("button", { name: "コメントを追加", exact: true }).click();
  await page.getByLabel("コメント本文").fill("元コメント");
  await page.getByRole("button", { name: "追加", exact: true }).click();
  await page.locator("#review-records").getByText(/作成者A.*元コメント/u).waitFor();
  await page.getByLabel("作成者名").fill("作成者B");
  await page.getByRole("button", { name: "返信", exact: true }).click();
  await page.getByLabel("コメント本文").fill("確認しました");
  await page.getByRole("button", { name: "追加", exact: true }).click();
  await page.locator("#review-records").getByText(/作成者B.*確認しました/u).waitFor();
  await page.locator(complete).waitFor();
  const bytes = await save(page);
  const pkg = unzipSync(bytes);
  const body = strFromU8(pkg["word/document.xml"]);
  assert.match(body, /<w:commentRangeStart w:id="0"\/><w:commentRangeStart w:id="1"\/><w:r><w:t[^>]*>日本<\/w:t><\/w:r><w:commentRangeEnd w:id="0"\/><w:commentRangeEnd w:id="1"\/>/u);
  assert.match(strFromU8(pkg["word/editor-comments.xml"]), /w:author="作成者A"/u);
  assert.match(strFromU8(pkg["word/editor-comments.xml"]), /w:author="作成者B"/u);
  assert.match(strFromU8(pkg["word/editor-commentsExtended.xml"]), /w15:paraIdParent="43000000"/u);
  await load(page, bytes, "コメントあり.docx");
  assert.match(await page.locator("#review-records").textContent(), /作成者A.*元コメント.*作成者B.*確認しました/u);
  await writeFile(join(directory, "comments.docx"), bytes, { flag: "wx" });
  assert.deepEqual(errors, []);
  t.diagnostic(directory);
});

test("C3 Chrome: saves tracked insertion and deletion and applies reject/accept after reopening", { timeout }, async (t) => {
  const { page, errors, directory } = await open(t);
  await page.getByLabel("変更の記録").check();
  await chooseText(page);
  await page.keyboard.insertText("東京");
  await page.locator("#review-records").getByText(/削除.*日本/u).waitFor();
  await page.locator("#review-records").getByText(/挿入.*東京/u).waitFor();
  await page.locator(complete).waitFor();
  assert.equal(await page.locator(".doc-row").first().textContent(), "前東京後");
  const bytes = await save(page);
  const body = strFromU8(unzipSync(bytes)["word/document.xml"]);
  assert.match(body, /<w:del .*?w:author="作成者A".*?<w:delText[^>]*>日本<\/w:delText>/u);
  assert.match(body, /<w:ins .*?w:author="作成者A".*?<w:t>東京<\/w:t>/u);
  await load(page, bytes, "履歴あり.docx");
  await page.locator("#review-records li").filter({ hasText: "東京" }).getByRole("button", { name: "却下" }).click();
  await page.locator(complete).waitFor();
  await page.locator("#review-records li").filter({ hasText: "日本" }).getByRole("button", { name: "承認" }).click();
  await page.locator(complete).waitFor();
  assert.equal(await page.locator(".doc-row").first().textContent(), "前後");
  assert.doesNotMatch(strFromU8(unzipSync(await save(page))["word/document.xml"]), /<w:(?:ins|del)\b/u);
  await writeFile(join(directory, "tracked.docx"), bytes, { flag: "wx" });
  assert.deepEqual(errors, []);
  t.diagnostic(directory);
});
