import assert from "node:assert/strict";
import { mkdtemp, readFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, unzipSync } from "fflate";
import { compileSearch, replacementText } from "../app/search-pattern.js";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

test("C5 model: retains the source offsets of full-width, half-width and voiced kana matches", () => {
  const find = compileSearch("ガABC", { ignoreWidth: true, ignoreCase: true });
  const text = "😀ｶﾞＡｂＣ ガabc";
  assert.deepEqual([...find(text)].map(({ start, end, original }) => [start, end, original]),
    [[2, 7, "ｶﾞＡｂＣ"], [8, 12, "ガabc"]]);
});

test("C5 model: supports Word wildcard boundaries, sets, repetition, captures and escapes", () => {
  const find = compileSearch("<(売上)([0-9]{2})>", { wildcards: true });
  const [match] = find("前 売上12 売上123 後");
  assert.equal(match.original, "売上12");
  assert.equal(replacementText("\\2-\\1", match), "12-売上");
  assert.deepEqual([...compileSearch("[!0-9]\\?", { wildcards: true })("A? 2? B?")].map(({ original }) => original), ["A?", "B?"]);
  assert.throws(() => compileSearch("[", { wildcards: true }), SyntaxError);
});

test("C5 Chrome: includes width and case variants and replaces wildcard groups in one undo", { timeout: 35_000 }, async (t) => {
  const downloadsPath = await mkdtemp(join(run, "c5-chrome-"));
  const { page, url, errors } = await startChrome(t, { downloadsPath });
  await page.goto(url);
  await page.locator('main[data-state="ready"]').waitFor();
  const mixed = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>商品</w:t></w:r><w:r><w:t>12</w:t></w:r></w:p>';
  const body = fixture(paragraph("ABC abc ＡＢＣ") + mixed + mixed);
  await page.locator("#document-file").setInputFiles({ name: "C5.docx", mimeType: docType, buffer: Buffer.from(body) });
  await page.locator('#pages[data-layout="complete"]').waitFor();
  await page.keyboard.press("Control+h");
  await page.getByText("検索オプション", { exact: true }).click();
  await page.locator("#search-query").fill("ABC");
  assert.equal(await page.locator("#search-count").textContent(), "1 / 1 件");
  await page.locator("#search-ignore-width").check();
  assert.equal(await page.locator("#search-count").textContent(), "1 / 2 件");
  await page.locator("#search-ignore-case").check();
  assert.equal(await page.locator("#search-count").textContent(), "1 / 3 件");
  await page.locator("#search-wildcards").check();
  await page.locator("#search-query").fill("(");
  assert.equal(await page.locator("#search-count").textContent(), "検索パターンを確認してください");
  await page.locator("#search-query").fill("(商品)([0-9]{2})");
  assert.equal(await page.locator("#search-count").textContent(), "1 / 2 件");
  await page.locator("#replace-value").fill("品番\\2");
  await page.locator("#replace-all").click();
  await page.locator('#pages[data-layout="complete"]').waitFor();
  assert.deepEqual(await page.locator(".doc-row").allTextContents(), ["ABC abc ＡＢＣ", "品番12", "品番12"]);
  const download = page.waitForEvent("download");
  await page.getByRole("button", {name: "保存", exact: true }).click();
  const xml = strFromU8(unzipSync(await readFile(await (await download).path()))["word/document.xml"]);
  assert.equal((xml.match(/<w:b\/><\/w:rPr><w:t>品番<\/w:t>/gu) ?? []).length, 2);
  assert.equal(await page.getByText("12", { exact: true }).first().evaluate((element) => getComputedStyle(element).fontWeight), "400");
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  await page.locator('#pages[data-layout="complete"]').waitFor();
  assert.equal(await page.locator("#search-count").textContent(), "1 / 2 件");
  assert.deepEqual(errors, []);
});
