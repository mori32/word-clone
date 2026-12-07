import assert from "node:assert/strict";
import { mkdtemp, readFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

const complete = '#pages[data-layout="complete"]';
const tabs = ["ファイル", "ホーム", "挿入", "デザイン", "レイアウト", "参照設定", "差し込み文書", "校閲", "表示", "ヘルプ"];
const tab = (page, name) => page.getByRole("tab", { name, exact: true });

async function start(t) {
  const { page, url, errors } = await startChrome(t);
  await page.goto(url);
  await page.locator('main[data-state="ready"]').waitFor();
  t.after(() => assert.deepEqual(errors, []));
  return page;
}

async function load(page, body) {
  await page.locator("#document-file").setInputFiles({ name: "リボン.docx", mimeType: docType, buffer: Buffer.from(fixture(body)) });
  await page.locator(complete).waitFor();
}

test("Ribbon shows Word's main tab order and keeps unimplemented commands disabled", { timeout: 25_000 }, async (t) => {
  const page = await start(t);
  await load(page, paragraph("リボンから文書を編集します。"));
  assert.deepEqual(await page.getByRole("tab").allTextContents(), tabs);
  assert.equal(await tab(page, "ホーム").getAttribute("aria-selected"), "true");
  const home = page.getByRole("tabpanel", { name: "ホーム" });
  assert.ok(await home.getByRole("group", { name: "フォント", exact: true }).isVisible());
  assert.ok(await home.getByRole("button", { name: "貼り付け", exact: true }).isDisabled());
  assert.ok(await home.getByRole("button", { name: "下線", exact: true }).isDisabled());
  for (const [name, command] of [["デザイン", "テーマ"], ["差し込み文書", "差し込み印刷"], ["表示", "ズーム"]]) {
    await tab(page, name).click();
    assert.ok(await page.getByRole("tabpanel", { name }).getByRole("button", { name: command, exact: true }).isDisabled());
    assert.equal(await page.getByRole("tabpanel").count(), 1);
  }
  await tab(page, "ホーム").click();
  const evidence = await mkdtemp(join(run, "ribbon-chrome-"));
  await page.screenshot({ path: join(evidence, "ribbon-home.png") });
  t.diagnostic(evidence);
});

test("Ribbon keyboard navigation, collapse, and scrolling work at a narrow width", { timeout: 25_000 }, async (t) => {
  const page = await start(t);
  await page.setViewportSize({ width: 470, height: 690 });
  await tab(page, "ホーム").focus();
  await page.keyboard.press("ArrowRight");
  assert.equal(await page.locator(":focus").getAttribute("id"), "tab-insert");
  assert.equal(await tab(page, "ホーム").getAttribute("aria-selected"), "true");
  await page.keyboard.press("Enter");
  assert.ok(await page.getByRole("tabpanel", { name: "挿入" }).isVisible());
  await page.keyboard.press("End");
  await page.keyboard.press("Space");
  assert.ok(await page.getByRole("tabpanel", { name: "ヘルプ" }).isVisible());
  const toggle = page.locator("#ribbon-toggle");
  await toggle.click();
  assert.equal(await toggle.getAttribute("aria-expanded"), "false");
  assert.equal(await page.getByRole("tabpanel").count(), 0);
  await tab(page, "表示").click();
  assert.ok(await page.getByRole("tabpanel", { name: "表示" }).isVisible());
  assert.equal(await toggle.getAttribute("aria-expanded"), "true");
  assert.ok(await page.getByRole("tablist").evaluate((list) => list.scrollWidth > list.clientWidth && list.scrollLeft > 0));
});

test("Ribbon file actions use the editor's normal DOCX save and reopen flow", { timeout: 25_000 }, async (t) => {
  const page = await start(t);
  await tab(page, "ファイル").click();
  const file = page.getByRole("tabpanel", { name: "ファイル" });
  const save = file.getByRole("button", { name: "DOCXを保存" });
  assert.ok(await save.isDisabled());
  await file.getByRole("button", { name: "空白の文書" }).click();
  await page.getByRole("button", { name: "作成", exact: true }).click();
  await page.locator(complete).waitFor();
  await page.locator(".doc-row").first().click();
  await page.keyboard.insertText("ファイルタブから保存");
  const downloading = page.waitForEvent("download");
  await save.click();
  const download = await downloading;
  assert.equal(await download.failure(), null);
  const selecting = page.waitForEvent("filechooser");
  await file.getByRole("button", { name: "端末から開く" }).click();
  await (await selecting).setFiles({ name: "リボン保存後.docx", mimeType: docType, buffer: await readFile(await download.path()) });
  await page.locator("#document-name").filter({ hasText: "リボン保存後.docx" }).waitFor();
  await page.locator(complete).waitFor();
  assert.equal(await page.locator(".doc-row").first().textContent(), "ファイルタブから保存");
});

test("Ribbon preserves document selection, shows the selected table's commands and opens scoped settings", { timeout: 25_000 }, async (t) => {
  const page = await start(t);
  await load(page, paragraph("本文先頭") + '<w:tbl><w:tr><w:tc>' + paragraph("表セル") + '</w:tc></w:tr></w:tbl>');
  const contextTab = tab(page, "テーブル レイアウト");
  const row = page.getByText("本文先頭", { exact: true });
  await row.click();
  await contextTab.waitFor({ state: "hidden" });
  await row.evaluate((span) => getSelection().setBaseAndExtent(span.firstChild, 0, span.firstChild, 2));
  await tab(page, "参照設定").click();
  await page.getByRole("button", { name: "脚注", exact: true }).click();
  const dialog = page.getByRole("dialog", { name: "脚注" });
  assert.deepEqual(await dialog.getByRole("group").allTextContents(), [await dialog.locator('[data-settings-group="note"]').textContent()]);
  await dialog.getByRole("button", { name: "閉じる", exact: true }).click();
  await tab(page, "ホーム").click();
  await page.getByRole("button", { name: "太字", exact: true }).click();
  await page.locator(complete).waitFor();
  const selected = page.getByText("本文", { exact: true });
  assert.equal(await selected.evaluate((span) => getComputedStyle(span).fontWeight), "700");
  await page.getByText("表セル", { exact: true }).click();
  await tab(page, "テーブル デザイン").click();
  assert.ok(await page.getByRole("button", { name: "表のスタイル" }).isDisabled());
  await contextTab.click();
  assert.ok(await page.getByRole("button", { name: "セルを編集" }).isEnabled());
  await selected.click();
  await contextTab.waitFor({ state: "hidden" });
  assert.equal(await tab(page, "ホーム").getAttribute("aria-selected"), "true");
});
