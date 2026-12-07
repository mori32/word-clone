import assert from "node:assert/strict";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

const complete = '#pages[data-layout="complete"]';
const timeout = 35_000;
const dialog = "#settings-dialog";
const w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

function input(body, styles) {
  const pkg = unzipSync(fixture(body, { width: 11000, height: 16000, margin: 1200 }));
  pkg["[Content_Types].xml"] = strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    (styles ? '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' : '') + '</Types>');
  if (styles) {
    pkg["word/styles.xml"] = strToU8(styles);
    pkg["word/_rels/document.xml.rels"] = strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="style" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  }
  return zipSync(pkg);
}

async function open(t, bytes) {
  const directory = await mkdtemp(join(run, "c4-chrome-"));
  const app = await startChrome(t, { downloadsPath: directory });
  await app.page.goto(app.url);
  await app.page.locator('main[data-state="ready"]').waitFor();
  await app.page.locator("#document-file").setInputFiles({ name: "C4.docx", mimeType: docType, buffer: Buffer.from(bytes) });
  await app.page.locator(complete).waitFor();
  return { ...app, directory };
}

async function openSettings(page) {
  await page.getByRole("tab", { name: "レイアウト", exact: true }).click();
  await page.locator("#open-settings").click();
}

async function apply(page, label) {
  const previous = Number(await page.locator(complete).getAttribute("data-layout-version"));
  await page.locator(dialog).getByRole("button", { name: label, exact: true }).click();
  await page.waitForFunction((version) => Number(document.querySelector('#pages[data-layout="complete"]')?.dataset.layoutVersion) > version, previous);
}

async function save(page) {
  const pending = page.waitForEvent("download");
  await page.getByRole("button", { name: "保存", exact: true }).click();
  return readFile(await (await pending).path());
}

test("C4 Chrome: changes a style definition while a direct run size continues to override it", { timeout }, async (t) => {
  const styles = `<w:styles xmlns:w="${w}"><w:style w:type="paragraph" w:styleId="Base"><w:name w:val="Base"/>` +
    '<w:rPr><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Derived"><w:name w:val="Derived"/>' +
    '<w:basedOn w:val="Base"/></w:style></w:styles>';
  const body = '<w:p><w:pPr><w:pStyle w:val="Derived"/></w:pPr><w:r><w:t>継承</w:t></w:r>' +
    '<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>個別指定</w:t></w:r></w:p>';
  const { page, errors } = await open(t, input(body, styles));
  await openSettings(page);
  await page.locator("#settings-style").selectOption("Base");
  await page.getByLabel("文字サイズ (pt)").fill("18");
  await apply(page, "スタイルを更新");
  assert.deepEqual(await page.locator(".doc-row span").evaluateAll((spans) => spans.map((span) => getComputedStyle(span).fontSize)),
    ["24px", "13.3333px"]);
  const pkg = unzipSync(await save(page));
  assert.match(strFromU8(pkg["word/styles.xml"]), /<w:sz w:val="36"/u);
  assert.match(strFromU8(pkg["word/document.xml"]), /<w:sz w:val="20"/u);
  assert.deepEqual(errors, []);
});

test("C4 Chrome: changes one section and paragraph pagination and preserves the settings in DOCX", { timeout }, async (t) => {
  const boundary = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr><w:r><w:t>第一節</w:t></w:r></w:p>';
  const { page, directory, errors } = await open(t, input(boundary + paragraph("第二節の冒頭") + paragraph("次段落")));
  await page.getByText("第二節の冒頭", { exact: true }).click();
  await openSettings(page);
  await page.locator('[data-section="width"]').fill("680");
  await page.locator('[data-section="height"]').fill("540");
  await page.locator('[data-section="left"]').fill("55");
  await apply(page, "用紙設定を更新");
  await page.getByText("第二節の冒頭", { exact: true }).click();
  await openSettings(page);
  await page.locator('[data-paragraph="keepWithNext"]').check();
  await page.locator('[data-paragraph="keepLines"]').check();
  await apply(page, "段落設定を更新");
  const docx = await save(page);
  const body = strFromU8(unzipSync(docx)["word/document.xml"]);
  assert.match(body, /<w:pgSz w:w="11906" w:h="16838"\/>/u);
  assert.match(body, /<w:pgSz w:w="13600" w:h="10800" w:orient="landscape"/u);
  assert.match(body, /w:left="1100"/u);
  assert.match(body, /<w:keepNext w:val="1"\/><w:keepLines w:val="1"\/>/u);
  await writeFile(join(directory, "section-settings.docx"), docx, { flag: "wx" });
  assert.deepEqual(errors, []);
});

test("C4 Chrome: edits header and footer fields, then adds and edits a footnote", { timeout }, async (t) => {
  const { page, directory, errors } = await open(t, input(paragraph("注記参照")));
  await openSettings(page);
  await page.getByLabel("ヘッダー本文").fill("管理台帳");
  await apply(page, "ヘッダーを更新");
  await openSettings(page);
  await page.getByLabel("フッター本文").fill("{PAGE} / {NUMPAGES}");
  await apply(page, "フッターを更新");
  assert.equal(await page.locator(".doc-header").textContent(), "管理台帳");
  assert.equal(await page.locator(".doc-footer").textContent(), "1 / 1");
  await page.getByText("注記参照", { exact: true }).click();
  await page.keyboard.press("End");
  await openSettings(page);
  await page.getByLabel("脚注本文").fill("脚注の本文");
  await apply(page, "脚注を保存");
  assert.equal(await page.locator(".doc-note-row").textContent(), "脚注の本文");
  await openSettings(page);
  await page.locator("#settings-note").selectOption("1");
  await page.getByLabel("脚注本文").fill("更新した脚注");
  await apply(page, "脚注を保存");
  assert.equal(await page.locator(".doc-note-row").textContent(), "更新した脚注");
  const bytes = await save(page);
  const pkg = unzipSync(bytes);
  assert.match(strFromU8(pkg["word/editor-footnotes.xml"]), /更新した脚注/u);
  assert.match(strFromU8(pkg["word/editor-footer-1.xml"]), /w:instr="NUMPAGES"/u);
  assert.match(strFromU8(pkg["word/editor-header-1.xml"]), /管理台帳/u);
  await writeFile(join(directory, "header-footer-note.docx"), bytes, { flag: "wx" });
  assert.deepEqual(errors, []);
  t.diagnostic(directory);
});
