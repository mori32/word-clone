import assert from "node:assert/strict";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

const timeout = 35_000;
const complete = '#pages[data-layout="complete"]';
const printed = ".printed-page";

async function open(t, bytes) {
  const output = await mkdtemp(join(run, "b5-chrome-"));
  const { page, url, errors } = await startChrome(t, { downloadsPath: output });
  await page.goto(url);
  await page.locator('main[data-state="ready"]').waitFor();
  await page.locator("#document-file").setInputFiles({ name: "B5.docx", mimeType: docType, buffer: Buffer.from(bytes) });
  await page.locator(complete).waitFor();
  return { page, errors, output };
}

function lines(text, properties = "") {
  return `<w:p><w:pPr>${properties}<w:spacing w:line="300" w:lineRule="exact" w:after="0"/></w:pPr><w:r>` +
    text.map((value) => `<w:t>${value}</w:t>`).join("<w:br/>") + "</w:r></w:p>";
}

const geometry = { width: 6000, height: 2100, margin: 300 };

async function visibleText(page) {
  return page.locator(printed).evaluateAll((pages) => pages.map((item) =>
    [...item.querySelectorAll(".doc-row")].map((row) => row.textContent)));
}

test("B5 Chrome: a portrait section and a landscape section use different geometry and survive a saved edit", { timeout }, async (t) => {
  const firstSection = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="960" w:right="720" w:bottom="840" w:left="1080"/></w:sectPr>';
  const sample = "幅の違いを確認する本文。".repeat(12);
  const contents = unzipSync(fixture(paragraph(sample) + `<w:p><w:pPr>${firstSection}</w:pPr><w:r><w:t>縦の末尾</w:t></w:r></w:p>` +
    paragraph(sample) + paragraph("横の末尾"), { width: 16838, height: 11906, margin: 1500 }));
  const inputXml = strFromU8(contents["word/document.xml"]).replace('w:w="16838" w:h="11906"', 'w:w="16838" w:h="11906" w:orient="landscape"');
  contents["word/document.xml"] = strToU8(inputXml);
  contents["[Content_Types].xml"] = strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  const { page, output, errors } = await open(t, zipSync(contents));
  assert.equal(await page.locator(complete).getAttribute("data-page-count"), "2");
  const settings = await page.locator(printed).evaluateAll((pages) => pages.map((paper) => ({
    width: paper.clientWidth, height: paper.clientHeight, padding: getComputedStyle(paper).paddingLeft,
    offset: paper.offsetTop, rows: paper.querySelectorAll(".doc-row").length,
  })));
  assert.ok(settings[0].width < settings[0].height && settings[1].width > settings[1].height);
  assert.equal(settings[0].padding, "72px");
  assert.equal(settings[1].padding, "100px");
  assert.equal(settings[1].offset, settings[0].height + 16);
  assert.ok(settings[0].rows > settings[1].rows);

  await page.getByText("横の末尾", { exact: true }).click();
  await page.keyboard.press("End");
  await page.keyboard.insertText("変更");
  await page.locator(complete).waitFor();
  const pending = page.waitForEvent("download");
  await page.getByRole("button", { name: "保存", exact: true }).click();
  const download = await pending;
  const bytes = await readFile(await download.path());
  const doc = strFromU8(unzipSync(bytes)["word/document.xml"]);
  assert.ok(doc.includes("横の末尾変更"));
  assert.deepEqual(doc.match(/<w:sectPr>.*?<\/w:sectPr>/gsu), inputXml.match(/<w:sectPr>.*?<\/w:sectPr>/gsu));
  await writeFile(join(output, "mixed-sections.docx"), bytes, { flag: "wx" });
  assert.deepEqual(errors, []);
  t.diagnostic(output);
});

test("B5 Chrome: keep-with-next and keep-lines move fitting groups to the next page", { timeout }, async (t) => {
  const { page, errors } = await open(t, fixture(lines(["一", "二", "三", "四"]) +
    lines(["見出し"], "<w:keepNext/>") + lines(["本文先頭"]) + lines(["続き1", "続き2", "続き3", "続き4"], "<w:keepLines/>"), geometry));
  assert.deepEqual(await visibleText(page), [["一", "二", "三", "四"], ["見出し", "本文先頭"], ["続き1", "続き2", "続き3", "続き4"]]);
  assert.deepEqual(errors, []);
});

test("B5 Chrome: widow control avoids isolated rows and explicit breaks still divide one paragraph", { timeout }, async (t) => {
  const { page, errors } = await open(t, fixture(lines(["前の段落"]) + lines(["一", "二", "三", "四", "五"], "<w:widowControl/>") +
    '<w:p><w:pPr><w:pageBreakBefore/><w:keepLines/></w:pPr><w:r><w:t>改ページ直前</w:t><w:br w:type="page"/><w:t>改ページ直後</w:t></w:r></w:p>', geometry));
  assert.deepEqual(await visibleText(page), [["前の段落", "一", "二", "三"], ["四", "五"], ["改ページ直前"], ["改ページ直後"]]);
  const before = page.getByText("改ページ直前", { exact: true }).locator("..");
  const after = page.getByText("改ページ直後", { exact: true }).locator("..");
  assert.equal(await before.getAttribute("data-block-id"), await after.getAttribute("data-block-id"));
  assert.deepEqual(errors, []);
});

test("B5 Chrome: font size and kerning thresholds affect CSS and font load invalidates layout", { timeout }, async (t) => {
  const properties = (size) => `<w:rPr><w:rFonts w:ascii="B5 Delayed Font"/><w:sz w:val="${size}"/><w:kern w:val="32"/></w:rPr>`;
  const { page, errors } = await open(t, fixture(`<w:p><w:r>${properties(24)}<w:t>AVAV</w:t></w:r>` +
    `<w:r>${properties(36)}<w:t>WAVE</w:t></w:r></w:p>`, geometry));
  assert.deepEqual(await page.locator(".doc-row span").evaluateAll((spans) => spans.map((span) => {
    const style = getComputedStyle(span);
    return [style.fontSize, style.fontKerning, style.fontFamily.includes("B5 Delayed Font")];
  })), [["16px", "none", true], ["24px", "normal", true]]);
  const version = Number(await page.locator(complete).getAttribute("data-layout-version"));
  await page.evaluate(async () => {
    const font = new FontFace("B5 Delayed Font", "local('Courier New')");
    document.fonts.add(font);
    await font.load();
  });
  await page.waitForFunction((version) => {
    const pages = document.querySelector('#pages[data-layout="complete"]');
    return Number(pages?.dataset.layoutVersion) > version;
  }, version);
  assert.match(await page.locator(".doc-row").first().textContent(), /AVAVWAVE/u);
  assert.deepEqual(errors, []);
});
