import assert from "node:assert/strict";
import { mkdtemp, readFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

const w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const complete = '#pages[data-layout="complete"]';

function annotated(body, geometry, parts, refs = "") {
  const contents = unzipSync(fixture(body, geometry));
  contents["word/document.xml"] = strToU8(strFromU8(contents["word/document.xml"])
    .replace("<w:document ", `<w:document xmlns:r="${r}" `)
    .replace("<w:sectPr>", `<w:sectPr>${refs}`));
  let relationships = "";
  for (const [name, type, xml] of parts) {
    relationships += `<Relationship Id="${name}" Type="${r}/${type}" Target="${name}.xml"/>`;
    contents[`word/${name}.xml`] = strToU8(xml);
  }
  contents["word/_rels/document.xml.rels"] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships}</Relationships>`);
  return { contents, bytes: zipSync(contents) };
}

async function open(t, bytes, setup) {
  const downloadsPath = await mkdtemp(join(run, "b6-chrome-"));
  const app = await startChrome(t, { downloadsPath });
  if (setup) await app.page.addInitScript(setup);
  await app.page.goto(app.url);
  await app.page.locator('main[data-state="ready"]').waitFor();
  await app.page.locator("#document-file").setInputFiles({ name: "B6.docx", mimeType: docType, buffer: Buffer.from(bytes) });
  await app.page.locator(complete).waitFor();
  return app;
}

const timeout = 30_000;

test("B6 Chrome: renders header variants and resolves PAGE and NUMPAGES after streaming", { timeout }, async (t) => {
  const body = Array.from({ length: 32 }, (_, index) => paragraph(`文書${index}`).replace("<w:p>",
    "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>")).join("");
  const footer = `<w:ftr xmlns:w="${w}"><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>` +
    '<w:r><w:fldChar w:fldCharType="separate"/><w:t>999</w:t><w:fldChar w:fldCharType="end"/><w:t> / </w:t></w:r>' +
    '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>999</w:t></w:r></w:fldSimple></w:p></w:ftr>';
  const header = (text) => `<w:hdr xmlns:w="${w}">${paragraph(text)}</w:hdr>`;
  const { bytes } = annotated(body, { height: 3900, margin: 480 }, [
    ["header0", "header", header("表紙ヘッダー")], ["header1", "header", header("通常ヘッダー")],
    ["header2", "header", header("偶数ヘッダー")], ["footer1", "footer", footer],
    ["settings", "settings", `<w:settings xmlns:w="${w}"><w:evenAndOddHeaders/></w:settings>`],
  ], '<w:headerReference w:type="first" r:id="header0"/><w:headerReference w:type="default" r:id="header1"/>' +
    '<w:headerReference w:type="even" r:id="header2"/><w:footerReference w:type="first" r:id="footer1"/>' +
    '<w:footerReference w:type="default" r:id="footer1"/><w:footerReference w:type="even" r:id="footer1"/><w:titlePg/>');
  const { page, errors } = await open(t, bytes, () => {
    window.b6Totals = [];
    const observer = new MutationObserver(() => {
      const field = document.querySelector('[data-docx-field="NUMPAGES"]');
      if (field && !window.b6Totals.includes(field.textContent)) window.b6Totals.push(field.textContent);
    });
    observer.observe(document, { childList: true, subtree: true });
  });
  const pageAt = (number) => page.locator(`.printed-page[data-page-number="${number}"]`);
  assert.equal(await pageAt(1).locator(".doc-header").textContent(), "表紙ヘッダー");
  assert.equal(await pageAt(2).locator(".doc-header").textContent(), "偶数ヘッダー");
  assert.equal(await pageAt(3).locator(".doc-header").textContent(), "通常ヘッダー");
  assert.equal(await pageAt(1).locator(".doc-footer").textContent(), "1 / 32");
  assert.equal(await pageAt(2).locator(".doc-footer").textContent(), "2 / 32");
  assert.deepEqual(await page.evaluate(() => window.b6Totals), ["…", "32"]);
  assert.deepEqual(errors, []);
});

test("B6 Chrome: a long note continues without duplicate lines, and saving preserves its part and fields", { timeout }, async (t) => {
  const text = Array.from({ length: 10 }, (_, index) => `脚注の行${index + 1}`);
  const feet = `<w:footnotes xmlns:w="${w}"><w:footnote w:id="-1" w:type="separator">${paragraph("区切り")}</w:footnote>` +
    `<w:footnote w:id="9"><w:p><w:r>${text.map((line) => `<w:t>${line}</w:t>`).join("<w:br/>")}</w:r></w:p></w:footnote></w:footnotes>`;
  const body = '<w:p><w:pPr><w:spacing w:line="300" w:lineRule="exact" w:after="0"/></w:pPr><w:r>' +
    '<w:t>一</w:t><w:br/><w:t>二</w:t><w:br/><w:t>三</w:t><w:br/><w:t>四</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>参照本文</w:t><w:footnoteReference w:id="9"/><w:t>続き</w:t></w:r></w:p>' + paragraph("末尾本文");
  const { contents, bytes } = annotated(body, { height: 2100, margin: 300 }, [
    ["footnotes", "footnotes", feet],
    ["footer", "footer", `<w:ftr xmlns:w="${w}"><w:p><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>`],
  ], '<w:footerReference w:type="default" r:id="footer"/>');
  const { page, errors, external } = await open(t, bytes);
  const noteRows = page.locator(".doc-note-row");
  assert.deepEqual(await noteRows.allTextContents(), text);
  assert.equal(await page.locator('.doc-note-row[data-footnote-number="1"]').count(), 1);
  const footnotePages = await noteRows.evaluateAll((rows) => rows.map((row) => row.closest(".printed-page").dataset.pageNumber));
  assert.ok(new Set(footnotePages).size > 1);
  assert.equal(await page.locator(".footnote-reference").evaluate((node) => node.closest(".printed-page").dataset.pageNumber), footnotePages[0]);

  await page.keyboard.press("Control+h");
  await page.locator("#search-query").fill("参照本文");
  await page.locator("#replace-value").fill("参照修正");
  await page.locator("#replace-current").click();
  await page.locator(complete).waitFor();
  assert.deepEqual(await noteRows.allTextContents(), text);
  const waiting = page.waitForEvent("download");
  await page.locator("#save-document").click();
  const file = await waiting;
  const archive = unzipSync(await readFile(await file.path()));
  assert.match(strFromU8(archive["word/document.xml"]), /参照修正<\/w:t><w:footnoteReference w:id="9"\/>/u);
  for (const name of ["word/footnotes.xml", "word/footer.xml", "word/_rels/document.xml.rels"]) {
    assert.deepEqual(archive[name], contents[name]);
  }
  assert.deepEqual(errors, []);
  assert.deepEqual(external, []);
});
