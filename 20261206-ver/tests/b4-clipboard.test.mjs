import assert from "node:assert/strict";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, unzipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

const timeout = 30_000;
const wordHtml = `<style><!--
  @list l0:level1 {mso-level-number-format:bullet;mso-level-text:\\F0B7;}
  p.MsoHeading2 {mso-outline-level:2;font-weight:bold;}
  .Important {font-weight:700;font-style:italic;}
  --></style><div class="WordSection1">
  <p class="MsoHeading2">契約見出し</p>
  <p>前<span class="Important">日本</span>後</p>
  <p class="MsoListParagraph" style="mso-list:l0 level1 lfo1"><span style="mso-list:Ignore">•&nbsp;</span>箇条書き</p>
  </div>`;

async function open(t, bytes = fixture(paragraph(""))) {
  const directory = await mkdtemp(join(run, "b4-chrome-"));
  const app = await startChrome(t, { downloadsPath: directory });
  await app.page.goto(app.url);
  await app.page.locator('main[data-state="ready"]').waitFor();
  await load(app.page, bytes);
  return { ...app, directory };
}

const settle = (page) => page.locator('#pages[data-layout="complete"]').waitFor();

async function load(page, bytes, name = "B4.docx") {
  await page.locator("#document-file").setInputFiles({ name, mimeType: docType, buffer: Buffer.from(bytes) });
  await page.locator("#document-name").filter({ hasText: name }).waitFor();
  await settle(page);
}

async function select(row, start = 0, end = start) {
  await row.evaluate((element, { start, end }) => {
    function textPoint(offset) {
      const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (offset <= node.length) return [node, offset];
        offset -= node.length;
      }
      return [element, element.childNodes.length];
    }
    element.focus({ preventScroll: true });
    getSelection().setBaseAndExtent(...textPoint(start), ...textPoint(end));
  }, { start, end });
}

async function paste(page, html, text = "") {
  await page.evaluate(({ html, text }) => {
    const data = new DataTransfer();
    if (html) data.setData("text/html", html);
    if (text) data.setData("text/plain", text);
    document.activeElement.dispatchEvent(new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData: data }));
  }, { html, text });
}

async function copy(page, shortcut = "Control+c") {
  await page.evaluate((kind) => document.addEventListener(kind, (event) => {
    window.b4Clipboard = [event.clipboardData.getData("text/plain"), event.clipboardData.getData("text/html")];
  }, { once: true }), shortcut.endsWith("x") ? "cut" : "copy");
  await page.keyboard.press(shortcut);
  return page.evaluate(() => window.b4Clipboard);
}

async function download(page) {
  const waiting = page.waitForEvent("download");
  await page.getByRole("button", { name: "保存", exact: true }).click();
  const result = await waiting;
  assert.equal(await result.failure(), null);
  return readFile(await result.path());
}

function runStyles(row) {
  return row.locator("span").evaluateAll((nodes) => nodes.map((node) => [node.textContent,
    getComputedStyle(node).fontWeight, getComputedStyle(node).fontStyle]));
}

async function checkImported(page) {
  const rows = page.locator(".doc-row");
  assert.deepEqual(await rows.allTextContents(), ["契約見出し", "前日本後", "箇条書き"]);
  assert.deepEqual(await runStyles(rows.nth(1)), [["前", "400", "normal"], ["日本", "700", "italic"], ["後", "400", "normal"]]);
  assert.equal(await rows.last().evaluate((node) => node.classList.contains("doc-bullet")), true);
}

test("B4 Chrome: Word HTML imports headings, lists and run formatting and saves them to DOCX", { timeout }, async (t) => {
  const { page, errors, directory } = await open(t);
  await select(page.locator(".doc-row").first());
  await paste(page, wordHtml, "fallback");
  await settle(page);
  await checkImported(page);
  const bytes = await download(page);
  const pkg = unzipSync(bytes);
  const body = strFromU8(pkg["word/document.xml"]);
  assert.match(body, /<w:pStyle w:val="Heading2"/);
  assert.match(body, /<w:b w:val="1"\/><w:i w:val="1"\/><\/w:rPr><w:t>日本<\/w:t>/u);
  assert.match(body, /<w:numPr>/u);
  assert.match(strFromU8(pkg["word/editor-styles.xml"]), /<w:outlineLvl w:val="1"/);
  assert.match(strFromU8(pkg["word/editor-numbering.xml"]), /<w:numFmt w:val="bullet"/);
  await page.getByRole("button", { name: "元に戻す" }).click();
  await settle(page);
  assert.deepEqual(await page.locator(".doc-row").allTextContents(), [""]);
  await page.getByRole("button", { name: "やり直す" }).click();
  await settle(page);
  await checkImported(page);
  await load(page, bytes, "貼り付け結果.docx");
  await checkImported(page);
  assert.deepEqual(errors, []);

  await select(page.locator(".doc-row").first());
  await page.keyboard.press("Control+a");
  const [plain, html] = await copy(page);
  assert.equal(plain, "契約見出し\n前日本後\n箇条書き");
  assert.match(html, /<h2>.*契約見出し.*<\/h2>/u);
  assert.match(html, /<b><i>日本<\/i><\/b>/u);
  assert.match(html, /<ul><li>.*箇条書き.*<\/li><\/ul>/u);
  await writeFile(join(directory, "chrome-clipboard.html"), html, { flag: "wx" });
  t.diagnostic(directory);
});

test("B4 Chrome: actual Ctrl+C exports all selected virtual paragraphs with escaped text", { timeout }, async (t) => {
  const lines = Array.from({ length: 200 }, (_, index) => `頁${index + 1}`);
  const { page, errors } = await open(t, fixture(lines.map((line) => paragraph(`${line}&lt;&amp;`).replace("<w:p>",
    "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>")).join("")));
  await select(page.locator(".doc-row").first(), 1);
  await page.keyboard.press("Control+Shift+End");
  const [plain, html] = await copy(page);
  assert.equal(plain, ["1<&", ...lines.slice(1).map((line) => `${line}<&`)].join("\n"));
  assert.equal((html.match(/<p>/g) ?? []).length, 200);
  assert.match(html, /頁150&lt;&amp;/u);
  assert.ok(await page.locator(".printed-page").count() < 10);
  assert.deepEqual(errors, []);
});

test("B4 Chrome: formatted partial paste preserves surrounding runs and inline breaks", { timeout }, async (t) => {
  const { page, errors, external } = await open(t, fixture(paragraph("前交換後")));
  await select(page.locator(".doc-row").first(), 1, 3);
  await paste(page, '<p><b>新</b><br><i>版</i><img src="https://example.invalid/picture.png"></p>');
  await settle(page);
  assert.deepEqual(await page.locator(".doc-row").allTextContents(), ["前新", "版後"]);
  assert.deepEqual(await runStyles(page.locator(".doc-row").first()), [["前", "400", "normal"], ["新", "700", "normal"]]);
  const body = strFromU8(unzipSync(await download(page))["word/document.xml"]);
  assert.equal((body.match(/<w:p>/g) ?? []).length, 1);
  assert.match(body, /<w:br\/>/);
  assert.deepEqual(errors, []);
  assert.deepEqual(external, []);
});

test("B4 Chrome: cut includes formatted HTML and undo restores the original runs", { timeout }, async (t) => {
  const { page } = await open(t, fixture('<w:p><w:r><w:t>前</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>日本</w:t></w:r><w:r><w:t>後</w:t></w:r></w:p>'));
  await select(page.locator(".doc-row").first(), 1, 3);
  const [plain, html] = await copy(page, "Control+x");
  assert.equal(plain, "日本");
  assert.match(html, /<b>日本<\/b>/u);
  await settle(page);
  assert.equal(await page.locator(".doc-row").textContent(), "前後");
  await page.keyboard.press("Control+z");
  await settle(page);
  assert.equal(await page.locator(".doc-row").textContent(), "前日本後");
});

test("B4 Chrome: imports actual Word clipboard HTML", {
  timeout, skip: !process.env.WORD_CLONE_B4_WORD_HTML,
}, async (t) => {
  const { page, errors } = await open(t);
  await select(page.locator(".doc-row").first());
  await paste(page, await readFile(process.env.WORD_CLONE_B4_WORD_HTML, "utf8"));
  await settle(page);
  await checkImported(page);
  assert.deepEqual(errors, []);
});
