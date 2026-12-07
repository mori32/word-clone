import assert from "node:assert/strict";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";
import { pageCount, scrollToPage } from "./pagination-ui.mjs";

const w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const rels = "http://schemas.openxmlformats.org/package/2006/relationships";

async function open(t, bytes, gate = false) {
  const downloadsPath = await mkdtemp(join(run, "b2-downloads-"));
  const session = await startChrome(t, { downloadsPath });
  if (gate) await session.page.addInitScript(() => {
    const NativeWorker = window.Worker;
    const queued = [];
    window.b2Gate = {
      hold: false,
      get count() { return queued.length; },
      release() {
        this.hold = false;
        for (const [worker, data] of queued.splice(0)) worker.dispatchEvent(new MessageEvent("message", { data }));
      },
    };
    window.Worker = class extends NativeWorker {
      constructor(...args) {
        super(...args);
        this.addEventListener("message", (event) => {
          if (b2Gate.hold && event.data.type === "pages" && event.data.baseVersion !== undefined) {
            event.stopImmediatePropagation();
            queued.push([this, event.data]);
          }
        });
      }
    };
  });
  await session.page.goto(session.url);
  await session.page.locator('main[data-state="ready"]').waitFor();
  await load(session.page, bytes, "B2.docx");
  return session;
}

async function load(page, bytes, name) {
  await page.locator("#document-file").setInputFiles({ name, mimeType: docType, buffer: Buffer.from(bytes) });
  await page.locator("#document-name").filter({ hasText: name }).waitFor();
  await settle(page);
}

async function settle(page) { await page.locator('#pages[data-layout="complete"]').waitFor(); }

async function select(row, start, end = start) {
  await row.evaluate((element, { start, end }) => {
    function find(offset) {
      const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (offset <= node.length) return [node, offset];
        offset -= node.length;
      }
      return [element, element.childNodes.length];
    }
    element.focus({ preventScroll: true });
    getSelection().setBaseAndExtent(...find(start), ...find(end));
  }, { start, end });
}

async function caret(page) {
  return page.evaluate(() => {
    const row = document.activeElement;
    const selection = getSelection();
    const prefix = document.createRange();
    prefix.selectNodeContents(row);
    prefix.setEnd(selection.focusNode, selection.focusOffset);
    const position = document.createRange();
    position.setStart(selection.focusNode, selection.focusOffset);
    return { text: row.textContent, offset: prefix.toString().length,
      page: Number(row.closest(".printed-page")?.dataset.pageNumber), x: position.getBoundingClientRect().left };
  });
}

async function download(page) {
  const event = page.waitForEvent("download");
  await page.getByRole("button", { name: "保存", exact: true }).click();
  const result = await event;
  assert.equal(await result.failure(), null);
  return readFile(await result.path());
}

function part(bytes, name = "word/document.xml") { return strFromU8(unzipSync(bytes)[name]); }

function styleFixture() {
  const contents = unzipSync(fixture(paragraph("見出しにする") + paragraph("スタイルを使う") + paragraph("箇条書きにする")));
  contents["word/_rels/document.xml.rels"] = strToU8(`<Relationships xmlns="${rels}"><Relationship Id="existing"
    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
  contents["word/styles.xml"] = strToU8(`<w:styles xmlns:w="${w}"><w:style w:type="paragraph" w:styleId="Custom">
    <w:name w:val="独自の段落"/><w:rPr><w:i/></w:rPr></w:style></w:styles>`);
  return zipSync(contents);
}

test("B2 Chrome: vertical arrows retain the preferred column through short and empty lines", { timeout: 25_000 }, async (t) => {
  const text = ["見出しから本文を読みます", "短い", "", "次の資料を確認します"];
  const { page, errors } = await open(t, fixture(text.map(paragraph).join("")));
  await select(page.locator(".doc-row").first(), 7);
  for (const [key, line, offset] of [
    ["ArrowDown", 1, 2], ["ArrowDown", 2, 0], ["ArrowDown", 3, 7],
    ["ArrowUp", 2, 0], ["ArrowUp", 1, 2], ["ArrowUp", 0, 7],
  ]) {
    await page.keyboard.press(key);
    const current = await caret(page);
    assert.equal(current.text, text[line]);
    assert.equal(current.offset, offset);
  }
  await page.keyboard.press("ArrowLeft");
  for (let index = 0; index < 3; index += 1) await page.keyboard.press("ArrowDown");
  assert.equal((await caret(page)).offset, 6);
  await page.keyboard.insertText("挿入");
  await settle(page);
  assert.equal(await page.locator(".doc-row").last().textContent(), text[3].slice(0, 6) + "挿入" + text[3].slice(6));
  assert.deepEqual(errors, []);
});

test("B2 Chrome: vertical movement uses rendered widths and complete graphemes", { timeout: 25_000 }, async (t) => {
  const text = "iiiiiiii👩‍💻iiiiiiiiiiiiiiiiiii";
  const wide = '<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="38"/></w:rPr><w:t>WWWWWWWW</w:t></w:r></w:p>';
  const narrow = `<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="24"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  const { page, errors } = await open(t, fixture(wide + narrow));
  await select(page.locator(".doc-row").first(), 4);
  const before = await caret(page);
  await page.keyboard.press("ArrowDown");
  const after = await caret(page);
  assert.equal(after.text, text);
  assert.ok(after.offset > before.offset, "The narrower run should fit more characters before the same X.");
  assert.ok(Math.abs(after.x - before.x) <= 6, "The caret should be within one narrow character of the original X.");
  const boundaries = [...new Intl.Segmenter("ja", { granularity: "grapheme" }).segment(text)].map(({ index }) => index);
  assert.ok([...boundaries, text.length].includes(after.offset));
  assert.deepEqual(errors, []);
});

test("B2 Chrome: moving down to a visual line's end stays on that wrapped line", { timeout: 25_000 }, async (t) => {
  const { page, errors } = await open(t, fixture(paragraph("日本語字".repeat(40))));
  const rows = page.locator(".doc-row");
  const lines = await rows.allTextContents();
  assert.ok(lines.length > 3);
  assert.equal(lines[0].length, lines[1].length);
  await select(rows.first(), lines[0].length);
  await page.keyboard.press("ArrowDown");
  assert.ok(await rows.nth(1).evaluate((row) => row === document.activeElement));
  assert.equal((await caret(page)).offset, lines[1].length);
  await page.keyboard.press("ArrowDown");
  assert.ok(await rows.nth(2).evaluate((row) => row === document.activeElement));
  await page.keyboard.press("ArrowUp");
  assert.ok(await rows.nth(1).evaluate((row) => row === document.activeElement));
  assert.deepEqual(errors, []);
});

test("B2 Chrome: vertical arrows and Shift selection reach an unmounted page past empty pages", { timeout: 25_000 }, async (t) => {
  const opening = "最初のページの本文";
  const closing = "最後のページの本文";
  const breaks = '<w:br w:type="page"/>'.repeat(7);
  const body = `<w:p><w:r><w:t>${opening}</w:t>${breaks}<w:t>${closing}</w:t></w:r></w:p>`;
  const { page, errors } = await open(t, fixture(body));
  const last = await pageCount(page);
  assert.equal(last, 8);
  assert.equal(await page.locator(`[data-page-number="${last}"]`).count(), 0);
  await select(page.locator(".doc-row").first(), 4);
  await page.keyboard.press("Shift+ArrowDown");
  const end = await caret(page);
  assert.deepEqual([end.page, end.text, end.offset], [last, closing, 4]);
  const copied = await page.evaluate(() => {
    const data = new DataTransfer();
    document.activeElement.dispatchEvent(new ClipboardEvent("copy", { bubbles: true, cancelable: true, clipboardData: data }));
    return data.getData("text/plain");
  });
  assert.equal(copied, opening.slice(4) + "\n".repeat(7) + closing.slice(0, 4));
  await page.keyboard.press("Shift+ArrowUp");
  const start = await caret(page);
  assert.deepEqual([start.page, start.text, start.offset], [1, opening, 4]);
  assert.deepEqual(errors, []);
});

test("B2 Chrome: formats part of one run, downloads the formatting, and keeps undo after save", { timeout: 30_000 }, async (t) => {
  const { page, errors } = await open(t, fixture(paragraph("前日本後")));
  const row = page.locator(".doc-row").first();
  await select(row, 1, 3);
  await page.getByRole("button", { name: "太字", exact: true }).click();
  await settle(page);
  await page.getByRole("button", { name: "斜体", exact: true }).click();
  await settle(page);
  const styles = await row.locator("span").evaluateAll((spans) => spans.map((span) => [
    span.textContent, getComputedStyle(span).fontWeight, getComputedStyle(span).fontStyle,
  ]));
  assert.deepEqual(styles, [["前", "400", "normal"], ["日本", "700", "italic"], ["後", "400", "normal"]]);
  const downloaded = await download(page);
  assert.match(part(downloaded), /<w:b w:val="1"\/><w:i w:val="1"\/><\/w:rPr><w:t xml:space="preserve">日本<\/w:t>/u);

  await page.keyboard.press("Control+z");
  await settle(page);
  assert.equal(await row.locator("span").nth(1).evaluate((node) => getComputedStyle(node).fontStyle), "normal");
  await page.getByRole("button", { name: "やり直す" }).click();
  await settle(page);
  assert.equal(await row.locator("span").nth(1).evaluate((node) => getComputedStyle(node).fontStyle), "italic");
  await load(page, downloaded, "再読込.docx");
  assert.equal(await page.getByRole("button", { name: "元に戻す" }).isEnabled(), false);
  assert.equal(await row.locator("span").nth(1).evaluate((node) => getComputedStyle(node).fontWeight), "700");
  assert.deepEqual(errors, []);
});

test("B2 Chrome: applies a heading, an existing paragraph style, and a newly created bullet list", { timeout: 30_000 }, async (t) => {
  const { page, errors } = await open(t, styleFixture());
  const rows = page.locator(".doc-row");
  await select(rows.nth(0), 0);
  await page.getByRole("button", { name: "見出し1" }).click();
  await settle(page);
  await select(rows.nth(1), 0);
  await page.getByLabel("段落スタイル").selectOption("Custom");
  await settle(page);
  assert.equal(await rows.nth(1).locator("span").evaluate((node) => getComputedStyle(node).fontStyle), "italic");
  await select(rows.nth(2), 0);
  await page.getByRole("button", { name: "箇条書き", exact: true }).click();
  await settle(page);
  assert.equal(await rows.nth(2).evaluate((row) => row.classList.contains("doc-bullet")), true);

  const downloadBytes = await download(page);
  const output = part(downloadBytes);
  assert.match(output, /<w:pStyle w:val="Heading1"\/>/);
  assert.match(output, /<w:pStyle w:val="Custom"\/>/);
  assert.match(output, /<w:numPr><w:ilvl w:val="0"\/><w:numId w:val="1"\/><\/w:numPr>/);
  assert.match(part(downloadBytes, "word/styles.xml"), /<w:outlineLvl w:val="0"\/>/);
  assert.match(part(downloadBytes, "word/editor-numbering.xml"), /<w:numFmt w:val="bullet"\/>/);
  assert.match(part(downloadBytes, "word/_rels/document.xml.rels"), /Target="editor-numbering.xml"/);
  assert.match(part(downloadBytes, "[Content_Types].xml"), /PartName="\/word\/editor-numbering.xml"/);
  await load(page, downloadBytes, "書式の再読込.docx");
  assert.equal(await rows.nth(2).evaluate((row) => row.classList.contains("doc-bullet")), true);
  assert.deepEqual(errors, []);
});

test("B2 Chrome: selecting through virtual pages copies and styles the unmounted paragraphs", { timeout: 30_000 }, async (t) => {
  const lines = Array.from({ length: 180 }, (_, index) => `資料${String(index + 1).padStart(3, "0")}を読む。`);
  const { page, errors } = await open(t, fixture(lines.map(paragraph).join(""), { height: 3300 }));
  const first = page.locator(".doc-row").first();
  await select(first, 2);
  await page.keyboard.press("Control+Shift+End");
  await page.evaluate(() => {
    document.addEventListener("copy", (event) => {
      window.b2Copied = event.clipboardData.getData("text/plain");
    }, { once: true });
  });
  await page.keyboard.press("Control+c");
  await page.waitForFunction(() => typeof window.b2Copied === "string");
  const copied = await page.evaluate(() => window.b2Copied);
  assert.equal(copied, [lines[0].slice(2), ...lines.slice(1)].join("\n"));
  assert.ok(await page.locator(".printed-page").count() < await pageCount(page));

  await page.getByRole("button", { name: "太字", exact: true }).click();
  await settle(page);
  const target = await scrollToPage(page, Math.floor(await pageCount(page) / 2));
  assert.equal(await target.locator(".doc-row span").first().evaluate((node) => getComputedStyle(node).fontWeight), "700");
  assert.ok(await page.evaluate(() => CSS.highlights.get("document-selection")?.size > 0));
  const bytes = await download(page);
  assert.match(part(bytes), /<w:b w:val="1"\/><\/w:rPr><w:t xml:space="preserve">資料100を読む。<\/w:t>/u);
  assert.deepEqual(errors, []);
});

test("B2 Chrome: deleting a selected range across pages and undoing it works after remounting", { timeout: 30_000 }, async (t) => {
  const lines = Array.from({ length: 180 }, (_, index) => `記録${index + 1}です。`);
  const { page, errors } = await open(t, fixture(lines.map(paragraph).join(""), { height: 3300 }));
  const count = await pageCount(page);
  await select(page.locator(".doc-row").first(), 2);
  await page.keyboard.press("Control+Shift+End");
  await page.keyboard.press("Delete");
  await settle(page);
  assert.equal(await pageCount(page), 1);
  assert.equal(await page.locator(".doc-row").first().textContent(), "記録");
  const output = await download(page);
  assert.equal((part(output).match(/<w:p>/g) ?? []).length, 1);

  await page.getByRole("button", { name: "元に戻す" }).click();
  await settle(page);
  assert.equal(await pageCount(page), count);
  assert.match(await (await scrollToPage(page, count)).textContent(), /記録180です。/);
  await page.getByRole("button", { name: "やり直す" }).click();
  await settle(page);
  assert.equal(await pageCount(page), 1);
  assert.equal(await page.locator(".doc-row").first().textContent(), "記録");
  assert.deepEqual(errors, []);
});

test("B2 Chrome: Enter creates a paragraph and Backspace joins it at the boundary", { timeout: 25_000 }, async (t) => {
  const { page, errors } = await open(t, fixture(paragraph("前半後半")));
  const rows = page.locator(".doc-row");
  await select(rows.first(), 2);
  await page.keyboard.press("Enter");
  await settle(page);
  assert.deepEqual(await rows.allTextContents(), ["前半", "後半"]);
  const split = await download(page);
  assert.equal((part(split).match(/<w:p>/g) ?? []).length, 2);
  await select(rows.nth(1), 0);
  await page.keyboard.press("Backspace");
  await settle(page);
  assert.deepEqual(await rows.allTextContents(), ["前半後半"]);
  assert.deepEqual(errors, []);
});


test("B2 Chrome: Shift+click extends a selection to another page", { timeout: 25_000 }, async (t) => {
  const lines = Array.from({ length: 120 }, (_, i) => `本文${String(i + 1).padStart(3, "0")}を読みます。`);
  const { page } = await open(t, fixture(lines.map(paragraph).join(""), { height: 3300 }));
  await select(page.locator(".doc-row").first(), 2);
  const lastPage = await scrollToPage(page, await pageCount(page));
  await lastPage.locator(".doc-row").last().click({ modifiers: ["Shift"], position: { x: 45, y: 8 } });
  const copied = await page.evaluate(() => {
    const data = new DataTransfer();
    document.activeElement.dispatchEvent(new ClipboardEvent("copy", { bubbles: true, cancelable: true, clipboardData: data }));
    return data.getData("text/plain");
  });
  assert.ok(copied.startsWith(lines[0].slice(2) + "\n"));
  assert.ok(copied.includes("\n" + lines[59] + "\n"));
  assert.ok(copied.includes("\n" + lines[118] + "\n"));
});

test("B2 Chrome: IME works immediately after Enter while the structural layout is pending", { timeout: 25_000 }, async (t) => {
  const { page, errors } = await open(t, fixture(paragraph("前半後半")), true);
  const rows = page.locator(".doc-row");
  await page.evaluate(() => { window.b2Gate.hold = true; });
  await select(rows.first(), 2);
  await page.keyboard.press("Enter");
  await page.waitForFunction(() => window.b2Gate.count === 1);
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "にほん", selectionStart: 3, selectionEnd: 3 });
  assert.match(await rows.first().textContent(), /にほん後半/u);
  await cdp.send("Input.imeSetComposition", { text: "日本", selectionStart: 2, selectionEnd: 2 });
  await cdp.send("Input.insertText", { text: "日本" });
  await page.evaluate(() => window.b2Gate.release());
  await settle(page);
  assert.deepEqual(await rows.allTextContents(), ["前半", "日本後半"]);
  await page.keyboard.press("Control+z");
  await settle(page);
  assert.deepEqual(await rows.allTextContents(), ["前半", "後半"]);
  await page.keyboard.press("Control+z");
  await settle(page);
  assert.deepEqual(await rows.allTextContents(), ["前半後半"]);
  assert.deepEqual(errors, []);
});

test("B2 Chrome: creates styles and numbering parts together for export and reopening", { timeout: 25_000 }, async (t) => {
  const contents = unzipSync(fixture(paragraph("新しい見出し") + paragraph("前日本後") + paragraph("新しい箇条書き")));
  contents["[Content_Types].xml"] = strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
    </Types>`);
  const { page } = await open(t, zipSync(contents));
  const rows = page.locator(".doc-row");
  await select(rows.first(), 0);
  await page.getByRole("button", { name: "見出し1" }).click();
  await settle(page);
  await select(rows.nth(1), 1, 3);
  await page.keyboard.press("Control+b");
  await settle(page);
  await page.keyboard.press("Control+i");
  await settle(page);
  await select(rows.nth(2), 0);
  await page.getByRole("button", { name: "箇条書き", exact: true }).click();
  await settle(page);

  const edited = await download(page);
  const relationships = part(edited, "word/_rels/document.xml.rels");
  assert.match(relationships, /Id="rId1"[^>]*Target="editor-styles.xml"/);
  assert.match(relationships, /Id="rId2"[^>]*Target="editor-numbering.xml"/);
  await load(page, edited, "再読込.docx");
  assert.equal(await rows.first().locator("span").first().evaluate((span) => getComputedStyle(span).fontWeight), "700");
  const evidence = await mkdtemp(join(run, "b2-word-evidence-"));
  await writeFile(join(evidence, "formatted.docx"), edited, { flag: "wx" });
  t.diagnostic(evidence);
});
