import assert from "node:assert/strict";
import { mkdtemp, readFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, unzipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";
import { pageCount } from "./pagination-ui.mjs";

const timeout = 35_000;
const panel = "#search-panel";
const query = "#search-query";
const replacement = "#replace-value";
const count = "#search-count";
const notice = "#replace-count";

async function open(t, bytes, setup) {
  const downloadsPath = await mkdtemp(join(run, "b3-downloads-"));
  const session = await startChrome(t, { downloadsPath });
  if (setup) await session.page.addInitScript(setup);
  await session.page.goto(session.url);
  await session.page.locator('main[data-state="ready"]').waitFor();
  await load(session.page, bytes);
  return session;
}

async function load(page, bytes, name = "B3.docx") {
  await page.locator("#document-file").setInputFiles({ name, mimeType: docType, buffer: Buffer.from(bytes) });
  await page.locator("#document-name").filter({ hasText: name }).waitFor();
  await settle(page);
}

const settle = (page) => page.locator('#pages[data-layout="complete"]').waitFor();
const highlight = (page) => page.evaluate(() =>
  [...(CSS.highlights.get("document-search") ?? [])].map((range) => range.toString()));

async function download(page) {
  const waiting = page.waitForEvent("download");
  await page.getByRole("button", { name: "保存", exact: true }).click();
  const result = await waiting;
  assert.equal(await result.failure(), null);
  return readFile(await result.path());
}

function pagedText(lines) {
  return lines.map((text) => paragraph(text).replace("<w:p>", "<w:p><w:pPr><w:pageBreakBefore/></w:pPr>")).join("");
}

test("B3 Chrome: Ctrl+F reveals and highlights the 150th page of a 200-page document", { timeout }, async (t) => {
  const lines = Array.from({ length: 200 }, (_, index) => index === 149 ? "第150ページの確認語" : `記録${index + 1}`);
  const { page, errors, external } = await open(t, fixture(pagedText(lines)));
  assert.equal(await pageCount(page), 200);
  const target = page.locator('[data-page-number="150"]');
  assert.equal(await target.count(), 0);
  await page.keyboard.press("Control+f");
  assert.equal(await page.locator(panel).isVisible(), true);
  assert.equal(await page.locator(query).evaluate((node) => node === document.activeElement), true);
  await page.locator(query).fill("確認語");
  await target.waitFor();
  assert.equal(await page.locator(count).textContent(), "1 / 1 件");
  assert.deepEqual(await highlight(page), ["確認語"]);
  assert.equal(await target.locator(".doc-row").evaluate((row) => {
    const box = row.getBoundingClientRect();
    return box.top >= document.querySelector("header").getBoundingClientRect().bottom && box.bottom <= innerHeight;
  }), true);
  assert.ok(await page.locator(".printed-page").count() < 10);
  await page.keyboard.press("Escape");
  assert.equal(await page.locator(panel).isHidden(), true);
  assert.deepEqual(await highlight(page), []);
  assert.deepEqual(errors, []);
  assert.deepEqual(external, []);
});

test("B3 Chrome: navigates in document order and highlights a match across wrapped lines", { timeout }, async (t) => {
  const needle = "日本語の表示を確認する";
  const { page, errors } = await open(t, fixture(pagedText([`前${needle}後`, "境界", needle]), { width: 2000, height: 3500 }));
  await page.keyboard.press("Control+f");
  await page.locator(query).fill(needle);
  const parts = await highlight(page);
  assert.ok(parts.length > 1, "The match must span multiple painted lines.");
  assert.equal(parts.join(""), needle);
  assert.equal(await page.locator(count).textContent(), "1 / 2 件");
  await page.keyboard.press("Shift+Enter");
  assert.equal(await page.locator(count).textContent(), "2 / 2 件");
  await page.keyboard.press("Enter");
  assert.equal(await page.locator(count).textContent(), "1 / 2 件");
  await page.getByRole("button", { name: "次へ", exact: true }).click();
  assert.equal(await page.locator(count).textContent(), "2 / 2 件");
  await page.getByRole("button", { name: "前へ", exact: true }).click();
  assert.equal(await page.locator(count).textContent(), "1 / 2 件");
  await page.locator(query).fill("該当なし");
  assert.equal(await page.locator(count).textContent(), "0 件");
  assert.deepEqual(await highlight(page), []);
  assert.deepEqual(errors, []);
});

test("B3 Chrome: Ctrl+H replaces just the chosen hit and retains its leading run in DOCX", { timeout }, async (t) => {
  const formatted = '<w:p><w:r><w:rPr><w:b/><w:color w:val="C01818"/></w:rPr><w:t>前支払</w:t></w:r>' +
    '<w:r><w:rPr><w:i/></w:rPr><w:t>期限後</w:t></w:r></w:p>';
  const { page, errors } = await open(t, fixture(formatted + paragraph("支払期限")));
  await page.keyboard.press("Control+h");
  await page.locator(query).fill("支払期限");
  assert.deepEqual(await highlight(page), ["支払期限"]);
  await page.locator(replacement).fill("締切日");
  await page.getByRole("button", { name: "1件置換" }).click();
  await settle(page);
  assert.equal(await page.locator(notice).textContent(), "1件を置換しました");
  assert.equal(await page.locator(count).textContent(), "1 / 1 件");
  assert.deepEqual(await highlight(page), ["支払期限"]);
  assert.deepEqual(await page.locator(".doc-row").allTextContents(), ["前締切日後", "支払期限"]);
  const edited = await download(page);
  const body = strFromU8(unzipSync(edited)["word/document.xml"]);
  assert.match(body, /<w:b\/><w:color w:val="C01818"\/><\/w:rPr><w:t>前締切日<\/w:t>/u);
  assert.match(body, /<w:i\/><\/w:rPr><w:t>後<\/w:t>/u);
  await load(page, edited, "置換後.docx");
  assert.equal(await page.locator(panel).isHidden(), true);
  assert.deepEqual(await page.locator(".doc-row").first().locator("span").evaluateAll((spans) => spans.map((span) =>
    [span.textContent, getComputedStyle(span).fontWeight, getComputedStyle(span).fontStyle])),
  [["前締切日", "700", "normal"], ["後", "400", "italic"]]);
  assert.deepEqual(errors, []);
});

test("B3 Chrome: replace all is exact, preserves uneditable table cells, and uses one history entry", { timeout }, async (t) => {
  const table = '<w:tbl><w:tr><w:tc><w:tcPr><w:textDirection w:val="tbRl"/></w:tcPr><w:p><w:r><w:t>ABC</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  const pages = Array.from({ length: 38 }, (_, index) => index % 10 === 0 ? "ABC abc ＡＢＣ" : `記録${index}`);
  const source = fixture(pagedText(pages) + table);
  const { page, errors } = await open(t, source);
  await page.keyboard.press("Control+h");
  await page.locator(query).fill("ABC");
  assert.equal(await page.locator(count).textContent(), "1 / 4 件");
  await page.locator(replacement).fill("XYZ");
  await page.getByRole("button", { name: "すべて置換" }).click();
  await settle(page);
  assert.equal(await page.locator(count).textContent(), "0 件");
  assert.equal(await page.locator(notice).textContent(), "4件を置換しました");
  const before = unzipSync(source);
  const edited = unzipSync(await download(page));
  assert.equal(strFromU8(edited["word/document.xml"]), strFromU8(before["word/document.xml"]).replaceAll("ABC abc", "XYZ abc"));
  for (const name of Object.keys(before).filter((name) => name !== "word/document.xml")) {
    assert.deepEqual(edited[name], before[name]);
  }
  // The shortcut still targets the document when the search panel has no active text input.
  await page.locator("#search-close").focus();
  await page.keyboard.press("Control+z");
  await settle(page);
  assert.equal(await page.locator(count).textContent(), "1 / 4 件");
  assert.equal(await page.getByRole("button", { name: "元に戻す" }).isEnabled(), false);
  assert.deepEqual(unzipSync(await download(page))["word/document.xml"], before["word/document.xml"]);
  await page.getByRole("button", { name: "やり直す" }).click();
  await settle(page);
  assert.equal(await page.locator(count).textContent(), "0 件");
  assert.deepEqual(errors, []);
});

test("B3 Chrome: replacing a hit with text containing the query advances past the inserted text", { timeout }, async (t) => {
  const { page, errors } = await open(t, fixture(paragraph("ABC一 ABC二 ABC三")));
  await page.keyboard.press("Control+h");
  await page.locator(query).fill("ABC");
  await page.locator(replacement).fill("ABC改");
  await page.locator(replacement).press("Enter");
  await settle(page);
  assert.equal(await page.locator(count).textContent(), "2 / 3 件");
  assert.equal(await page.locator(replacement).evaluate((node) => node === document.activeElement), true);
  await page.locator(replacement).fill("");
  await page.locator(replacement).press("Enter");
  await settle(page);
  assert.equal(await page.locator(".doc-row").first().textContent(), "ABC改一 二 ABC三");
  assert.equal(await page.locator(count).textContent(), "2 / 2 件");
  assert.deepEqual(errors, []);
});

test("B3 Chrome: a pending layout uses fresh model matches and reveals the final query when ready", { timeout }, async (t) => {
  const { page, errors } = await open(t, fixture(pagedText([
    "対象を変更", ...Array.from({ length: 20 }, (_, index) => `記録${index}`), "検索の行き先",
  ])), () => {
    const WorkerClass = window.Worker;
    window.heldLayouts = [];
    window.holdLayout = false;
    window.Worker = class extends WorkerClass {
      constructor(...args) {
        super(...args);
        this.addEventListener("message", (event) => {
          if (window.holdLayout && event.data.type === "pages" && event.data.baseVersion !== undefined) {
            event.stopImmediatePropagation();
            window.heldLayouts.push(() => this.dispatchEvent(new MessageEvent("message", { data: event.data })));
          }
        });
      }
    };
  });
  await page.evaluate(() => { window.holdLayout = true; });
  await page.keyboard.press("Control+h");
  await page.locator(query).fill("対象");
  await page.locator(replacement).fill("更新");
  await page.locator(replacement).press("Enter");
  await page.waitForFunction(() => window.heldLayouts.length === 1);
  assert.equal(await page.locator(count).textContent(), "0 件");
  await page.locator(query).fill("更新");
  assert.equal(await page.locator(count).textContent(), "1 / 1 件");
  assert.deepEqual(await highlight(page), []);
  await page.locator(query).fill("行き先");
  assert.equal(await page.locator(count).textContent(), "1 / 1 件");
  await page.evaluate(() => {
    window.holdLayout = false;
    for (const resume of window.heldLayouts.splice(0)) resume();
  });
  await settle(page);
  assert.deepEqual(await highlight(page), ["行き先"]);
  assert.equal(await page.locator(query).evaluate((node) => node === document.activeElement), true);
  assert.equal(await page.locator('[data-page-number="22"]').count(), 1);
  assert.deepEqual(errors, []);
});

test("B3 Chrome: Japanese IME in the search field matches only the committed query", { timeout }, async (t) => {
  const { page, errors } = await open(t, fixture(paragraph("にほん") + paragraph("日本")));
  await page.keyboard.press("Control+f");
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "にほん", selectionStart: 3, selectionEnd: 3 });
  assert.equal(await page.locator(query).inputValue(), "にほん");
  assert.equal(await page.locator(count).textContent(), "");
  assert.deepEqual(await highlight(page), []);
  await cdp.send("Input.imeSetComposition", { text: "日本", selectionStart: 2, selectionEnd: 2 });
  await cdp.send("Input.insertText", { text: "日本" });
  assert.equal(await page.locator(count).textContent(), "1 / 1 件");
  assert.deepEqual(await highlight(page), ["日本"]);
  assert.deepEqual(errors, []);
});
