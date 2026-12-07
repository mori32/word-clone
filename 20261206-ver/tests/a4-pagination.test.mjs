import assert from "node:assert/strict";
import { mkdtemp } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";
import { run, startChrome } from "./chrome.mjs";
import { pageCount, scrollToPage } from "./pagination-ui.mjs";

async function openPage(t) {
  const session = await startChrome(t);
  await session.page.goto(session.url);
  await session.page.locator('main[data-state="ready"]').waitFor();
  return session;
}

async function select(page, buffer, name = "layout.docx") {
  await page.locator("#document-file").setInputFiles({ name, mimeType: docType, buffer: Buffer.from(buffer) });
}

async function pagesWhenComplete(page) {
  await page.locator('#pages[data-layout="complete"]').waitFor({ timeout: 20_000 });
  return page.locator(".printed-page");
}

test("A4: Chrome wraps to the DOCX body width and preserves mixed formatting and text", { timeout: 25_000 }, async (t) => {
  const { page, errors } = await openPage(t);
  const sample = "日本語と絵文字👩‍💻と結合文字ば。".repeat(10);
  const suffix = " 太字の続き";
  const body = `<w:p><w:r><w:t>${sample}</w:t></w:r>
    <w:r><w:rPr><w:b/><w:sz w:val="35"/></w:rPr><w:t xml:space="preserve">${suffix}</w:t></w:r></w:p>`;

  await select(page, fixture(body, { width: 3300 }));
  await pagesWhenComplete(page);
  const rows = await page.locator(".doc-row").allTextContents();
  assert.equal(rows.join(""), sample + suffix);
  assert.equal(rows.join("\n").match(/👩‍💻/gu).length, 10);
  assert.equal(rows.join("\n").match(/ば/gu).length, 10);
  assert.ok(rows.length > 3);
  const lastSpan = page.locator(".doc-row span").last();
  assert.equal(await lastSpan.evaluate((element) => getComputedStyle(element).fontWeight), "700");
  assert.equal(await page.locator(".printed-body").first().evaluate((node) => node.clientWidth), 180);
  const canFit = await page.locator(".doc-row").evaluateAll((lines) =>
    lines.every((line) => line.scrollWidth <= line.clientWidth + 1));
  assert.equal(canFit, true);

  await select(page, fixture(body, { width: 7200 }), "wide.docx");
  await page.locator("#document-name").filter({ hasText: "wide.docx" }).waitFor();
  await pagesWhenComplete(page);
  const wide = await page.locator(".doc-row").allTextContents();
  assert.equal(wide.join(""), sample + suffix);
  assert.ok(wide.length < rows.length);
  assert.deepEqual(errors, []);
});

test("A4: draws both sorts of explicit page breaks and keeps paragraph identifiers", { timeout: 25_000 }, async (t) => {
  const { page } = await openPage(t);
  const body = `<w:p><w:r><w:t>前半</w:t><w:br w:type="page"/><w:t>後半</w:t>
    <w:br/><w:t>次行</w:t></w:r></w:p>
    <w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>次の段落</w:t></w:r></w:p>`;
  await select(page, fixture(body));
  const pages = await pagesWhenComplete(page);
  assert.deepEqual(await pages.allTextContents(), ["前半", "後半次行", "次の段落"]);
  assert.deepEqual(await pages.nth(1).locator(".doc-row").allTextContents(), ["後半", "次行"]);
  const firstId = await pages.nth(0).locator(".doc-row").getAttribute("data-block-id");
  assert.equal(await pages.nth(1).locator(".doc-row").first().getAttribute("data-block-id"), firstId);
  assert.notEqual(await pages.nth(2).locator(".doc-row").getAttribute("data-block-id"), firstId);
});

test("A4: reads the first pages of the long Japanese DOCX while later pages are still being calculated", { timeout: 35_000 }, async (t) => {
  const candidate = process.env.WORD_CLONE_CANDIDATE;
  assert.ok(candidate, "Set WORD_CLONE_CANDIDATE to the default long Japanese fixture.");
  const { page, errors, external } = await openPage(t);
  await page.evaluate(() => {
    const container = document.querySelector("#pages");
    const observation = new MutationObserver(() => {
      const third = container.querySelector('[data-page-number="3"]');
      if (!third || container.dataset.layout !== "pending") return;
      observation.disconnect();
      third.scrollIntoView({ block: "start" });
      const bounds = third.getBoundingClientRect();
      window.a4EarlyPage = {
        available: Number(container.dataset.pageCount),
        text: third.innerText,
        visible: bounds.bottom > 0 && bounds.top < innerHeight,
        scrollTop: scrollY,
      };
    });
    observation.observe(container, { childList: true, attributes: true });
  });
  await page.locator("#document-file").setInputFiles(candidate);
  await pagesWhenComplete(page);
  const early = await page.evaluate(() => window.a4EarlyPage);
  assert.ok(early, "Three pages must be available before the document is complete.");
  assert.equal(early.visible, true);
  assert.ok(early.scrollTop > 0);
  assert.match(early.text, /記録/u);
  const total = await pageCount(page);
  assert.ok(total >= 100);
  assert.ok(total > early.available);
  t.diagnostic(`Chrome showed ${early.available} pages at the first scroll; the candidate ended at ${total} pages.`);
  const firstPage = await scrollToPage(page, 1);
  assert.match(await firstPage.textContent(), /試運転を終えた/);
  assert.ok(await page.locator(".doc-bullet").count());
  const finalPage = await scrollToPage(page, total);
  assert.match(await finalPage.textContent(), /記録1600/);
  const artifacts = await mkdtemp(join(run, "a4-evidence-"));
  await page.screenshot({ path: join(artifacts, "pagination.png") });
  assert.deepEqual(errors, []);
  assert.deepEqual(external, []);
});

test("A4: a new selection supersedes a document that is still being laid out", { timeout: 25_000 }, async (t) => {
  const { page, errors } = await openPage(t);
  const replacement = fixture(paragraph("新しい文書だけを表示"));
  await page.evaluate(({ bytes, mimeType }) => {
    const container = document.querySelector("#pages");
    const observation = new MutationObserver(() => {
      if (!container.querySelector(".printed-page") || container.dataset.layout !== "pending") return;
      observation.disconnect();
      window.a4SwitchedWhilePending = true;
      const input = document.querySelector("#document-file");
      const transfer = new DataTransfer();
      transfer.items.add(new File([Uint8Array.from(bytes)], "new.docx", { type: mimeType }));
      input.files = transfer.files;
      input.dispatchEvent(new Event("change"));
    });
    observation.observe(container, { childList: true, attributes: true });
  }, { bytes: [...replacement], mimeType: docType });
  await select(page, fixture(paragraph("入れ替え前の本文です。".repeat(10)).repeat(800)), "old.docx");
  await page.locator("#document-name").filter({ hasText: "new.docx" }).waitFor();
  const pages = await pagesWhenComplete(page);
  assert.equal(await page.evaluate(() => window.a4SwitchedWhilePending), true);
  assert.deepEqual(await pages.allTextContents(), ["新しい文書だけを表示"]);
  assert.equal(await page.locator(".doc-flow").count(), 0);
  assert.deepEqual(errors, []);
});

test("A4: returns one blank page for an empty document", { timeout: 25_000 }, async (t) => {
  const { page } = await openPage(t);
  await select(page, fixture(""));
  const pages = await pagesWhenComplete(page);
  assert.equal(await pages.count(), 1);
  assert.equal(await pages.first().textContent(), "");
});

test("A4: splits a long paragraph across pages without losing text or exceeding body height", { timeout: 25_000 }, async (t) => {
  const { page } = await openPage(t);
  const text = "段落の前半、中央、末尾を順に表示する。".repeat(18);
  await select(page, fixture(paragraph(text), { width: 3900, height: 2200 }));
  await pagesWhenComplete(page);
  const total = await pageCount(page);
  assert.ok(total > 2);
  let joined = "";
  const ids = new Set();
  for (let number = 1; number <= total; number += 1) {
    const current = await scrollToPage(page, number);
    joined += await current.textContent();
    const pageIds = await current.locator(".doc-row").evaluateAll((rows) => rows.map((row) => row.dataset.blockId));
    pageIds.forEach((id) => ids.add(id));
    const height = await current.locator(".printed-body").evaluate((body) => body.getBoundingClientRect().height);
    assert.ok(height <= (2200 - 600) / 15 + 1 / 64);
  }
  assert.equal(joined, text);
  assert.equal(ids.size, 1);
});

test("A4: adjacent paragraphs use the larger spacing in Chrome and in Rust", { timeout: 25_000 }, async (t) => {
  const { page } = await openPage(t);
  const spaced = (text) => `<w:p><w:pPr><w:spacing w:before="150" w:after="150"
    w:line="300" w:lineRule="exact"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  await select(page, fixture(spaced("一番目") + spaced("二番目") + spaced("三番目"), { height: 2100 }));
  const pages = await pagesWhenComplete(page);
  assert.deepEqual(await pages.allTextContents(), ["一番目二番目三番目"]);
  const [first, second] = await pages.first().locator(".doc-row").evaluateAll((rows) =>
    rows.map((row) => row.getBoundingClientRect().top));
  assert.equal(second - first, 30);
});
