import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import { basename, join } from "node:path";
import test from "node:test";
import { run, startChrome } from "./chrome.mjs";
import { docType } from "./docx-fixture.mjs";

const source = process.env.WORD_CLONE_A7_BASELINE || process.env.WORD_CLONE_CANDIDATE;
const native = process.env.WORD_CLONE_A7_NATIVE_IME === "1";
const marker = "試運転を終えた";
const insertion = "本日の";
const sha256 = (bytes) => createHash("sha256").update(bytes).digest("hex");

test("A7: reads a long DOCX, confirms IME, downloads and reopens it", {
  timeout: native ? 240_000 : 60_000,
}, async (t) => {
  assert.ok(source, "Set WORD_CLONE_A7_BASELINE or WORD_CLONE_CANDIDATE to the source DOCX.");
  const evidence = await mkdtemp(join(run, "a7-evidence-"));
  const downloadsPath = await mkdtemp(join(run, "a7-downloads-"));
  const { page, url, errors, external } = await startChrome(t, { downloadsPath, headed: native });
  await page.goto(url);
  await page.locator('main[data-state="ready"]').waitFor();
  if (native) {
    await page.bringToFront();
    await page.evaluate(() => { document.title = "A7 Windows IME — 文書エディター"; });
  }

  await page.evaluate(() => {
    const container = document.querySelector("#pages");
    const observer = new MutationObserver(() => {
      const third = container.querySelector('[data-page-number="3"]');
      if (!third || container.dataset.layout !== "pending") return;
      observer.disconnect();
      third.scrollIntoView({ block: "start" });
      const box = third.getBoundingClientRect();
      window.a7Early = {
        pageNumber: 3, availablePages: Number(container.dataset.pageCount),
        scrollY, visible: box.top < innerHeight && box.bottom > 0, text: third.innerText,
      };
    });
    observer.observe(container, { attributes: true, childList: true });
    window.a7Ime = [];
    for (const type of ["compositionstart", "compositionupdate", "compositionend"]) {
      document.addEventListener(type, (event) => {
        if (event.target.matches(".doc-row")) {
          window.a7Ime.push({ type, text: event.data, trusted: event.isTrusted });
        }
      });
    }
  });

  const input = page.locator("#document-file");
  await input.setInputFiles(source);
  await page.locator('#pages[data-layout="complete"]').waitFor({ timeout: 20_000 });
  const early = await page.evaluate(() => window.a7Early);
  assert.ok(early?.visible && early.scrollY > 0);
  assert.match(early.text, /記録/);
  const pageCount = Number(await page.locator("#pages").getAttribute("data-page-count"));
  assert.ok(pageCount > early.availablePages);
  await page.screenshot({ path: join(evidence, "scrolled.png") });

  await page.evaluate(() => window.scrollTo(0, 0));
  const first = page.locator(".doc-row").filter({ hasText: marker });
  await first.click();
  await first.evaluate((row, needle) => {
    let offset = row.textContent.indexOf(needle);
    const walker = document.createTreeWalker(row, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (offset <= node.length) {
        row.focus();
        getSelection().setBaseAndExtent(node, offset, node, offset);
        return;
      }
      offset -= node.length;
    }
    throw new Error("Edit position not found.");
  }, marker);
  const blockId = await first.getAttribute("data-block-id");
  const paragraphRows = page.locator(`.doc-row[data-block-id="${blockId}"]`);
  const before = (await paragraphRows.allTextContents()).join("");
  assert.ok(before.includes(marker));

  if (native) {
    await writeFile(join(evidence, "awaiting-windows-ime.json"), JSON.stringify({ source, title: "A7 Windows IME — 文書エディター" }));
  } else {
    const cdp = await page.context().newCDPSession(page);
    await cdp.send("Input.imeSetComposition", { text: "ほんじつの", selectionStart: 5, selectionEnd: 5 });
    assert.match(await first.textContent(), /ほんじつの試運転を終えた/);
    await cdp.send("Input.imeSetComposition", { text: insertion, selectionStart: insertion.length, selectionEnd: insertion.length });
    await cdp.send("Input.insertText", { text: insertion });
  }

  await page.waitForFunction((text) => window.a7Ime.some((event) =>
    event.type === "compositionend" && event.text === text), insertion, { timeout: native ? 180_000 : 10_000 });
  const events = await page.evaluate(() => window.a7Ime);
  assert.equal(events.filter(({ type }) => type === "compositionend").length, 1);
  assert.ok(events.some(({ type, text, trusted }) => type === "compositionupdate" && text === insertion && trusted));
  await page.locator('#pages[data-layout="complete"]').waitFor({ timeout: 20_000 });
  assert.equal((await paragraphRows.allTextContents()).join(""), before.replace(marker, insertion + marker));
  await page.screenshot({ path: join(evidence, "confirmed.png") });

  const pendingDownload = page.waitForEvent("download");
  await page.getByRole("button", { name: "保存", exact: true }).click();
  const download = await pendingDownload;
  assert.equal(await download.failure(), null);
  assert.equal(download.suggestedFilename(), basename(source));
  const output = join(evidence, "saved.docx");
  await download.saveAs(output);
  await input.setInputFiles({ name: "A7再読み込み.docx", mimeType: docType, buffer: await readFile(output) });
  await page.locator("#document-name").filter({ hasText: "A7再読み込み.docx" }).waitFor();
  await page.locator(".doc-row").filter({ hasText: insertion + marker }).waitFor();
  assert.deepEqual(errors, []);
  assert.deepEqual(external, []);

  await writeFile(join(evidence, "chrome.json"), JSON.stringify({
    browser: await page.evaluate(() => navigator.userAgent),
    inputMode: native ? "native-window" : "chrome-devtools-ime",
    source, sourceSha256: sha256(await readFile(source)),
    output, outputSha256: sha256(await readFile(output)), firstScroll: {
      pageNumber: early.pageNumber, availablePages: early.availablePages, scrollY: early.scrollY,
    },
    pageCount, edit: insertion + marker, imeEvents: events, reopenedInChrome: true,
  }, null, 2) + "\n", { flag: "wx" });
  t.diagnostic(`A7: page ${early.pageNumber} was readable while Chrome calculated ${pageCount} pages in total. Evidence: ${evidence}`);
});
