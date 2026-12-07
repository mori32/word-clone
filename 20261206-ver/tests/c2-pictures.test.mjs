import assert from "node:assert/strict";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, unzipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";

const pixel = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAIAAACQkWg2AAAAI0lEQVR4nGM0jA9iIAUwkaSaYVQDcYCJSHVwMKqBGEByKAEA5mkBAqC01m0AAAAASUVORK5CYII=", "base64");
const complete = '#pages[data-layout="complete"]';
const pictures = ".doc-picture[data-picture-id]";

async function start(t) {
  const directory = await mkdtemp(join(run, "c2-chrome-"));
  const app = await startChrome(t, { downloadsPath: directory });
  await app.page.goto(app.url);
  await app.page.getByRole("button", { name: "新規文書", exact: true }).click();
  await app.page.getByRole("button", { name: "作成", exact: true }).click();
  await app.page.locator(complete).waitFor();
  await app.page.locator(".doc-row").first().click();
  await app.page.keyboard.insertText("画像の配置を試す本文です。本文と画像を確認します。");
  await app.page.locator(complete).waitFor();
  return { ...app, directory };
}

async function insert(page, count) {
  await page.locator("#picture-file").setInputFiles({ name: "pixel.png", mimeType: "image/png", buffer: pixel });
  await page.locator(pictures).nth(count - 1).waitFor();
  await page.locator(complete).waitFor();
}

async function size(page, width, height) {
  const previous = Number(await page.locator(complete).getAttribute("data-layout-version"));
  await page.getByRole("tab", { name: "図の形式" }).click();
  await page.locator("#size-picture").click();
  await page.getByLabel("幅 (px)").fill(String(width));
  await page.getByLabel("高さ (px)").fill(String(height));
  await page.getByRole("button", { name: "サイズを適用" }).click();
  await page.waitForFunction((version) => Number(document.querySelector('#pages[data-layout="complete"]')?.dataset.layoutVersion) > version, previous);
}

async function save(page) {
  const pending = page.waitForEvent("download");
  await page.getByRole("button", { name: "保存", exact: true }).click();
  const result = await pending;
  assert.equal(await result.failure(), null);
  return readFile(await result.path());
}

test("C2 Chrome: inserts identical files twice, shares one media part, and sizes each placement independently", { timeout: 35_000 }, async (t) => {
  const { page, directory, errors } = await start(t);
  await insert(page, 1);
  await size(page, 72, 48);
  await page.locator(".doc-row").first().click({ position: { x: 20, y: 10 } });
  await page.keyboard.press("End");
  await insert(page, 2);
  await size(page, 24, 32);
  const dimensions = await page.locator(pictures).evaluateAll((nodes) => nodes.map((node) => [node.clientWidth, node.clientHeight]));
  assert.deepEqual(dimensions.sort((a, b) => a[0] - b[0]), [[24, 32], [72, 48]]);
  const bytes = await save(page);
  const output = unzipSync(bytes);
  assert.equal(Object.keys(output).filter((name) => name.startsWith("word/media/")).length, 1);
  const body = strFromU8(output["word/document.xml"]);
  const embeds = [...body.matchAll(/r:embed="([^"]+)"/gu)].map((match) => match[1]);
  assert.equal(embeds.length, 2);
  assert.equal(embeds[0], embeds[1]);
  assert.deepEqual(errors, []);
  await writeFile(join(directory, "two-placements.docx"), bytes, { flag: "wx" });
  t.diagnostic(directory);
});

test("C2 Chrome: converts to floating, drags, saves the wrap and position, and can undo deletion", { timeout: 35_000 }, async (t) => {
  const { page, errors, messages } = await start(t);
  await insert(page, 1);
  await size(page, 50, 32);
  await page.locator("#picture-wrap").selectOption("wrapSquare");
  const floating = page.locator(".doc-floating-picture");
  await floating.waitFor().catch((error) => { t.diagnostic(JSON.stringify({ errors, messages })); throw error; });
  const original = await floating.boundingBox();
  await page.mouse.move(original.x + 15, original.y + 8);
  await page.mouse.down();
  await page.mouse.move(original.x - 25, original.y + 18, { steps: 3 });
  await page.mouse.up();
  await page.locator(complete).waitFor();
  const changed = await floating.boundingBox();
  assert.ok(Math.abs(changed.x - original.x + 40) <= 2);
  assert.ok(Math.abs(changed.y - original.y - 10) <= 2);
  const bytes = await save(page);
  const body = strFromU8(unzipSync(bytes)["word/document.xml"]);
  assert.match(body, /<wp:anchor\b/u);
  assert.match(body, /<wp:wrapSquare wrapText="bothSides"\/>/u);
  assert.match(body, /<wp:posOffset>95250<\/wp:posOffset>/u);
  await floating.click();
  await page.locator("#remove-picture").click();
  await page.locator(complete).waitFor();
  assert.equal(await page.locator(pictures).count(), 0);
  await page.getByRole("button", { name: "元に戻す", exact: true }).click();
  await page.locator(complete).waitFor();
  assert.equal(await floating.count(), 1);
  assert.deepEqual(errors, []);
});
