import assert from "node:assert/strict";
import { mkdtemp } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { assets, run, startChrome } from "./chrome.mjs";

test("A1: Chrome starts the static app and loads the Rust Wasm in a Worker", { timeout: 25_000 }, async (t) => {
  const { page, url, messages, errors, requests, external } = await startChrome(t);
  await page.goto(url);
  await page.locator('main[data-state="ready"]').waitFor();
  assert.equal(await page.getByRole("heading", { name: "文書エディター", exact: true }).count(), 1);
  assert.equal(await page.getByRole("region", { name: "文書ページ" }).isVisible(), true);
  assert.match(await page.locator("body").evaluate((node) => getComputedStyle(node).backgroundColor), /236, 239, 238/);
  assert.equal(page.workers().length, 1);
  assert.deepEqual(new Set(requests), assets);
  assert.deepEqual(external, []);
  assert.deepEqual(errors, []);
  assert.deepEqual(messages.filter(({ type }) => type === "error"), []);
  assert.ok(messages.some(({ text }) => text === "文書エディターを起動しました"));
  const artifacts = await mkdtemp(join(run, "a1-evidence-"));
  await page.screenshot({ path: join(artifacts, "startup.png") });
});

test("A1: reloading executes the updated script", { timeout: 25_000 }, async (t) => {
  const { page, url, messages, errors } = await startChrome(t, { reloadAsset: true });
  await page.goto(url);
  await page.locator('main[data-state="ready"][data-revision="1"]').waitFor();
  await page.reload();
  await page.locator('main[data-state="ready"][data-revision="2"]').waitFor();
  assert.deepEqual(messages.map(({ text }) => text).filter((text) => text.startsWith("revision ")), ["revision 1", "revision 2"]);
  assert.deepEqual(errors, []);
});

test("A1: reports a startup error when the Wasm file cannot be loaded", { timeout: 25_000 }, async (t) => {
  const { page, url, messages, errors, requests } = await startChrome(t, { omitWasm: true });
  await page.goto(url);
  await page.locator('main[data-state="error"]').waitFor();
  assert.match(await page.getByRole("status").textContent(), /再読み込み/);
  assert.equal(await page.getByRole("region", { name: "文書ページ" }).count(), 0);
  assert.ok(requests.includes("wasm/word_clone_bg.wasm"));
  assert.ok(messages.some(({ type }) => type === "error"));
  assert.deepEqual(errors, []);
});
