import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { createServer } from "node:http";
import { extname, isAbsolute, join } from "node:path";
import { chromium } from "playwright";

export const site = process.env.WORD_CLONE_SITE;
export const run = process.env.WORD_CLONE_RUN_DIR;
assert.ok(site && isAbsolute(site), "Set WORD_CLONE_SITE to the build's site directory.");
assert.ok(run && isAbsolute(run), "Set WORD_CLONE_RUN_DIR to an absolute directory.");

const mount = "/subpath/editor/";
const contentTypes = { ".html": "text/html; charset=utf-8", ".js": "text/javascript", ".css": "text/css",
  ".wasm": "application/wasm", ".txt": "text/plain; charset=utf-8" };
export const assets = new Set(["index.html", "editor.css", "main.js", "ribbon.js", "docx.js", "new-document.js", "preview.js", "page-window.js", "measure.js", "editor.js", "clipboard.js", "search.js", "search-pattern.js", "text-edit.js", "document-format.js", "doc-settings.js", "settings-panel.js", "review.js", "table.js", "picture.js", "save-docx.js", "save-format.js", "vendor/fflate.js", "worker.js", "wasm/word_clone.js", "wasm/word_clone_bg.wasm"]);

export async function serveEditor(t, { omitWasm = false, reloadAsset = false, unavailableOnce } = {}) {
  const requests = [];
  let revision = 0;
  const server = createServer(async (request, response) => {
    const url = new URL(request.url, "http://localhost");
    const asset = url.pathname === mount ? "index.html" : url.pathname.slice(mount.length);
    if (!url.pathname.startsWith(mount) || (!assets.has(asset) && !["save-worker.js", "service-worker.js", "vendor/fflate-LICENSE.txt"].includes(asset))) {
      response.writeHead(404).end();
      return;
    }
    requests.push(asset);
    if (asset === unavailableOnce) {
      unavailableOnce = undefined;
      response.writeHead(503).end();
      return;
    }
    if (omitWasm && asset.endsWith(".wasm")) {
      response.writeHead(404).end();
      return;
    }
    try {
      const bytes = await readFile(join(site, asset));
      response.writeHead(200, { "content-type": contentTypes[extname(asset)], "cache-control": "no-store" });
      if (reloadAsset && asset === "main.js") {
        revision += 1;
        response.end(`${bytes.toString()}\ndocument.querySelector("main").dataset.revision = "${revision}";\nconsole.info("revision ${revision}");`);
      } else {
        response.end(bytes);
      }
    } catch {
      response.writeHead(500).end();
    }
  });
  await new Promise((resolve, reject) => {
    server.once("error", reject);
    server.listen(0, "127.0.0.1", resolve);
  });
  t.after(async () => {
    await new Promise((resolve, reject) => {
      server.close((error) => error ? reject(error) : resolve());
      server.closeAllConnections();
    });
  });
  const url = `http://127.0.0.1:${server.address().port}${mount}`;
  return { url, requests };
}

export async function startChrome(t, { downloadsPath, headed = false, ...options } = {}) {
  const { url, requests } = await serveEditor(t, options);
  const browser = await chromium.launch({ channel: "chrome", timeout: 10_000, downloadsPath, headless: !headed });
  t.after(async () => {
    await browser.close();
    assert.equal(browser.isConnected(), false);
  });
  const page = await browser.newPage({ serviceWorkers: "block" });
  page.setDefaultTimeout(10_000);
  const messages = [];
  const errors = [];
  const external = [];
  page.on("console", (message) => messages.push({ type: message.type(), text: message.text() }));
  page.on("pageerror", (error) => errors.push(error.message));
  page.on("request", (request) => {
    const destination = request.url();
    if (!destination.startsWith(url) && !destination.startsWith(`blob:${new URL(url).origin}/`)) external.push(destination);
  });
  return { page, url, messages, errors, requests, external };
}
