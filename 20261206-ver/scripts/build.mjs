import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import { createRequire } from "node:module";
import { dirname, isAbsolute, join } from "node:path";
import { fileURLToPath } from "node:url";

const root = fileURLToPath(new URL("../", import.meta.url));
const run = process.env.WORD_CLONE_RUN_DIR;
const bindgen = process.env.WORD_CLONE_WASM_BINDGEN || "wasm-bindgen";
const require = createRequire(import.meta.url);
if (!run || !isAbsolute(run)) {
  throw new Error("Set WORD_CLONE_RUN_DIR to an absolute build directory.");
}

function command(program, args, options = {}) {
  const result = spawnSync(program, args, { cwd: root, stdio: "inherit", ...options });
  if (result.error) throw result.error;
  if (result.status !== 0) throw new Error(`${program} exited with ${result.status ?? result.signal}.`);
  return result.stdout;
}

const version = command(bindgen, ["--version"], { encoding: "utf8", stdio: ["ignore", "pipe", "inherit"] });
if (version.trim() !== "wasm-bindgen 0.2.106") {
  throw new Error("Use wasm-bindgen CLI 0.2.106 to match the Rust dependency.");
}
const target = join(run, "cargo-target");
mkdirSync(run, { recursive: true });
const build = mkdtempSync(join(run, "build-"));
const site = join(build, "site");
const source = join(build, "source");
mkdirSync(site);
mkdirSync(source);

command("cargo", [
  "build", "--locked", "--release", "--manifest-path", "layout/Cargo.toml",
  "--target", "wasm32-unknown-unknown", "--target-dir", target,
]);
command(bindgen, [
  join(target, "wasm32-unknown-unknown", "release", "word_clone_layout.wasm"),
  "--target", "web", "--out-dir", join(source, "wasm"), "--out-name", "word_clone",
]);

const worker = join(source, "worker.ts");
copyFileSync(join(root, "app", "worker.ts"), worker);
command(process.execPath, [
  require.resolve("typescript/bin/tsc"), "--strict", "--target", "ES2022",
  "--module", "ES2022", "--lib", "ES2022,ESNext.Disposable,WebWorker", "--outDir", site, worker,
]);
mkdirSync(join(site, "wasm"));
for (const asset of ["word_clone.js", "word_clone_bg.wasm"]) {
  renameSync(join(source, "wasm", asset), join(site, "wasm", asset));
}
const zipLibrary = fileURLToPath(import.meta.resolve("fflate/browser"));
mkdirSync(join(site, "vendor"));
copyFileSync(zipLibrary, join(site, "vendor", "fflate.js"));
copyFileSync(join(dirname(zipLibrary), "..", "LICENSE"), join(site, "vendor", "fflate-LICENSE.txt"));
const appAssets = ["index.html", "editor.css", "main.js", "ribbon.js", "docx.js", "new-document.js", "preview.js", "page-window.js", "measure.js", "editor.js", "clipboard.js", "search.js", "search-pattern.js", "text-edit.js", "document-format.js", "doc-settings.js", "settings-panel.js", "review.js", "table.js", "picture.js", "save-docx.js", "save-format.js", "save-worker.js"];
for (const asset of appAssets) {
  copyFileSync(join(root, "app", asset), join(site, asset));
}

const serviceWorker = readFileSync(join(root, "app", "service-worker.js"), "utf8");
const offlineAssets = [...appAssets, "worker.js", "wasm/word_clone.js", "wasm/word_clone_bg.wasm", "vendor/fflate.js", "vendor/fflate-LICENSE.txt"];
const digest = createHash("sha256").update(serviceWorker);
for (const path of offlineAssets) digest.update(path).update(readFileSync(join(site, path)));
writeFileSync(join(site, "service-worker.js"), `const buildId = ${JSON.stringify(digest.digest("hex"))};\n` +
  `const assets = ${JSON.stringify(["./", ...offlineAssets])};\n${serviceWorker}`);

console.log(site);
