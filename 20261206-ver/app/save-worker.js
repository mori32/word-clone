import { unzipSync, zipSync } from "./vendor/fflate.js";

// Bound the working memory required to preserve all entries of a compressed DOCX.
const MAX_EXPANDED_BYTES = 512 * 1024 * 1024;

self.addEventListener("message", ({ data: { archive, bodyPath, replacements } }) => {
  try {
    const sizes = new Map();
    let size = 0;
    const parts = unzipSync(archive, {
      filter({ name, originalSize }) {
        if (sizes.has(name) || name === "__proto__") throw new Error("Unsupported DOCX entry name.");
        sizes.set(name, originalSize);
        size += originalSize;
        if (size > MAX_EXPANDED_BYTES) throw new Error("The expanded DOCX is too large to save.");
        return true;
      },
    });
    for (const [name, expected] of sizes) {
      if (!Object.hasOwn(parts, name) || parts[name].length !== expected) {
        throw new Error("A part of the DOCX could not be copied.");
      }
    }
    if (!Object.hasOwn(parts, bodyPath)) throw new Error("The DOCX body part could not be found.");
    for (const { path, bytes } of replacements) parts[path] = bytes;
    const output = zipSync(parts, { level: 1 });
    self.postMessage({ archive: output }, [output.buffer]);
  } catch (error) {
    self.postMessage({ error: error instanceof Error ? error.message : String(error) });
  }
}, { once: true });
