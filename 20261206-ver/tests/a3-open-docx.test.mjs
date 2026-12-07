import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import test from "node:test";
import { zipSync, strToU8 } from "fflate";
import { startChrome } from "./chrome.mjs";

const packageRels = "http://schemas.openxmlformats.org/package/2006/relationships";
const officeRels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const types = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>';
const part = "content/body.xml";
const fileType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const documentXml = `<doc:document xmlns:doc="${word}">
  <doc:body>
    <doc:p>
      <doc:pPr><doc:pStyle doc:val="Heading1"/><doc:keepNext/><doc:pageBreakBefore doc:val="0"/></doc:pPr>
      <doc:r><doc:rPr><doc:b/><doc:i doc:val="off"/><doc:sz doc:val="24"/></doc:rPr>
        <doc:t xml:space="preserve"> はじめ </doc:t><doc:br doc:type="page"/><doc:t>続き</doc:t>
      </doc:r>
    </doc:p>
    <doc:tbl><doc:tr><doc:tc><doc:p><doc:r><doc:t>表の中</doc:t></doc:r></doc:p></doc:tc></doc:tr></doc:tbl>
    <doc:p><doc:r><doc:t>末尾</doc:t></doc:r></doc:p>
    <doc:sectPr/>
  </doc:body>
</doc:document>`;
const rootRels = `<Relationships xmlns="${packageRels}">
  <Relationship Id="main" Type="${officeRels}/officeDocument" Target="/${part}"/>
</Relationships>`;
const partRels = `<Relationships xmlns="${packageRels}">
  <Relationship Id="picture" Type="${officeRels}/image" Target="../media/picture.bin"/>
  <Relationship Id="link" Type="${officeRels}/hyperlink" TargetMode="External" Target="https://outside.example/"/>
</Relationships>`;

function makeDocx(document = documentXml, root = rootRels) {
  return zipSync({
    "[Content_Types].xml": strToU8(types),
    "_rels/.rels": strToU8(root),
    [part]: strToU8(document),
    "content/_rels/body.xml.rels": strToU8(partRels),
    "media/picture.bin": new Uint8Array([1, 2, 255]),
  });
}

async function openPage(t) {
  const session = await startChrome(t);
  await session.page.goto(session.url);
  await session.page.locator('main[data-state="ready"]').waitFor();
  return session;
}

test("A3: follows the package relationship and models text, formatting and source positions", { timeout: 25_000 }, async (t) => {
  const { page, url, external, errors } = await openPage(t);
  const result = await page.evaluate(async ({ source, bytes, fileType }) => {
    const { readDocx } = await import(source);
    const document = await readDocx(new File([Uint8Array.from(bytes)], "review.docx", { type: fileType }));
    return { mainPart: document.mainPart, blocks: document.blocks };
  }, { source: url + "docx.js", bytes: [...makeDocx()], fileType });
  assert.equal(result.mainPart, part);
  assert.deepEqual(result.blocks.map(({ kind }) => kind), ["paragraph", "opaque", "paragraph"]);
  assert.equal(new Set(result.blocks.map(({ id }) => id)).size, 3);
  const [heading, table] = result.blocks;
  assert.equal(heading.format.style, "Heading1");
  assert.equal(heading.format.keepWithNext, true);
  assert.equal(heading.format.pageBreakBefore, false);
  const [run] = heading.children;
  assert.equal(run.format.bold, true);
  assert.equal(run.format.italic, false);
  assert.equal(run.format.sizeHalfPoints, "24");
  assert.deepEqual(run.children.map(({ kind, text, breakType }) => [kind, text ?? breakType]),
    [["text", " はじめ "], ["break", "page"], ["text", "続き"]]);
  assert.deepEqual(run.children[0].source, { part, path: [0, 1, 1] });
  assert.deepEqual(table.source, { part, path: [1] });
  assert.deepEqual(external, []);
  assert.deepEqual(errors, []);
});

test("A3: retains unknown XML, binary parts and external relationships in the original package", { timeout: 25_000 }, async (t) => {
  const { page, url, external } = await openPage(t);
  const result = await page.evaluate(async ({ source, bytes }) => {
    const { readDocx } = await import(source);
    const document = await readDocx(new File([Uint8Array.from(bytes)], "review.docx"));
    return {
      rels: document.relationships,
      xml: new TextDecoder().decode(document.originalPackage.readPart(document.mainPart)),
      relationshipXml: new TextDecoder().decode(document.originalPackage.readPart("content/_rels/body.xml.rels")),
      image: [...document.originalPackage.readPart("media/picture.bin")],
      missing: document.originalPackage.readPart("word/missing.xml"),
    };
  }, { source: url + "docx.js", bytes: [...makeDocx()] });
  assert.equal(result.xml, documentXml);
  assert.equal(result.relationshipXml, partRels);
  assert.deepEqual(result.image, [1, 2, 255]);
  assert.equal(result.missing, null);
  assert.deepEqual(result.rels.map(({ id, target, external }) => [id, target, external]), [
    ["picture", "../media/picture.bin", false],
    ["link", "https://outside.example/", true],
  ]);
  assert.deepEqual(external, []);
});

test("A3: rejects a damaged archive, malformed XML, and a missing document part", { timeout: 25_000 }, async (t) => {
  const { page, url } = await openPage(t);
  const results = await page.evaluate(async ({ source, files }) => {
    const { readDocx } = await import(source);
    return Promise.all(files.map(async (bytes) => {
      try {
        await readDocx(new File([Uint8Array.from(bytes)], "invalid.docx"));
        return "accepted";
      } catch (error) {
        return error.message;
      }
    }));
  }, { source: url + "docx.js", files: [
    [1, 2, 3],
    [...makeDocx("<unclosed")],
    [...makeDocx(documentXml, rootRels.replace(part, "missing.xml"))],
  ] });
  assert.equal(results.length, 3);
  assert.doesNotMatch(results[0], /accepted/);
  assert.match(results[1], /Invalid XML/);
  assert.match(results[2], /Missing DOCX part/);
});

test("A3: opens a local DOCX and keeps it when opening another file fails", { timeout: 25_000 }, async (t) => {
  const { page, external, errors } = await openPage(t);
  const open = page.getByRole("button", { name: "ファイルを開く" });
  const chooserPromise = page.waitForEvent("filechooser");
  await open.click();
  const chooser = await chooserPromise;
  await chooser.setFiles({ name: "初回.docx", mimeType: fileType, buffer: Buffer.from(makeDocx()) });
  const name = page.locator("#document-name");
  await name.filter({ hasText: "初回.docx" }).waitFor();
  await page.locator("#document-file").setInputFiles({ name: "壊れた.docx", mimeType: fileType, buffer: Buffer.from("bad file") });
  await page.getByRole("status").filter({ hasText: "DOCXを読み込めませんでした" }).waitFor();
  assert.equal(await name.textContent(), "初回.docx");
  assert.equal(await open.isEnabled(), true);
  await page.locator("#document-file").setInputFiles({ name: "再試行.docx", mimeType: fileType, buffer: Buffer.from(makeDocx()) });
  await name.filter({ hasText: "再試行.docx" }).waitFor();
  assert.deepEqual(external, []);
  assert.deepEqual(errors, []);
});

test("A3: opens the long Japanese candidate and retains the beginning and end", { timeout: 25_000 }, async (t) => {
  const candidate = process.env.WORD_CLONE_CANDIDATE;
  assert.ok(candidate, "Set WORD_CLONE_CANDIDATE to a DOCX produced by fixtures/make_baseline.py.");
  const { page, url } = await openPage(t);
  await page.locator("#document-file").setInputFiles(candidate);
  await page.locator("#document-name").waitFor();
  const bytes = (await readFile(candidate)).toString("base64");
  const result = await page.evaluate(async ({ source, bytes }) => {
    const { readDocx } = await import(source);
    const payload = Uint8Array.from(atob(bytes), (code) => code.charCodeAt(0));
    const document = await readDocx(new File([payload], "candidate.docx"));
    const text = (block) => block.children.flatMap((run) => run.children ?? [])
      .filter(({ kind }) => kind === "text").map(({ text }) => text).join("");
    const paragraphs = document.blocks.filter((block) => block.kind === "paragraph" && !block.format.style);
    return { first: text(paragraphs[0]), last: text(paragraphs.at(-1)), count: paragraphs.length };
  }, { source: url + "docx.js", bytes });
  assert.match(result.first, /試運転を終えた/);
  assert.match(result.last, /記録1600/);
  assert.equal(result.count, 1600);
});
