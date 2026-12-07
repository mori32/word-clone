import assert from "node:assert/strict";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

const ns = "http://schemas.openxmlformats.org";
const relationships = `${ns}/officeDocument/2006/relationships`;
const ready = '#pages[data-layout="complete"]';
const pixel = new Uint8Array(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jS5sAAAAASUVORK5CYII=", "base64"));

function objects(body, geometry) {
  const parts = unzipSync(fixture(body, geometry));
  parts["word/document.xml"] = strToU8(strFromU8(parts["word/document.xml"]).replace("<w:document ",
    `<w:document xmlns:r="${relationships}" xmlns:wp="${ns}/drawingml/2006/wordprocessingDrawing" ` +
    `xmlns:a="${ns}/drawingml/2006/main" xmlns:pic="${ns}/drawingml/2006/picture" `));
  parts["[Content_Types].xml"] = strToU8(`<Types xmlns="${ns}/package/2006/content-types">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="png" ContentType="image/png"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '</Types>');
  parts["word/_rels/document.xml.rels"] = strToU8(`<Relationships xmlns="${ns}/package/2006/relationships">` +
    `<Relationship Id="pictured" Type="${relationships}/image" Target="media/image.png"/>` +
    `<Relationship Id="linked" Type="${relationships}/image" Target="https://example.invalid/reference.png" TargetMode="External"/>` +
    '</Relationships>');
  parts["word/media/image.png"] = pixel;
  return parts;
}

function drawing({ external = false, width = 48, height = 32 } = {}) {
  const size = `cx="${width * 9525}" cy="${height * 9525}"`;
  const picture = `<wp:docPr id="1" name="確認画像"/><wp:cNvGraphicFramePr/><a:graphic>` +
    `<a:graphicData uri="${ns}/drawingml/2006/picture"><pic:pic>` +
    '<pic:nvPicPr><pic:cNvPr id="0" name="image.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>' +
    `<a:blip ${external ? 'r:link="linked"' : 'r:embed="pictured"'}/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>` +
    `<a:xfrm><a:off x="0" y="0"/><a:ext ${size}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    '</pic:spPr></pic:pic></a:graphicData></a:graphic>';
  const frame = external ? '<wp:anchor distT="0" distB="0" distL="95250" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>' +
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
    `<wp:extent ${size}/><wp:wrapSquare wrapText="bothSides"/>${picture}</wp:anchor>` :
    `<wp:inline><wp:extent ${size}/>${picture}</wp:inline>`;
  return `<w:r><w:drawing>${frame}</w:drawing></w:r>`;
}

function table(rowCount, height = 0, fixed = false) {
  const rows = Array.from({ length: rowCount }, (_, index) => `<w:tr><w:trPr><w:trHeight w:val="${height}"/></w:trPr>` +
    `<w:tc>${paragraph(`項目${index + 1}`)}</w:tc><w:tc>${paragraph(`内容${index + 1}`)}</w:tc></w:tr>`).join("");
  return '<w:tbl><w:tblPr><w:tblW w:w="4800" w:type="dxa"/>' + (fixed ? '<w:tblLayout w:type="fixed"/>' : '') + '</w:tblPr>' +
    `<w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="3360"/></w:tblGrid>${rows}</w:tbl>`;
}

async function open(t, parts, setup) {
  const directory = await mkdtemp(join(run, "b7-chrome-"));
  const app = await startChrome(t, { downloadsPath: directory });
  await app.page.goto(app.url);
  await app.page.locator('main[data-state="ready"]').waitFor();
  if (setup) await setup(app.page);
  await app.page.locator("#document-file").setInputFiles({ name: "B7.docx", mimeType: docType, buffer: Buffer.from(zipSync(parts)) });
  await app.page.locator(ready).waitFor();
  return { ...app, directory };
}

async function download(page) {
  const future = page.waitForEvent("download");
  await page.getByRole("button", { name: "保存", exact: true }).click();
  return await readFile(await (await future).path());
}

const timeout = 30_000;

test("B7 Chrome: table dimensions reserve space and rows continue on subsequent pages", { timeout }, async (t) => {
  const input = objects(paragraph("表の前") + table(3, 750, true) + paragraph("表の後"), { height: 2200, margin: 300 });
  const { page, errors } = await open(t, input);
  const rows = page.locator(".doc-table-row");
  assert.deepEqual(await rows.allTextContents(), ["項目1内容1", "項目2内容2", "項目3内容3"]);
  const layout = await rows.evaluateAll((items) => items.map((item) => {
    const cells = [...item.querySelectorAll("td")].map((cell) => Math.round(cell.getBoundingClientRect().width));
    return { page: item.closest(".printed-page").dataset.pageNumber, height: item.clientHeight, cells };
  }));
  assert.deepEqual(layout.map(({ page }) => page), ["1", "2", "2"]);
  assert.ok(layout.every(({ height, cells }) => height >= 50 &&
    Math.abs(cells[0] - 96) <= 1 && Math.abs(cells[1] - 224) <= 1), JSON.stringify(layout));
  assert.equal(await rows.first().getAttribute("contenteditable"), null);
  assert.deepEqual(errors, []);
});

test("B7 Chrome: embedded images use the packaged bytes and keep their original DOCX dimensions", { timeout }, async (t) => {
  const inline = `<w:p><w:r><w:t>画像前</w:t></w:r>${drawing()}<w:r><w:t>画像後</w:t></w:r></w:p>`;
  const input = objects(paragraph("本文前") + table(1) + inline + paragraph("本文後"));
  const { page, directory, errors, external } = await open(t, input);
  const image = page.getByRole("img", { name: "確認画像" });
  await image.waitFor();
  await page.waitForFunction(() => document.querySelector('.doc-picture img')?.naturalWidth === 1);
  assert.deepEqual(await image.evaluate((node) => [node.clientWidth, node.clientHeight, node.src.startsWith("blob:")]), [48, 32, true]);
  await page.getByText("本文前", { exact: true }).click();
  await page.keyboard.press("End");
  await page.keyboard.insertText("編集");
  await page.locator(ready).waitFor();
  const bytes = await download(page);
  const parts = unzipSync(bytes);
  assert.match(strFromU8(parts["word/document.xml"]), /本文前編集/u);
  assert.ok(strFromU8(parts["word/document.xml"]).includes(inline));
  assert.deepEqual(parts["word/media/image.png"], pixel);
  assert.deepEqual(parts["word/_rels/document.xml.rels"], input["word/_rels/document.xml.rels"]);
  await writeFile(join(directory, "objects.docx"), bytes, { flag: "wx" });
  assert.deepEqual(external, []);
  assert.deepEqual(errors, []);
  t.diagnostic(directory);
});

test("B7 Chrome: an offline linked image keeps its frame, position and text wrapping", { timeout }, async (t) => {
  const text = "画像の横を本文が回り込むことを確認します。".repeat(4);
  const body = `<w:p>${drawing({ external: true, width: 100, height: 55 })}<w:r><w:t>${text}</w:t></w:r></w:p>` + paragraph(text);
  const input = objects(body, { width: 4500, margin: 300 });
  const { page, errors, external } = await open(t, input, (page) => page.context().setOffline(true));
  const picture = page.getByRole("img", { name: "リンク画像" });
  assert.deepEqual(await picture.evaluate((node) => [node.clientWidth, node.clientHeight,
    Math.round(node.getBoundingClientRect().right - node.closest(".printed-body").getBoundingClientRect().right)]), [98, 53, 0]);
  const rows = page.locator(".doc-row");
  const id = await rows.first().getAttribute("data-block-id");
  const wrapped = await page.locator(`.doc-row[data-block-id="${id}"]`).allTextContents();
  const normal = await page.locator(`.doc-row:not([data-block-id="${id}"])`).allTextContents();
  assert.equal(wrapped.join(""), text);
  assert.equal(normal.join(""), text);
  assert.ok(wrapped[0].length < normal[0].length);
  assert.deepEqual(external, []);
  assert.deepEqual(errors, []);
});

test("B7 Chrome: preserves vertical writing, merge fields and embedded parts when editing horizontal text", { timeout }, async (t) => {
  const sectionEnd = '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>横書きの末尾</w:t></w:r></w:p>';
  const field = '<w:p><w:fldSimple w:instr=" MERGEFIELD Contact "><w:r><w:t>«Contact»</w:t></w:r></w:fldSimple></w:p>';
  const embedded = '<w:p><w:r><w:object><o:OLEObject r:id="embedded"/></w:object></w:r></w:p>';
  const input = objects(paragraph("横書き本文") + field + embedded + sectionEnd + paragraph("縦書き本文"));
  input["word/document.xml"] = strToU8(strFromU8(input["word/document.xml"]).replace("<w:document ",
    '<w:document xmlns:o="urn:schemas-microsoft-com:office:office" ').replace(/<\/w:sectPr>(?=\s*<\/w:body>)/u,
    '<w:textDirection w:val="tbRl"/></w:sectPr>'));
  input["word/_rels/document.xml.rels"] = strToU8(strFromU8(input["word/_rels/document.xml.rels"]).replace("</Relationships>",
    `<Relationship Id="embedded" Type="${relationships}/oleObject" Target="embeddings/element.bin"/></Relationships>`));
  input["word/embeddings/element.bin"] = Uint8Array.of(1, 2, 3, 4);
  const { page, errors } = await open(t, input);
  assert.equal(await page.getByText("縦書きのため編集対象外", { exact: true }).count(), 1);
  await page.keyboard.press("Control+f");
  await page.locator("#search-query").fill("縦書き本文");
  assert.equal(await page.locator("#search-count").textContent(), "0 件");
  await page.keyboard.press("Escape");
  await page.getByText("横書き本文", { exact: true }).click();
  await page.keyboard.press("End");
  await page.keyboard.insertText("追記");
  await page.locator(ready).waitFor();
  const output = unzipSync(await download(page));
  const xml = strFromU8(output["word/document.xml"]);
  for (const piece of ["横書き本文追記", field, embedded, "縦書き本文", '<w:textDirection w:val="tbRl"/>']) {
    assert.ok(xml.includes(piece), piece);
  }
  for (const name of ["word/embeddings/element.bin", "word/_rels/document.xml.rels"]) {
    assert.deepEqual(output[name], input[name]);
  }
  assert.deepEqual(errors, []);
});
