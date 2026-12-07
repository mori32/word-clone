import assert from "node:assert/strict";
import { mkdtemp, readFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

const w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const w14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const end = id => `<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const start = id => `<w:commentRangeStart w:id="${id}"/>`;
const text = value => `<w:r><w:t>${value}</w:t></w:r>`;
const settled = '#pages[data-layout="complete"]';

function reviewed(body) {
  const contents = unzipSync(fixture(body));
  contents["word/_rels/document.xml.rels"] = strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="comments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>' +
    '<Relationship Id="extended" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>' +
    '<Relationship Id="ids" Type="http://schemas.microsoft.com/office/2016/09/relationships/commentsIds" Target="commentsIds.xml"/>' +
    '<Relationship Id="extensible" Type="http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible" Target="commentsExtensible.xml"/>' +
    '</Relationships>');
  contents["word/comments.xml"] = strToU8(`<w:comments xmlns:w="${w}" xmlns:w14="${w14}">` +
    '<w:comment w:id="0" w:author="作成者"><w:p w14:paraId="AAAAAAAA"><w:r><w:t>注記A</w:t></w:r></w:p></w:comment>' +
    '<w:comment w:id="1" w:author="返信者"><w:p w14:paraId="BBBBBBBB"><w:r><w:t>返信A</w:t></w:r></w:p></w:comment>' +
    '<w:comment w:id="2" w:author="別作成者"><w:p w14:paraId="CCCCCCCC"><w:r><w:t>注記B</w:t></w:r></w:p></w:comment>' +
    '</w:comments>');
  contents["word/commentsExtended.xml"] = strToU8('<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">' +
    '<w15:commentEx w15:paraId="AAAAAAAA"/><w15:commentEx w15:paraId="BBBBBBBB" w15:paraIdParent="AAAAAAAA"/>' +
    '<w15:commentEx w15:paraId="CCCCCCCC"/></w15:commentsEx>');
  contents["word/commentsIds.xml"] = strToU8('<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid">' +
    '<w16cid:commentId w16cid:paraId="AAAAAAAA" w16cid:durableId="11111111"/>' +
    '<w16cid:commentId w16cid:paraId="BBBBBBBB" w16cid:durableId="22222222"/>' +
    '<w16cid:commentId w16cid:paraId="CCCCCCCC" w16cid:durableId="33333333"/></w16cid:commentsIds>');
  contents["word/commentsExtensible.xml"] = strToU8('<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">' +
    '<w16cex:commentExtensible w16cex:durableId="11111111"/>' +
    '<w16cex:commentExtensible w16cex:durableId="22222222"/>' +
    '<w16cex:commentExtensible w16cex:durableId="33333333"/></w16cex:commentsExtensible>');
  return contents;
}

async function open(t, contents) {
  const downloadsPath = await mkdtemp(join(run, "b8-chrome-"));
  const app = await startChrome(t, { downloadsPath });
  await app.page.goto(app.url);
  await app.page.locator('main[data-state="ready"]').waitFor();
  await app.page.locator("#document-file").setInputFiles({ name: "B8.docx", mimeType: docType, buffer: Buffer.from(zipSync(contents)) });
  await app.page.locator(settled).waitFor();
  return app;
}

async function select(row, from, to = from) {
  await row.evaluate((element, { from, to }) => {
    function pointer(offset) {
      const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (offset <= node.length) return [node, offset];
        offset -= node.length;
      }
      return [element, element.childNodes.length];
    }
    element.focus({ preventScroll: true });
    getSelection().setBaseAndExtent(...pointer(from), ...pointer(to));
  }, { from, to });
}

async function save(page) {
  const pending = page.waitForEvent("download");
  await page.getByRole("button", { name: "保存", exact: true }).click();
  return unzipSync(await readFile(await (await pending).path()));
}

const timeout = 30_000;

test("B8 Chrome: paragraph splitting moves the comment anchors with the text and preserves revisions", { timeout }, async (t) => {
  const revision = '<w:p><w:del w:id="6" w:author="別"><w:r><w:delText>変更前</w:delText></w:r></w:del>' +
    '<w:ins w:id="7" w:author="別"><w:r><w:t>変更後</w:t></w:r></w:ins></w:p>';
  const contents = reviewed(`<w:p>${text("前")}${start(0)}${text("対象")}${end(0)}${text("後")}</w:p>` + revision);
  const { page, errors } = await open(t, contents);
  await select(page.locator(".doc-row").first(), 1);
  await page.keyboard.press("Enter");
  await page.locator(settled).waitFor();
  const output = await save(page);
  const body = strFromU8(output["word/document.xml"]);
  assert.match(body, /前<\/w:t><\/w:r><\/w:p><w:p><w:commentRangeStart w:id="0"\/><w:r><w:t>対象<\/w:t><\/w:r><w:commentRangeEnd w:id="0"\/>/u);
  assert.ok(body.includes(revision));
  for (const name of Object.keys(contents).filter((name) => name.includes("comments"))) assert.deepEqual(output[name], contents[name]);
  assert.deepEqual(errors, []);
});

test("B8 Chrome: removing a whole range removes its replies and IDs, and one Undo restores every part", { timeout }, async (t) => {
  const contents = reviewed(`<w:p>${text("前")}${start(0)}${text("対象")}${end(0)}${text("後")}</w:p>` +
    `<w:p>${start(2)}${text("別の対象")}${end(2)}</w:p>`);
  const { page, errors } = await open(t, contents);
  await select(page.locator(".doc-row").first(), 1, 3);
  await page.keyboard.press("Delete");
  await page.locator(settled).waitFor();
  const after = await save(page);
  const body = strFromU8(after["word/document.xml"]);
  assert.doesNotMatch(body, /comment(?:RangeStart|RangeEnd|Reference) w:id="0"/u);
  assert.match(body, /commentRangeStart w:id="2"/u);
  assert.doesNotMatch(strFromU8(after["word/comments.xml"]), /注記A|返信A/u);
  assert.match(strFromU8(after["word/comments.xml"]), /注記B/u);
  assert.doesNotMatch(strFromU8(after["word/commentsExtended.xml"]), /AAAAAAAA|BBBBBBBB/u);
  assert.doesNotMatch(strFromU8(after["word/commentsIds.xml"]), /11111111|22222222/u);
  assert.doesNotMatch(strFromU8(after["word/commentsExtensible.xml"]), /11111111|22222222/u);
  assert.match(strFromU8(after["word/commentsExtensible.xml"]), /33333333/u);
  await page.getByRole("button", { name: "元に戻す" }).click();
  await page.locator(settled).waitFor();
  const undone = await save(page);
  assert.deepEqual(undone, contents);
  await page.getByRole("button", { name: "やり直す" }).click();
  await page.locator(settled).waitFor();
  assert.deepEqual(await save(page), after);
  assert.deepEqual(errors, []);
});

test("B8 Chrome: a partially deleted cross-paragraph comment remains on the surviving text", { timeout }, async (t) => {
  const contents = reviewed(`<w:p>${text("前")}${start(0)}${text("残る")}</w:p>` +
    `<w:p>${text("削除対象")}${end(0)}${text("末尾")}</w:p>` + paragraph("最後"));
  const { page, errors } = await open(t, contents);
  await select(page.locator(".doc-row").first(), 3);
  await page.keyboard.press("Control+Shift+End");
  await page.keyboard.press("Delete");
  await page.locator(settled).waitFor();
  assert.deepEqual(await page.locator(".doc-row").allTextContents(), ["前残る"]);
  const after = await save(page);
  const body = strFromU8(after["word/document.xml"]);
  assert.match(body, /<w:commentRangeStart w:id="0"\/><w:r><w:t>残る<\/w:t><\/w:r><w:commentRangeEnd w:id="0"\/><w:r><w:commentReference w:id="0"\/><\/w:r>/u);
  assert.deepEqual(after["word/comments.xml"], contents["word/comments.xml"]);
  assert.deepEqual(errors, []);
});
