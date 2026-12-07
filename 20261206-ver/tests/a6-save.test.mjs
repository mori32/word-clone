import assert from "node:assert/strict";
import { mkdtemp, readFile } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { run, startChrome } from "./chrome.mjs";
import { docType, fixture, paragraph } from "./docx-fixture.mjs";

const mainPart = "body/main.xml";
const w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const packageRels = "http://schemas.openxmlformats.org/package/2006/relationships";
const wordXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${w}" xmlns:r="${r}"
  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
  xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
  xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
 <w:body>
  <w:p w14:paraId="B0000001"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
    <w:r><w:rPr><w:rFonts w:ascii="Meiryo"/><w:b/><w:sz w:val="34"/></w:rPr><w:t>前の文</w:t></w:r>
    <w:r><w:rPr><w:i/></w:rPr><w:t>後半</w:t></w:r></w:p>
  <w:p w14:paraId="B0000002"><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
    <w:commentRangeStart w:id="0"/><w:r><w:t>変更していない箇条書き</w:t></w:r><w:commentRangeEnd w:id="0"/>
    <w:r><w:commentReference w:id="0"/></w:r></w:p>
  <!-- Preserve markup outside the edited text. -->
  <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>
  <w:p><w:r><w:t>表の内容</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
  <w:p w14:paraId="B0000003"><w:ins w:id="1" w:author="試験"><w:r><w:t>既存の変更履歴</w:t></w:r></w:ins></w:p>
  <w:p><w:r><w:drawing><wp:inline><wp:extent cx="9525" cy="9525"/><wp:docPr id="1" name="Picture 1"/>
   <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>
    <pic:nvPicPr><pic:cNvPr id="0" name="picture.png"/><pic:cNvPicPr/></pic:nvPicPr>
    <pic:blipFill><a:blip r:embed="pict"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
    <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
   </pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>
  <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:left="1080" w:right="1080" w:top="1080" w:bottom="1080"/></w:sectPr>
 </w:body>
</w:document>`;

function richPackage() {
  return zipSync({
    "[Content_Types].xml": strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>
    <Override PartName="/${mainPart}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
    <Override PartName="/body/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
    <Override PartName="/body/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
    <Override PartName="/body/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
    </Types>`),
    "_rels/.rels": strToU8(`<Relationships xmlns="${packageRels}">
      <Relationship Id="main" Type="${r}/officeDocument" Target="/${mainPart}"/>
      </Relationships>`),
    [mainPart]: strToU8(wordXml),
    "body/_rels/main.xml.rels": strToU8(`<Relationships xmlns="${packageRels}">
      <Relationship Id="styles" Type="${r}/styles" Target="styles.xml"/>
      <Relationship Id="numbering" Type="${r}/numbering" Target="numbering.xml"/>
      <Relationship Id="comments" Type="${r}/comments" Target="comments.xml"/>
      <Relationship Id="pict" Type="${r}/image" Target="media/picture.png"/>
      </Relationships>`),
    "body/styles.xml": strToU8(`<w:styles xmlns:w="${w}"><w:style w:styleId="Heading1" w:type="paragraph">
      <w:name w:val="heading 1"/></w:style></w:styles>`),
    "body/numbering.xml": strToU8(`<w:numbering xmlns:w="${w}"><w:abstractNum w:abstractNumId="0">
      <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>
      </w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`),
    "body/comments.xml": strToU8(`<w:comments xmlns:w="${w}"><w:comment w:id="0" w:author="試験">
      <w:p><w:r><w:t>元のコメント</w:t></w:r></w:p></w:comment></w:comments>`),
    "body/media/picture.png": Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a82YAAAAASUVORK5CYII=", "base64"),
  });
}

async function openEditor(t, bytes, options = {}) {
  const downloadsPath = await mkdtemp(join(run, "a6-downloads-"));
  const session = await startChrome(t, { downloadsPath, ...options });
  const { page, url } = session;
  await page.goto(url);
  await page.locator('main[data-state="ready"]').waitFor();
  await page.locator("#document-file").setInputFiles({
    name: "編集試験.docx", mimeType: docType, buffer: Buffer.from(bytes),
  });
  await page.locator('#pages[data-layout="complete"]').waitFor();
  return { ...session, row: page.locator(".doc-row").first(), save: page.getByRole("button", { name: "保存", exact: true }) };
}

async function selectText(row, start, end = start) {
  await row.evaluate((element, { start, end }) => {
    function point(offset) {
      const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
      let current;
      while ((current = walker.nextNode())) {
        if (offset <= current.length) return [current, offset];
        offset -= current.length;
      }
      return [element, element.childNodes.length];
    }
    element.focus();
    getSelection().setBaseAndExtent(...point(start), ...point(end));
  }, { start, end });
}

async function typeAt(page, row, start, text, end = start) {
  await selectText(row, start, end);
  await page.keyboard.insertText(text);
}

async function readDownload(event) {
  const download = await event;
  assert.equal(await download.failure(), null);
  assert.equal(download.suggestedFilename(), "編集試験.docx");
  return readFile(await download.path());
}

async function saveAndRead(page, button) {
  const event = page.waitForEvent("download");
  await button.click();
  return readDownload(event);
}

function xml(bytes, part = "word/document.xml") {
  return strFromU8(unzipSync(bytes)[part]);
}

test("A6: edited DOCX keeps run formatting, untouched XML and all other parts", { timeout: 25_000 }, async (t) => {
  const original = richPackage();
  const { page, row, save, errors, external } = await openEditor(t, original);
  await typeAt(page, row, 1, " 日本語 & < ", 3);
  const output = await saveAndRead(page, save);
  const sourceParts = unzipSync(original);
  const parts = unzipSync(output);
  assert.deepEqual(Object.keys(parts).sort(), Object.keys(sourceParts).sort());
  for (const [name, value] of Object.entries(parts)) {
    if (name !== mainPart) assert.deepEqual(value, sourceParts[name], name);
  }
  const contents = xml(output, mainPart);
  assert.match(contents, /^<\?xml version="1.0" encoding="UTF-8" standalone="yes"\?>/);
  assert.match(contents, /mc:Ignorable="w14 w15"/);
  assert.match(contents, /xmlns:w15="http:\/\/schemas\.microsoft\.com\/office\/word\/2012\/wordml"/);
  assert.match(contents, /<a:blip r:embed="pict"\s*\/>/);
  assert.match(contents, /<w:pStyle w:val="Heading1"\s*\/>/);
  assert.match(contents, /<w:rFonts w:ascii="Meiryo"\s*\/><w:b\s*\/><w:sz w:val="34"\s*\/>/);
  assert.match(contents, /<w:t xml:space="preserve">前 日本語 &amp; &lt; <\/w:t>/);
  assert.match(contents, /<w:i\s*\/><\/w:rPr><w:t>後半<\/w:t>/);
  assert.match(contents, /<!-- Preserve markup outside the edited text\. -->/);
  const untouched = await page.evaluate(({ before, after, ns }) => {
    function untouchedParts(source) {
      const document = new DOMParser().parseFromString(source, "application/xml");
      const body = document.getElementsByTagNameNS(ns, "body")[0];
      return [...body.children].slice(1).map((element) => new XMLSerializer().serializeToString(element));
    }
    return [untouchedParts(before), untouchedParts(after)];
  }, { before: wordXml, after: contents, ns: w });
  assert.deepEqual(...untouched);

  await page.locator("#document-file").setInputFiles({ name: "保存後.docx", mimeType: docType, buffer: output });
  await page.locator("#document-name").filter({ hasText: "保存後.docx" }).waitFor();
  await page.locator('#pages[data-layout="complete"]').waitFor();
  assert.equal(await row.textContent(), "前 日本語 & < 後半");
  assert.deepEqual(errors, []);
  assert.deepEqual(external, []);
});

test("A6: an unchanged document is downloaded byte for byte", { timeout: 25_000 }, async (t) => {
  const original = richPackage();
  const { page, save } = await openEditor(t, original);
  assert.deepEqual(await saveAndRead(page, save), Buffer.from(original));
});

test("A6: editing and file switching stay locked until the real Worker result is handed off", { timeout: 25_000 }, async (t) => {
  const { page, row, save } = await openEditor(t, fixture(paragraph("保存前の本文")));
  await typeAt(page, row, 0, "確定。");
  await page.evaluate(() => {
    const OriginalWorker = window.Worker;
    window.saveProbe = { pending: false };
    window.Worker = class extends OriginalWorker {
      constructor(url, options) {
        super(url, options);
        if (new URL(url, location.href).pathname.endsWith("/save-worker.js")) {
          this.addEventListener("message", (event) => {
            event.stopImmediatePropagation();
            const result = event.data;
            saveProbe.pending = true;
            saveProbe.release = () => this.dispatchEvent(new MessageEvent("message", { data: result }));
          }, { once: true });
        }
      }
    };
  });

  const saved = page.waitForEvent("download");
  await save.click();
  await page.waitForFunction(() => window.saveProbe.pending);
  assert.equal(await page.locator("main").getAttribute("data-save-state"), "saving");
  assert.equal(await row.getAttribute("contenteditable"), "false");
  assert.equal(await save.isEnabled(), false);
  assert.equal(await page.getByRole("button", { name: "ファイルを開く" }).isEnabled(), false);
  await page.keyboard.insertText("混入");
  const refused = await row.evaluate((element) => {
    const input = new InputEvent("beforeinput", { inputType: "insertText", data: "混入", cancelable: true, bubbles: true });
    element.dispatchEvent(input);
    return input.defaultPrevented;
  });
  assert.equal(refused, true);
  await page.locator("#document-file").setInputFiles({
    name: "別の文書.docx", mimeType: docType, buffer: Buffer.from(fixture(paragraph("別の本文"))),
  });
  assert.equal(await row.textContent(), "確定。保存前の本文");

  await page.evaluate(() => saveProbe.release());
  const output = await readDownload(saved);
  assert.match(xml(output), /確定。保存前の本文/);
  assert.doesNotMatch(xml(output), /混入|別の本文/);
  assert.equal(await page.locator("main").getAttribute("data-save-state"), "complete");
  assert.equal(await row.getAttribute("contenteditable"), "plaintext-only");
  assert.equal(await save.isEnabled(), true);
});

test("A6: clicking Save discards unconfirmed Japanese IME text and restores the selected characters", { timeout: 25_000 }, async (t) => {
  const { page, row, save, errors } = await openEditor(t, fixture(paragraph("前の文後半")));
  const cdp = await page.context().newCDPSession(page);
  await typeAt(page, row, 0, "確定。");
  await page.locator('#pages[data-layout="complete"]').waitFor();
  await selectText(row, 4, 6);
  await cdp.send("Input.imeSetComposition", { text: "みかくてい", selectionStart: 5, selectionEnd: 5 });
  assert.equal(await row.textContent(), "確定。前みかくてい後半");
  await page.evaluate(() => { window.oldImeRow = document.activeElement; });

  const output = await saveAndRead(page, save);
  assert.match(xml(output), /確定。前の文後半/);
  assert.doesNotMatch(xml(output), /みかくてい/);
  assert.equal(await row.textContent(), "確定。前の文後半");
  assert.equal(await page.evaluate(() => oldImeRow.isConnected), false);
  assert.equal(await page.evaluate(() => getSelection().toString()), "の文");
  await row.evaluate((element) => {
    element.dispatchEvent(new CompositionEvent("compositionend", { data: "遅延文字", bubbles: true }));
  });
  assert.equal(await row.textContent(), "確定。前の文後半");
  await cdp.send("Input.imeSetComposition", { text: "にほん", selectionStart: 3, selectionEnd: 3 });
  await cdp.send("Input.insertText", { text: "日本" });
  assert.match(xml(await saveAndRead(page, save)), /確定。前日本後半/);
  assert.deepEqual(errors, []);
});

test("A6: a generation failure unlocks editing and retry downloads the retained edits", { timeout: 25_000 }, async (t) => {
  const { page, row, save, errors } = await openEditor(t, fixture(paragraph("元の本文")), { unavailableOnce: "save-worker.js" });
  await typeAt(page, row, 0, "一回目。");
  await save.click();
  await page.locator('main[data-save-state="error"]').waitFor();
  assert.match(await page.getByRole("status").textContent(), /もう一度保存/);
  assert.equal(await row.textContent(), "一回目。元の本文");
  assert.equal(await row.getAttribute("contenteditable"), "plaintext-only");
  assert.equal(await save.isEnabled(), true);
  await typeAt(page, row, 0, "再試行。");
  assert.match(xml(await saveAndRead(page, save)), /再試行。一回目。元の本文/);
  assert.deepEqual(errors, []);
});

test("A6: a failed browser handoff can be retried without losing confirmed text", { timeout: 25_000 }, async (t) => {
  const { page, row, save } = await openEditor(t, fixture(paragraph("元の行")));
  await typeAt(page, row, 0, "新しい文。");
  await page.evaluate((mime) => {
    const create = URL.createObjectURL;
    URL.createObjectURL = function (object) {
      if (object.type === mime) {
        URL.createObjectURL = create;
        throw new Error("Test: download handoff failed");
      }
      return create.call(URL, object);
    };
  }, docType);
  await save.click();
  await page.locator('main[data-save-state="error"]').waitFor();
  assert.equal(await row.textContent(), "新しい文。元の行");
  assert.equal(await row.getAttribute("contenteditable"), "plaintext-only");
  assert.match(xml(await saveAndRead(page, save)), /新しい文。元の行/);
});

test("A6: writes inserted runs and tabs and retains changes beyond the undo history limit", { timeout: 25_000 }, async (t) => {
  const bytes = fixture(`<w:p/>${paragraph("保持")}<w:p><w:r><w:t>前</w:t><w:tab/><w:t>後</w:t></w:r></w:p>`);
  const { page, url } = await openEditor(t, bytes);
  const result = await page.evaluate(async ({ url, bytes }) => {
    const { readDocx } = await import(url + "docx.js");
    const { createTextSession } = await import(url + "text-edit.js");
    const { writeDocx } = await import(url + "save-docx.js");
    const model = await readDocx(new File([Uint8Array.from(bytes)], "source.docx"));
    const editor = createTextSession(model);
    editor.replace({ blockId: model.blocks[0].id, start: 0, end: 0, text: "新規\t入力" });
    editor.replace({ blockId: model.blocks[2].id, start: 1, end: 2, text: "" });
    for (let i = 0; i < 101; i += 1) {
      editor.replace({ blockId: model.blocks[1].id, start: i, end: i, text: "続" });
    }
    return { historyLength: editor.history.length, archive: [...await writeDocx(model)] };
  }, { url, bytes: [...bytes] });
  assert.equal(result.historyLength, 100);
  const output = xml(Uint8Array.from(result.archive));
  assert.match(output, /<w:p><w:r><w:t>新規<\/w:t><w:tab\s*\/><w:t>入力<\/w:t><\/w:r><\/w:p>/);
  assert.ok(output.includes("続".repeat(101) + "保持"));
  assert.match(output, /<w:p><w:r><w:t>前<\/w:t><w:t>後<\/w:t><\/w:r><\/w:p>/);
});

test("A6: a UTF-16 source is saved with one matching UTF-8 XML declaration", { timeout: 25_000 }, async (t) => {
  const parts = unzipSync(fixture(paragraph("元の本文")));
  const source = '<?xml version="1.0" encoding="UTF-16" standalone="yes"?>' + strFromU8(parts["word/document.xml"]);
  parts["word/document.xml"] = Buffer.from("\uFEFF" + source, "utf16le");
  const { page, row, save } = await openEditor(t, zipSync(parts));
  await typeAt(page, row, 0, "変更。");
  const output = xml(await saveAndRead(page, save));
  assert.match(output, /^<\?xml version="1.0" encoding="UTF-8" standalone="yes"\?>/);
  assert.equal(output.match(/<\?xml\s/gu).length, 1);
  assert.match(output, /<w:t xml:space="preserve">変更。元の本文<\/w:t>/);
  const text = await page.evaluate((source) =>
    new DOMParser().parseFromString(source, "application/xml")
      .getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "t")[0].textContent, output);
  assert.equal(text, "変更。元の本文");
});

test("A6: saves and reopens the generated long DOCX with only its body part changed", {
  timeout: 40_000,
  skip: !process.env.WORD_CLONE_CANDIDATE,
}, async (t) => {
  const original = await readFile(process.env.WORD_CLONE_CANDIDATE);
  const { page, save, external } = await openEditor(t, original);
  const firstParagraph = page.locator(".doc-row").filter({ hasText: "試運転を終えた" });
  const before = await firstParagraph.textContent();
  await typeAt(page, firstParagraph, before.indexOf("試運転を終えた"), "本日の");
  const output = await saveAndRead(page, save);
  const originalParts = unzipSync(original);
  const parts = unzipSync(output);
  assert.deepEqual(Object.keys(parts).sort(), Object.keys(originalParts).sort());
  for (const [name, payload] of Object.entries(parts)) {
    if (name !== "word/document.xml") assert.deepEqual(payload, originalParts[name], name);
  }
  assert.match(xml(output), /本日の試運転を終えた/);
  assert.match(xml(output), /記録1600/);
  await page.locator("#document-file").setInputFiles({ name: "長文保存後.docx", mimeType: docType, buffer: output });
  await page.locator("#document-name").filter({ hasText: "長文保存後.docx" }).waitFor();
  await page.locator(".doc-row").filter({ hasText: "本日の試運転を終えた" }).waitFor();
  assert.deepEqual(external, []);
});
