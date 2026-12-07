import assert from "node:assert/strict";
import test from "node:test";
import { createTextSession } from "../app/text-edit.js";

const source = { part: "word/document.xml", path: [0, 1, 1] };
const text = (id, value) => ({ id, kind: "text", text: value, source });
const run = (id, children, format = {}) => ({ id, kind: "run", children, format });

function document(children) {
  const block = { id: 1, kind: "paragraph", format: {}, source, children };
  const model = { blocks: [block] };
  return { model, block, editor: createTextSession(model) };
}

test("A5 model: a confirmation replaces the selected text once and keeps run formatting and source positions", () => {
  const before = text(3, "前の文");
  const emphasis = text(5, "後半でした");
  const { model, block, editor } = document([run(2, [before]), run(4, [emphasis], { bold: true })]);
  assert.equal(editor.replace({ blockId: 1, start: 1, end: 5, text: "日本語" }), true);
  const after = model.blocks[0];
  assert.equal(after.id, block.id);
  assert.equal(after.source, source);
  assert.deepEqual(after.children[0].children, [text(3, "前日本語")]);
  assert.deepEqual(after.children[1].children, [text(5, "でした")]);
  assert.deepEqual(after.children[1].format, { bold: true });
  assert.equal(editor.history.length, 1);
  assert.equal(editor.history[0].before, block);
  assert.equal(editor.history[0].after, after);
  assert.deepEqual(block.children.map((child) => child.children[0].text), ["前の文", "後半でした"]);
});

test("A5 model: counted breaks and UTF-16 positions preserve untouched inline elements", () => {
  const pageBreak = { id: 4, kind: "break", breakType: "page", source };
  const opaque = { id: 5, kind: "opaque", name: "drawing", source };
  const { model, editor } = document([run(2, [text(3, "A😀"), pageBreak, opaque, text(6, "後半")])]);
  assert.equal(editor.replace({ blockId: 1, start: 4, end: 4, text: "日本" }), true);
  assert.deepEqual(model.blocks[0].children[0].children, [text(3, "A😀"), pageBreak, opaque, text(6, "日本後半")]);
  assert.equal(editor.replace({ blockId: 1, start: 3, end: 4, text: "" }), false);
  assert.equal(editor.history.length, 1);
});

test("A5 model: edits at an empty position between two inline breaks retain the breaks", () => {
  const breaks = [3, 4].map((id) => ({ id, kind: "break", breakType: "textWrapping", source }));
  const { model, editor } = document([run(2, breaks)]);
  assert.equal(editor.replace({ blockId: 1, start: 1, end: 1, text: "空行" }), true);
  assert.deepEqual(model.blocks[0].children[0].children, [breaks[0], { id: -1, kind: "text", text: "空行" }, breaks[1]]);
});

test("A5 model: creates a run in an empty paragraph and does not record no-op edits", () => {
  const { model, block, editor } = document([]);
  assert.equal(editor.replace({ blockId: 1, start: 0, end: 0, text: "" }), false);
  assert.equal(editor.replace({ blockId: 1, start: 0, end: 10, text: "範囲外" }), false);
  assert.equal(model.blocks[0], block);
  assert.equal(editor.replace({ blockId: 1, start: 0, end: 0, text: "入力" }), true);
  assert.equal(model.blocks[0].children[0].children[0].text, "入力");
  assert.equal(editor.replace({ blockId: 1, start: 0, end: 2, text: "入力" }), false);
  assert.equal(editor.history.length, 1);
});
