import assert from "node:assert/strict";
import test from "node:test";
import { configureFormatting } from "../app/document-format.js";
import { caretAt, createTextSession } from "../app/text-edit.js";

const span = (a, i, b = a, j = i) => ({ anchor: { blockId: a, offset: i }, focus: { blockId: b, offset: j } });
const text = (value, id = 10) => ({ kind: "text", id, text: value });
const run = (value, id = 20, format = {}) => ({ kind: "run", id, children: [text(value, id + 100)], format });
const para = (id, value, format = {}) => ({ kind: "paragraph", id, format, children: [run(value, id + 20)] });
const content = (model) => model.blocks.map((block) => block.children.flatMap((item) => item.children?.map((n) => n.text ?? "") ?? []).join(""));

function setup(blocks) {
  const model = configureFormatting({
    blocks, numbering: new Map(),
    styles: {
      definitions: new Map([["Custom", { name: "独自", type: "paragraph", paragraph: {}, run: { italic: true } }]]),
      paragraph: {}, run: {},
    },
  });
  return { model, session: createTextSession(model) };
}

test("B2 model: a reversed multi-paragraph selection copies and deletes the same range in one operation", () => {
  const { model, session } = setup([para(1, "先頭末尾"), para(2, "中間"), para(3, "最後の文")]);
  const selected = span(3, 2, 1, 2);
  assert.equal(session.copySelection(selected), "末尾\n中間\n最後");
  assert.deepEqual(session.replaceSelection(selected, ""), caretAt(1, 2));
  assert.deepEqual(content(model), ["先頭の文"]);
  assert.equal(session.history.length, 1);
  assert.deepEqual(session.undo(), selected);
  assert.deepEqual(content(model), ["先頭末尾", "中間", "最後の文"]);
  assert.deepEqual(session.redo(), caretAt(1, 2));
  assert.deepEqual(content(model), ["先頭の文"]);
});

test("B2 model: character formatting splits only the selected pieces and toggles inherited formatting", () => {
  const { model, session } = setup([para(1, "甲乙丙丁", { style: "Custom" }), para(2, "戊己庚辛")]);
  session.characterFormat(span(1, 1, 2, 2), "bold");
  assert.deepEqual(model.blocks.map((block) => block.children.map((n) => [n.children[0].text, n.format.bold])), [
    [["甲", undefined], ["乙丙丁", true]], [["戊己", true], ["庚辛", undefined]],
  ]);
  session.characterFormat(span(1, 1, 1, 3), "italic");
  assert.deepEqual(model.blocks[0].children.map((n) => [n.children[0].text, n.format.italic]), [
    ["甲", undefined], ["乙丙", false], ["丁", undefined],
  ]);
  assert.deepEqual(content(model), ["甲乙丙丁", "戊己庚辛"]);
});

test("B2 model: applying a paragraph style and toggling bullets leaves a zero-width ending paragraph alone", () => {
  const { model, session } = setup([para(1, "一番"), para(2, "二番"), para(3, "三番")]);
  const range = span(1, 0, 3, 0);
  session.paragraphFormat(range, "style", "Custom");
  session.paragraphFormat(range, "bullet");
  assert.deepEqual(model.blocks.map(({ format }) => format.style), ["Custom", "Custom", undefined]);
  assert.deepEqual(model.blocks.map(({ format }) => format.numberingId), [model.bulletId, model.bulletId, undefined]);
  session.paragraphFormat(range, "bullet");
  assert.deepEqual(model.blocks.map(({ format }) => format.numberingId), ["0", "0", undefined]);
});

test("B2 model: paragraph splitting, multiline paste and joining preserve the unaffected text", () => {
  const { model, session } = setup([para(1, "前😀後"), para(2, "次")]);
  const next = session.replaceSelection(caretAt(1, 3), "\n");
  assert.deepEqual(content(model), ["前😀", "後", "次"]);
  assert.equal(next.focus.offset, 0);
  session.replaceSelection(next, "一\r\n二");
  assert.deepEqual(content(model), ["前😀", "一", "二後", "次"]);
  const id = model.blocks[1].id;
  session.replaceSelection(span(1, 3, id, 0), "");
  assert.deepEqual(content(model), ["前😀一", "二後", "次"]);
});

test("B2 model: selecting across unsupported blocks cannot delete or relocate those blocks", () => {
  const table = { kind: "opaque", id: 2, name: "tbl" };
  const { model, session } = setup([para(1, "先頭"), table, para(3, "末尾")]);
  assert.equal(session.replaceSelection(span(1, 0, 3, 2), ""), undefined);
  assert.equal(model.blocks[1], table);
  assert.equal(session.history.length, 0);
});

test("B2 model: uses grapheme boundaries and keeps exactly 100 undoable changes", () => {
  const { model, session } = setup([para(1, "👩‍💻ば")]);
  assert.deepEqual(session.move({ blockId: 1, offset: 0 }, 1), { blockId: 1, offset: 5 });
  assert.deepEqual(session.move({ blockId: 1, offset: 7 }, -1), { blockId: 1, offset: 5 });
  for (let index = 0; index < 101; index += 1) {
    assert.ok(session.replace({ blockId: 1, start: index, end: index, text: "あ" }));
  }
  assert.equal(session.history.length, 100);
  for (let index = 0; index < 100; index += 1) assert.ok(session.undo());
  assert.equal(session.undo(), undefined);
  assert.deepEqual(content(model), ["あ👩‍💻ば"]);
  for (let index = 0; index < 100; index += 1) assert.ok(session.redo());
  assert.deepEqual(content(model), ["あ".repeat(101) + "👩‍💻ば"]);
  session.undo();
  session.replace({ blockId: 1, start: 0, end: 0, text: "新" });
  assert.equal(session.redo(), undefined);
});
