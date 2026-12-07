import assert from "node:assert/strict";
import test from "node:test";
import { createTextSession } from "../app/text-edit.js";

function sample() {
  let id = 0;
  const node = (kind, properties) => ({ id: ++id, kind, ...properties });
  return {
    node,
    run: (text, format = {}) => node("run", { format, children: [node("text", { text })] }),
    paragraph: (...children) => node("paragraph", { format: {}, children }),
  };
}

const span = ({ blockId, start, end }) => [blockId, start, end];
const runs = (block) => block.children.map((run) => [run.children[0].text, run.format]);

test("B3 model: matches literal case, width, and punctuation using UTF-16 offsets", () => {
  const { run, paragraph } = sample();
  const block = paragraph(run("😀ABC abc ＡＢＣ A.C A-C"));
  const session = createTextSession({ blocks: [block] });
  assert.deepEqual(session.findMatches("ABC").map(span), [[block.id, 2, 5]]);
  assert.deepEqual(session.findMatches("abc").map(span), [[block.id, 6, 9]]);
  assert.deepEqual(session.findMatches("ＡＢＣ").map(span), [[block.id, 10, 13]]);
  assert.deepEqual(session.findMatches("A.C").map(span), [[block.id, 14, 17]]);
  assert.deepEqual(session.findMatches(""), []);
});

test("B3 model: a match across runs places the whole replacement in the first character's run", () => {
  const { run, paragraph } = sample();
  const bold = { bold: true, sizeHalfPoints: "26" };
  const italic = { italic: true };
  const block = paragraph(run("前 支払", bold), run("期限 後", italic));
  const model = { blocks: [block] };
  const session = createTextSession(model);
  const [match] = session.findMatches("支払期限");
  const { count, after } = session.replaceMatches("支払期限", "締切日", match);
  assert.equal(count, 1);
  assert.equal(after.start, "前 締切日".length);
  assert.deepEqual(runs(model.blocks[0]), [["前 締切日", bold], [" 後", italic]]);
  assert.equal(model.blocks[0].children[0].id, block.children[0].id);
});

test("B3 model: replace all rewrites adjacent and distant hits as one undo and redo", () => {
  const { node, run, paragraph } = sample();
  const first = paragraph(run("A"), run("BABA", { bold: true }), run("B末尾"));
  const table = node("opaque", { name: "tbl", source: { part: "word/document.xml" } });
  const unchanged = paragraph(run("その他"));
  const last = paragraph(run("AB", { italic: true }));
  const blocks = [first, table, unchanged, last];
  const model = { blocks: blocks.slice() };
  const session = createTextSession(model);
  assert.equal(session.replaceMatches("AB", "XABY").count, 4);
  assert.deepEqual(runs(model.blocks[0]), [["XABY", {}], ["XABYXABY", { bold: true }], ["末尾", {}]]);
  assert.deepEqual(runs(model.blocks[3]), [["XABY", { italic: true }]]);
  assert.equal(model.blocks[1], table);
  assert.equal(model.blocks[2], unchanged);
  const edited = model.blocks.slice();
  assert.equal(session.history.length, 1);
  session.undo();
  assert.deepEqual(model.blocks, blocks);
  assert.equal(session.undo(), undefined);
  session.redo();
  assert.deepEqual(model.blocks, edited);
});

test("B3 model: hard breaks and opaque content split search segments, preserving model offsets", () => {
  const { node, run, paragraph } = sample();
  const lastRendered = node("opaque", { name: "lastRenderedPageBreak" });
  const drawing = node("opaque", { name: "drawing" });
  const hardBreak = node("break", { breakType: "page" });
  const block = paragraph(run("支"), lastRendered, run("払"), hardBreak, run("期"), drawing, run("限"), run("A"));
  const after = paragraph(run("B"));
  const table = node("opaque", { name: "tbl" });
  const model = { blocks: [block, table, after] };
  const session = createTextSession(model);
  assert.deepEqual(session.findMatches("支払").map(span), [[block.id, 0, 2]]);
  assert.deepEqual(session.findMatches("払期"), []);
  assert.deepEqual(session.findMatches("期限"), []);
  assert.deepEqual(session.findMatches("AB"), []);
  assert.deepEqual(session.findMatches("限A").map(span), [[block.id, 4, 6]]);
  session.replaceMatches("支払", "料金");
  assert.equal(model.blocks[0].children[1], lastRendered);
  assert.equal(model.blocks[0].children[3], hardBreak);
  assert.equal(model.blocks[0].children[5], drawing);
  assert.equal(model.blocks[1], table);
});

test("B3 model: rejects stale and no-op replacements and uses non-overlapping matches", () => {
  const { run, paragraph } = sample();
  const block = paragraph(run("aaaaa"));
  const model = { blocks: [block] };
  const session = createTextSession(model);
  const [first, second] = session.findMatches("aa");
  assert.deepEqual([first, second].map(span), [[block.id, 0, 2], [block.id, 2, 4]]);
  assert.equal(session.replaceMatches("aa", "aa"), undefined);
  assert.equal(session.replaceMatches("", "x"), undefined);
  assert.equal(session.replaceMatches("a", "\nx"), undefined);
  session.replaceMatches("aa", "X", first);
  assert.equal(session.replaceMatches("aa", "X", second), undefined);
  assert.deepEqual(runs(model.blocks[0]), [["Xaaa", {}]]);
  assert.equal(session.history.length, 1);
});

test("B3 model: removing a match keeps surrounding text and replacing a tab inherits its run", () => {
  const { node, run, paragraph } = sample();
  const tab = node("tab");
  const tabRun = node("run", { format: { bold: true }, children: [tab] });
  const block = paragraph(run("前"), tabRun, run("AB 後"));
  const model = { blocks: [block] };
  const session = createTextSession(model);
  assert.equal(session.replaceMatches("\tAB", "X").count, 1);
  assert.deepEqual(runs(model.blocks[0]), [["前", {}], ["X", { bold: true }], [" 後", {}]]);
  assert.equal(session.replaceMatches("X", "").count, 1);
  assert.deepEqual(runs(model.blocks[0]), [["前", {}], ["", { bold: true }], [" 後", {}]]);
});
