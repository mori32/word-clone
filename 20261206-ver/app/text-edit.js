import { ensureHeading, headingLevel, paragraphStyle, runStyle } from "./document-format.js";
import { commentsCovered, removeReviewMarkers, reviewComments, visitReviewNodes } from "./review.js";
import { cellText, editableCell, editTable, emptyTable } from "./table.js";
import { compileSearch, replacementParts } from "./search-pattern.js";
import { auxiliaryBlocks, auxiliaryText } from "./doc-settings.js";

const graphemes = new Intl.Segmenter("ja", { granularity: "grapheme" });
const copyPoint = (point) => ({ ...point });
export const caretAt = (blockId, offset) => {
  const point = { blockId, offset };
  return { anchor: point, focus: point };
};
export const collapsed = (selection) => selection.anchor.blockId === selection.focus.blockId &&
  selection.anchor.offset === selection.focus.offset;

function inlineText(node) {
  if (node.kind === "revision" && node.name === "del") return "";
  if (node.children) return node.children.map(inlineText).join("");
  if (node.kind === "text" || node.kind === "noteReference" || node.kind === "picture") return node.text;
  if (node.kind === "tab") return "\t";
  if (node.kind === "break") return "\n";
  return "";
}

function length(node) {
  if (node.kind === "revision" && node.name === "del") return 0;
  if (node.children) return node.children.reduce((sum, child) => sum + length(child), 0);
  return inlineText(node).length;
}

function* inlineLeaves(children) {
  for (const node of children) {
    if (node.children && node.kind !== "revision") yield* inlineLeaves(node.children);
    else yield node;
  }
}

function readLeaves(children, leaves) {
  let position = 0;
  for (const node of inlineLeaves(children)) {
    if (node.kind !== "opaque" && node.kind !== "review" && (node.kind !== "picture" || node.text)) {
      const text = inlineText(node);
      leaves.set(node, { start: position, end: position + text.length, text });
      position += text.length;
    }
  }
  return position;
}

function rewrite(children, visit) {
  let changed = false;
  const result = [];
  for (const node of children) {
    if (node.children && node.kind !== "revision") {
      const updated = rewrite(node.children, visit);
      result.push(updated === node.children ? node : { ...node, children: updated });
      changed ||= updated !== node.children;
    } else {
      const updated = visit(node);
      result.push(...updated);
      changed ||= updated.length !== 1 || updated[0] !== node;
    }
  }
  return changed ? result : children;
}

function protectedInline(node) {
  return node.kind === "revision" || node.kind === "noteReference" || node.kind === "picture" || (node.kind === "opaque" && node.name !== "lastRenderedPageBreak") ||
    node.children?.some(protectedInline);
}

function* searchSegments(block) {
  let parts = [];
  let position = 0;
  let start = 0;
  for (const node of inlineLeaves(block.children)) {
    const text = inlineText(node);
    if (node.kind === "break" || protectedInline(node)) {
      if (parts.length) yield { start, text: parts.join("") };
      parts = [];
      start = position + text.length;
    } else if (text) {
      parts.push(text);
    }
    position += text.length;
  }
  if (parts.length) yield { start, text: parts.join("") };
}

function* matchesIn(block, index, find) {
  if (block?.table && !block.vertical) {
    for (const [row, line] of block.table.rows.entries()) {
      for (const [column, cell] of line.cells.entries()) {
        if (!editableCell(cell)) continue;
        const text = cellText(cell);
        for (const result of find(text)) yield { ...result, blockId: block.id, index, table: { row, column } };
      }
    }
    return;
  }
  if (!editableParagraph(block)) return;
  for (const { start, text } of searchSegments(block)) {
    for (const result of find(text)) yield { ...result, blockId: block.id, index, start: start + result.start, end: start + result.end };
  }
}

function editableParagraph(block) { return block?.kind === "paragraph" && !block.vertical; }

function formatRuns(children, visit) {
  return children.map((node) => {
    if (node.kind === "run" && length(node)) return visit(node);
    if (node.children && node.kind !== "run") return { ...node, children: formatRuns(node.children, visit) };
    return node;
  });
}

function adjacentRun(children, fromEnd) {
  const ordered = fromEnd ? [...children].reverse() : children;
  for (const item of ordered) {
    if (item.kind === "run") return item;
    if (item.children) {
      const nested = adjacentRun(item.children, fromEnd);
      if (nested) return nested;
    }
  }
}

export function createTextSession(model) {
  const history = [];
  const future = [];
  let positions = new Map();
  let nextInline = -1;
  const largestId = (nodes, initial = 0) => nodes.reduce(
    (max, node) => node.children ? largestId(node.children, Math.max(max, node.id)) : Math.max(max, node.id), initial);
  let nextBlock = largestId(model.blocks) + 1;
  let author = "";
  let tracking = false;
  let nextComment = Math.max(0, ...[...(model.review?.comments.keys() ?? [])].map((id) => Number(id) + 1).filter(Number.isFinite));
  let nextRevision = 1;
  for (const leaf of inlineLeaves(model.blocks)) {
    if (leaf.kind === "revision") nextRevision = Math.max(nextRevision, (Number(leaf.revision.id) || 0) + 1);
  }
  const newText = (text) => ({ id: nextInline--, kind: "text", text });

  function indexBlocks() {
    positions = new Map(model.blocks.map((block, index) => [block.id, index]));
  }
  indexBlocks();

  function splice(index, removed, blocks) {
    // Use slices so a large selection never exhausts the argument stack.
    model.blocks = [...model.blocks.slice(0, index), ...blocks, ...model.blocks.slice(index + removed)];
    indexBlocks();
  }

  function commit(index, removed, afterBlocks, beforeSelection, selection, details = {}, deletedRanges = []) {
    const deletedComments = commentsCovered(model.blocks, deletedRanges, model.review, length);
    if (deletedComments.size) {
      afterBlocks = removeReviewMarkers([
        ...model.blocks.slice(0, index), ...afterBlocks, ...model.blocks.slice(index + removed),
      ], deletedComments);
      index = 0;
      removed = model.blocks.length;
    }
    const beforeBlocks = model.blocks.slice(index, index + removed);
    if (beforeBlocks.length === afterBlocks.length && beforeBlocks.every((block, i) => block === afterBlocks[i])) return;
    if (removed === 1 && afterBlocks.length === 1 && beforeBlocks[0].id === afterBlocks[0].id) {
      model.blocks[index] = afterBlocks[0];
    } else {
      splice(index, removed, afterBlocks);
    }
    history.push({ index, beforeBlocks, afterBlocks, beforeSelection, selection, ...details });
    if (history.length > 100) history.shift();
    future.length = 0;
    return selection;
  }

  function undo() {
    const entry = history.pop();
    if (!entry) return;
    splice(entry.index, entry.afterBlocks.length, entry.beforeBlocks);
    if (entry.settingsBefore) Object.assign(model, entry.settingsBefore);
    future.push(entry);
    return entry.beforeSelection;
  }

  function redo() {
    const entry = future.pop();
    if (!entry) return;
    splice(entry.index, entry.beforeBlocks.length, entry.afterBlocks);
    if (entry.settingsAfter) Object.assign(model, entry.settingsAfter);
    history.push(entry);
    return entry.selection;
  }

  function range(selection) {
    if (!selection) return;
    const a = positions.get(selection.anchor.blockId);
    const b = positions.get(selection.focus.blockId);
    const left = model.blocks[a];
    const right = model.blocks[b];
    if (!editableParagraph(left) || !editableParagraph(right) ||
        !validOffset(selection.anchor, left) || !validOffset(selection.focus, right)) return;
    const forward = a < b || (a === b && selection.anchor.offset <= selection.focus.offset);
    return forward
      ? { first: a, last: b, start: selection.anchor.offset, end: selection.focus.offset }
      : { first: b, last: a, start: selection.focus.offset, end: selection.anchor.offset };
  }

  function validOffset(point, block) {
    return Number.isInteger(point.offset) && point.offset >= 0 && point.offset <= length(block);
  }

  function bounds(selection, blockId) {
    const extent = range(selection);
    const index = positions.get(blockId);
    if (!extent || index === undefined || index < extent.first || index > extent.last) return;
    return [index === extent.first ? extent.start : 0, index === extent.last ? extent.end : Infinity];
  }

  function replaceInline({ blockId, start, end, text }, allowBreaks = false) {
    const index = positions.get(blockId);
    const before = model.blocks[index];
    if (!editableParagraph(before) || !Number.isInteger(start) ||
        !Number.isInteger(end) || start < 0 || end < start || /[\r\n]/u.test(text)) return false;
    const leaves = new Map();
    if (end > readLeaves(before.children, leaves)) return false;

    let selected = "";
    let right;
    let left;
    for (const [node, leaf] of leaves) {
      if (!right && leaf.start <= start && start < leaf.end) right = node;
      if (leaf.end === start) left = node;
      if (start < leaf.end && leaf.start < end) {
        if ((!allowBreaks && node.kind === "break") || ["noteReference", "picture", "revision"].includes(node.kind)) return false;
        selected += leaf.text.slice(Math.max(0, start - leaf.start), Math.min(leaf.text.length, end - leaf.start));
      }
    }
    if (selected === text) return false;
    const beforeSelection = { anchor: { blockId, offset: start }, focus: { blockId, offset: end } };
    if (tracking && author) {
      const split = splitSelection({ first: index, last: index, start, end }, true);
      if (!split) return false;
      const { head, tail } = split;
      const originalPieces = splitChildren(splitChildren(before.children, start)[1], end - start)[0];
      const annotations = new Set();
      visitReviewNodes(originalPieces, (node) => annotations.add(node.commentId));
      const discarded = removeReviewMarkers(originalPieces, annotations);
      const template = adjacentRun(discarded, false) ?? adjacentRun(head, true) ?? adjacentRun(tail, false);
      const children = [...head];
      if (selected) children.push(createRevision("del", discarded));
      if (text) children.push(createRevision("ins", [{ id: nextInline--, kind: "run", format: template?.format ?? {}, children: [newText(text)] }]));
      children.push(...tail);
      const after = { ...before, children };
      return Boolean(commit(index, 1, [after], beforeSelection, caretAt(blockId, start + text.length),
        { blockId, start, end, text, before, after }, [beforeSelection]));
    }
    const anchor = right ?? left;
    if (anchor?.kind === "revision" && start === end) {
      const [head, tail] = splitChildren(before.children, start);
      const run = { id: nextInline--, kind: "run", format: {}, children: [newText(text)] };
      const after = { ...before, children: [...head, run, ...tail] };
      return Boolean(commit(index, 1, [after], beforeSelection, caretAt(blockId, start + text.length),
        { blockId, start, end, text, before, after }));
    }

    const children = anchor ? rewrite(before.children, (node) => {
      const leaf = leaves.get(node);
      if (!leaf) return [node];
      const insert = node === anchor ? text : "";
      const overlap = start < leaf.end && leaf.start < end;
      if (node.kind === "text") {
        if (!insert && !overlap) return [node];
        const head = Math.max(0, Math.min(start - leaf.start, node.text.length));
        const tail = Math.max(0, Math.min(end - leaf.start, node.text.length));
        return [{ ...node, text: node.text.slice(0, head) + insert + node.text.slice(tail) }];
      }
      const replacement = overlap ? [] : [node];
      if (!insert) return replacement;
      const entry = newText(insert);
      return start === leaf.end ? [...replacement, entry] : [entry, ...replacement];
    }) : [...before.children, { id: nextInline--, kind: "run", format: {}, children: [newText(text)] }];

    const after = { ...before, children };
    commit(index, 1, [after], beforeSelection, caretAt(blockId, start + text.length),
      { blockId, start, end, text, before, after }, [beforeSelection]);
    return true;
  }

  function createRevision(name, children) {
    return { id: nextInline--, kind: "revision", name, children,
      revision: { id: String(nextRevision++), author, date: new Date().toISOString() } };
  }

  function commentEntry(text, parent) {
    const id = String(nextComment++);
    return { id, text, parent, author, date: new Date().toISOString(),
      paragraphIds: [(0x43000000 + Number(id)).toString(16).toUpperCase().slice(-8)] };
  }

  function reviewCommand(command, selection, value) {
    if (command === "author") { author = value; return; }
    if (command === "track") { tracking = Boolean(value && author); return; }
    if (!author) return;
    if (command === "add") {
      const span = range(selection);
      if (!span || collapsed(selection) || !value.trim()) return;
      const blocks = model.blocks.slice(span.first, span.last + 1);
      if (blocks.some((block) => !editableParagraph(block))) return;
      const comment = commentEntry(value);
      const marker = (name) => ({ id: nextInline--, kind: "review", name, commentId: comment.id });
      const start = { ...marker("commentRangeStart"), addedComment: comment };
      const end = marker("commentRangeEnd");
      const reference = { id: nextInline--, kind: "run", format: {}, children: [marker("commentReference")] };
      const first = blocks[0];
      const last = blocks.at(-1);
      if (first === last) {
        const [head, remaining] = splitChildren(first.children, span.start);
        const [inside, tail] = splitChildren(remaining, span.end - span.start);
        if (inside.some(protectedInline)) return;
        blocks[0] = { ...first, children: [...head, start, ...inside, end, reference, ...tail] };
      } else {
        const [head, rest] = splitChildren(first.children, span.start);
        const [beforeEnd, tail] = splitChildren(last.children, span.end);
        blocks[0] = { ...first, children: [...head, start, ...rest] };
        blocks[blocks.length - 1] = { ...last, children: [...beforeEnd, end, reference, ...tail] };
      }
      model.review.authored = true;
      return commit(span.first, blocks.length, blocks, selection, selection);
    }
    if (command === "reply") {
      if (!value.text.trim()) return;
      const parent = value.id;
      const reply = commentEntry(value.text, parent);
      const marker = (name) => ({ id: nextInline--, kind: "review", name, commentId: reply.id });
      let hasParent = false;
      function addAnchors(nodes) {
        let changed = false;
        const result = [];
        for (const node of nodes) {
          if (node.kind === "review" && node.commentId === parent && node.name === "commentRangeStart") {
            hasParent = changed = true;
            result.push({ ...node, addedReplies: [...(node.addedReplies ?? []), reply] }, marker("commentRangeStart"));
          } else if (node.kind === "review" && node.commentId === parent && node.name === "commentRangeEnd") {
            changed = true;
            result.push(node, marker("commentRangeEnd"));
          } else if (node.kind === "run" && node.children.some((child) => child.kind === "review" &&
            child.commentId === parent && child.name === "commentReference")) {
            changed = true;
            result.push(node, { id: nextInline--, kind: "run", format: node.format, children: [marker("commentReference")] });
          } else {
            const children = node.children && addAnchors(node.children);
            changed ||= Boolean(children && children !== node.children);
            result.push(children && children !== node.children ? { ...node, children } : node);
          }
        }
        return changed ? result : nodes;
      }
      const blocks = model.blocks.map((block) => {
        const children = block.children && addAnchors(block.children);
        return children && children !== block.children ? { ...block, children } : block;
      });
      if (!hasParent) return;
      const caret = selection ?? caretAt(blocks[0].id, 0);
      return commit(0, model.blocks.length, blocks, caret, caret);
    }
    for (const [index, block] of model.blocks.entries()) {
      if (!editableParagraph(block)) continue;
      const leaves = [...inlineLeaves(block.children)];
      const target = leaves.find((node) => node.kind === "revision" && node.id === value.id);
      if (!target) continue;
      let replacement;
      if (command === "accept" || command === "reject") {
        replacement = (command === "accept") === (target.name === "ins") ? target.children : [];
      } else return;
      const children = rewrite(block.children, (node) => node === target ? replacement : [node]);
      const caret = caretAt(block.id, Math.min(selection?.focus.offset ?? 0, children.reduce((size, child) => size + length(child), 0)));
      return commit(index, 1, [{ ...block, children }], selection ?? caret, caret);
    }
  }

  function reviewState() {
    const comments = model.review ? reviewComments(model) : [];
    const revisions = model.blocks.flatMap((block) => [...inlineLeaves(block.children ?? [])].filter((node) => node.kind === "revision")
      .map((node) => ({ id: node.id, type: node.name, author: node.revision.author, text: node.children.map(inlineText).join("") })));
    return { author, tracking, comments, revisions };
  }

  function matchesFor(find) {
    const matches = [];
    for (const [index, block] of model.blocks.entries()) {
      for (const match of matchesIn(block, index, find)) matches.push(match);
    }
    return matches;
  }

  function findMatches(query, options) {
    const find = compileSearch(query, options);
    return find ? matchesFor(find) : [];
  }

  function replaceMatches(query, value, match, selection, options) {
    if (/[\r\n]/u.test(value)) return;
    const find = compileSearch(query, options);
    if (!find) return;
    const index = match && positions.get(match.blockId);
    const selected = match ? [...matchesIn(model.blocks[index], index, find)].filter(({ start, end, table }) =>
      start === match.start && end === match.end && table?.row === match.table?.row && table?.column === match.table?.column) : matchesFor(find);
    const matches = selected.map((found) => {
      const parts = replacementParts(value, found);
      return { ...found, parts, replacement: parts.map((part) => part.text).join("") };
    })
      .filter(({ original, replacement }) => original !== replacement);
    if (!matches.length) return;

    const first = matches[0];
    const blocks = model.blocks.slice(first.index, matches.at(-1).index + 1);
    let next = 0;
    for (const [relative, block] of blocks.entries()) {
      if (matches[next]?.index !== first.index + relative) continue;
      if (block.table) {
        let edited = block;
        while (matches[next]?.blockId === block.id) {
          const target = matches[next].table;
          const old = cellText(block.table.rows[target.row].cells[target.column]);
          const pieces = [];
          let offset = 0;
          while (matches[next]?.blockId === block.id && matches[next].table.row === target.row &&
              matches[next].table.column === target.column) {
            const { start, end, replacement } = matches[next++];
            pieces.push(old.slice(offset, start), replacement);
            offset = end;
          }
          pieces.push(old.slice(offset));
          edited = editTable(edited, "cell", target, pieces.join(""));
        }
        blocks[relative] = edited;
        continue;
      }
      const startAt = next;
      let endAt = next;
      while (matches[endAt]?.blockId === block.id) endAt += 1;
      if (matches.slice(startAt, endAt).some((match) => match.parts.some((part) => part.bounds))) {
        let children = block.children;
        for (let at = endAt - 1; at >= startAt; at -= 1) children = replaceWithCaptures(children, matches[at]);
        blocks[relative] = { ...block, children };
        next = endAt;
        continue;
      }
      const leaves = new Map();
      readLeaves(block.children, leaves);
      const children = rewrite(block.children, (node) => {
        const leaf = leaves.get(node);
        if (!leaf || leaf.start === leaf.end) return [node];
        const current = matches[next];
        if (current?.blockId !== block.id || current.start >= leaf.end) return [node];
        let from = leaf.start;
        const pieces = [];
        // Insert at the first leaf only, so the whole value inherits that leaf's run.
        while (matches[next]?.blockId === block.id && matches[next].start < leaf.end) {
          const { start, end, replacement } = matches[next];
          if (start >= leaf.start) pieces.push(leaf.text.slice(from - leaf.start, start - leaf.start), replacement);
          from = end;
          if (end > leaf.end) break;
          next += 1;
        }
        pieces.push(leaf.text.slice(from - leaf.start));
        const text = pieces.join("");
        if (node.kind === "text") return text === leaf.text ? [node] : [{ ...node, text }];
        return text ? [newText(text)] : [];
      });
      blocks[relative] = { ...block, children };
    }

    const after = { ...first, start: first.start + first.replacement.length };
    const nextSelection = first.table && selection ? selection : caretAt(first.blockId, after.start);
    const deleted = matches.filter(({ table }) => !table).map(({ blockId, start, end }) =>
      ({ anchor: { blockId, offset: start }, focus: { blockId, offset: end } }));
    commit(first.index, blocks.length, blocks, selection ?? caretAt(first.blockId, first.start), nextSelection, {}, deleted);
    return { selection: nextSelection, count: matches.length, after: match ? after : undefined };
  }

  function replaceWithCaptures(children, { start, end, parts }) {
    const [head, rest] = splitChildren(children, start);
    const [selected, tail] = splitChildren(rest, end - start);
    const { startMarkers, endMarkers } = markersAtCut(selected);
    const template = adjacentRun(selected, false);
    const clone = (node) => ({ ...node, id: nextInline--, ...(node.children ? { children: node.children.map(clone) } : {}) });
    const inserted = [];
    for (const part of parts) {
      if (!part.bounds) {
        if (part.text) inserted.push({ ...template, id: nextInline--, kind: "run", format: template?.format ?? {}, children: [newText(part.text)] });
      } else {
        const [from, to] = part.bounds;
        const [slice] = splitChildren(splitChildren(rest, from)[1], to - from);
        const annotations = new Set();
        visitReviewNodes(slice, (node) => annotations.add(node.commentId));
        for (const node of removeReviewMarkers(slice, annotations)) inserted.push(clone(node));
      }
    }
    return [...head, ...endMarkers, ...inserted, ...startMarkers, ...tail];
  }

  function splitChildren(children, offset) {
    const head = [];
    const tail = [];
    for (const node of children) {
      const size = length(node);
      if (offset <= 0) {
        tail.push(node);
      } else if (offset >= size) {
        head.push(node);
      } else if (node.children) {
        const [left, right] = splitChildren(node.children, offset);
        head.push({ ...node, children: left });
        tail.push({ ...node, id: nextInline--, children: right });
      } else {
        head.push({ ...node, text: node.text.slice(0, offset) });
        tail.push({ ...node, id: nextInline--, text: node.text.slice(offset) });
      }
      offset -= size;
    }
    return [head, tail];
  }

  function replaceSelection(selection, value) {
    const span = range(selection);
    if (!span) return;
    const { first, last, start, end } = span;
    const a = model.blocks[first];
    const text = value.replace(/\r\n?/gu, "\n");
    if (first === last && !text.includes("\n")) {
      return replaceInline({ blockId: a.id, start, end, text }, true) ? caretAt(a.id, start + text.length) : undefined;
    }
    const parts = splitSelection(span);
    if (!parts) return;
    const { head, tail, between } = parts;
    const template = adjacentRun(head, true) ?? adjacentRun(tail, false);
    const newRun = (content) => content ? [{
      ...template, id: nextInline--, kind: "run", format: template?.format ?? {}, children: [newText(content)],
    }] : [];
    const pieces = text.split("\n");
    const changed = pieces.map((piece, index) => {
      const children = [
        ...(index === 0 ? head : []), ...newRun(piece), ...(index === pieces.length - 1 ? tail : []),
      ];
      if (index === 0) return { ...a, children };
      return {
        ...a, id: nextBlock++, children,
        format: { ...a.format, pageBreakBefore: a.format.pageBreakBefore ? false : undefined },
      };
    });
    const lastPiece = pieces.at(-1);
    const newSelection = caretAt(changed.at(-1).id, pieces.length === 1 ? start + lastPiece.length : lastPiece.length);
    return commit(first, between.length, changed, selection, newSelection, {}, [selection]);
  }

  function splitSelection({ first, last, start, end }, inline = false) {
    const between = model.blocks.slice(first, last + 1);
    if (between.some((block) => !editableParagraph(block) || (block.sectionBreak && !inline))) return;
    const [head, afterStart] = splitChildren(between[0].children, start);
    const [discarded, tail] = first === last ? splitChildren(afterStart, end - start) : splitChildren(between.at(-1).children, end);
    const affected = first === last ? discarded : [...afterStart, ...between.slice(1, -1), ...discarded];
    if (affected.some(protectedInline)) return;
    const { endMarkers, startMarkers } = markersAtCut(affected);
    return { head: [...head, ...endMarkers], tail: [...startMarkers, ...tail], between };
  }

  function markersAtCut(affected) {
    const endMarkers = [];
    const startMarkers = [];
    visitReviewNodes(affected, (node, _, run) => {
      if (node.name === "commentRangeStart") startMarkers.push(node);
      else if (node.name === "commentReference" && run) endMarkers.push({ ...run, id: nextInline--, children: [node] });
      else endMarkers.push(node);
    });
    return { endMarkers, startMarkers };
  }

  function pasteSelection(selection, paragraphs) {
    const span = range(selection);
    if (!span || !paragraphs.length) return;
    const parts = splitSelection(span, span.first === span.last && paragraphs.length === 1);
    if (!parts) return;
    const { head, tail, between } = parts;
    const source = between[0];
    let caret;
    const inserted = paragraphs.map(({ runs, heading, bullet }, index) => {
      const first = index === 0;
      const last = index === paragraphs.length - 1;
      const retainStart = first && span.start > 0;
      const retainEnd = last && tail.some((item) => length(item));
      const base = retainStart ? source.format : retainEnd ? between.at(-1).format : {};
      const structure = retainStart || retainEnd ? {} : {
        style: heading ? ensureHeading(model, heading) : undefined,
        numberingId: bullet ? model.bulletId : undefined,
        numberingLevel: bullet ? "0" : undefined,
      };
      const format = { ...base, ...structure, pageBreakBefore: first ? source.format.pageBreakBefore : undefined };
      const runsToInsert = runs.filter(({ text }) => text).map(({ text, bold, italic }) => ({
        id: nextInline--, kind: "run", format: { bold, italic },
        children: text.split(/(\n)/u).filter(Boolean).map((piece) => piece === "\n" ?
          { id: nextInline--, kind: "break", breakType: "textWrapping" } : newText(piece)),
      }));
      const children = first ? [...head, ...runsToInsert] : runsToInsert;
      const id = first ? source.id : nextBlock++;
      if (last) caret = caretAt(id, children.reduce((size, item) => size + length(item), 0));
      return {
        ...(first ? source : { section: source.section }), kind: "paragraph", id, format,
        children: last ? [...children, ...tail] : children,
      };
    });
    return commit(span.first, between.length, inserted, selection, caret, {}, [selection]);
  }

  function selectedParagraphs(selection, excludeEmptyEnd = false) {
    const span = range(selection);
    if (!span) return [];
    const end = excludeEmptyEnd && span.first < span.last && span.end === 0 ? span.last : span.last + 1;
    return model.blocks.slice(span.first, end).filter(editableParagraph);
  }

  function characterFormat(selection, name) {
    const span = range(selection);
    if (!span || collapsed(selection) || !["bold", "italic"].includes(name)) return;
    const states = [];
    const original = model.blocks.slice(span.first, span.last + 1);
    const selected = original.map((block) => {
      if (!editableParagraph(block)) return;
      const [from, to] = bounds(selection, block.id);
      if (from >= to || from >= length(block)) return;
      const [head, rest] = splitChildren(block.children, from);
      const [inside, tail] = to === Infinity ? [rest, []] : splitChildren(rest, to - from);
      const { run: base } = paragraphStyle(model, block);
      formatRuns(inside, (run) => { states.push(Boolean(runStyle(model, run.format, base)[name])); return run; });
      return { head, inside, tail };
    });
    if (!states.length) return;
    const value = !states.every(Boolean);
    const updated = original.map((block, i) => {
      const piece = selected[i];
      if (!piece) return block;
      return { ...block, children: [
        ...piece.head, ...formatRuns(piece.inside, (run) => ({ ...run, format: { ...run.format, [name]: value } })), ...piece.tail,
      ] };
    });
    return commit(span.first, original.length, updated, selection, selection);
  }

  function paragraphFormat(selection, command, value) {
    const span = range(selection);
    if (!span) return;
    const eligible = new Set(selectedParagraphs(selection, true));
    if (!eligible.size) return;
    const parts = model.blocks.slice(span.first, span.last + 1);
    const bullet = command === "bullet" && ![...eligible].every((block) => {
      const { properties } = paragraphStyle(model, block);
      return model.numbering.get(properties.numberingId)?.get(properties.numberingLevel ?? "0") === "bullet";
    });
    if (command === "style" && value && model.styles.definitions.get(value)?.type !== "paragraph") return;
    const updated = parts.map((block) => {
      if (!eligible.has(block)) return block;
      const old = block.format;
      const detail = command === "layout" ? value : command === "style" ? { style: value || undefined } :
        command === "bullet" ? { numberingId: bullet ? model.bulletId : "0", numberingLevel: bullet ? "0" : undefined } : {};
      return Object.keys(detail).some((key) => detail[key] !== old[key])
        ? { ...block, format: { ...old, ...detail } } : block;
    });
    return commit(span.first, parts.length, updated, selection, selection);
  }

  function copySelection(selection) {
    const span = range(selection);
    if (!span || collapsed(selection)) return "";
    return selectedParagraphs(selection).map((block) => {
      const [from, to] = bounds(selection, block.id);
      return inlineText(block).slice(from, to);
    }).join("\n");
  }

  function formattedSelection(selection) {
    const span = range(selection);
    if (!span || collapsed(selection)) return [];
    const paragraphs = [];
    for (let index = span.first; index <= span.last; index += 1) {
      const block = model.blocks[index];
      if (!editableParagraph(block)) continue;
      const from = index === span.first ? span.start : 0;
      const to = index === span.last ? span.end : Infinity;
      const { properties, run: base } = paragraphStyle(model, block);
      const id = properties.style ?? model.styles.defaultParagraph;
      const bullet = model.numbering.get(properties.numberingId)?.get(properties.numberingLevel ?? "0") === "bullet";
      const runs = [];
      let position = 0;
      function visit(nodes, format) {
        for (const node of nodes) {
          if (position >= to) break;
          if (node.kind === "revision" && node.name === "del") continue;
          if (node.children) {
            visit(node.children, node.kind === "run" ? runStyle(model, node.format, base) : format);
          } else {
            const text = inlineText(node);
            const selected = text.slice(Math.max(0, from - position), Math.min(text.length, to - position));
            if (selected) runs.push({ text: selected, bold: Boolean(format.bold), italic: Boolean(format.italic) });
            position += text.length;
          }
        }
      }
      visit(block.children, base);
      if (runs.length || index < span.last) paragraphs.push({ heading: headingLevel(id, model.styles.definitions.get(id)), bullet, runs });
    }
    return paragraphs;
  }

  function edge(end = false) {
    const paragraphs = end ? model.blocks.findLast(editableParagraph) : model.blocks.find(editableParagraph);
    if (paragraphs) return { blockId: paragraphs.id, offset: end ? length(paragraphs) : 0 };
  }

  function move(point, direction) {
    if (!point) return;
    const index = positions.get(point.blockId);
    const block = model.blocks[index];
    if (!editableParagraph(block)) return;
    const content = inlineText(block);
    const segment = graphemes.segment(content).containing(point.offset - (direction < 0 ? 1 : 0));
    if (segment) return { blockId: block.id, offset: segment.index + (direction > 0 ? segment.segment.length : 0) };
    for (let j = index + direction; j >= 0 && j < model.blocks.length; j += direction) {
      const next = model.blocks[j];
      if (editableParagraph(next)) return { blockId: next.id, offset: direction < 0 ? length(next) : 0 };
    }
    return copyPoint(point);
  }

  function lineAt(point) {
    const block = model.blocks[positions.get(point.blockId)];
    if (!editableParagraph(block)) return;
    const text = inlineText(block);
    const start = point.offset > 0 ? text.lastIndexOf("\n", point.offset - 1) + 1 : 0;
    const end = text.indexOf("\n", point.offset);
    return { start, text: text.slice(start, end < 0 ? undefined : end) };
  }

  function tableCommand(command, target, selection, value) {
    const index = positions.get(target.blockId);
    const block = model.blocks[index];
    if (!block || block.vertical) return;
    const caret = selection ?? caretAt(block.id, 0);
    if (command === "insert") {
      if (!editableParagraph(block)) return;
      const table = { id: nextBlock++, kind: "opaque", name: "tbl", section: block.section,
        table: emptyTable(value.rows, value.columns) };
      return commit(index, 0, [table], caret, caret);
    }
    const updated = editTable(block, command, target, value);
    if (updated) return commit(index, 1, [updated], caret, caret);
  }

  function settingsState(selection) {
    const block = model.blocks[positions.get(selection?.focus.blockId)];
    const section = block?.section ?? 0;
    return {
      section, sections: model.sections.map((item) => ({ ...item,
        headerText: auxiliaryText(item.header.get("default")), footerText: auxiliaryText(item.footer.get("default")) })),
      style: block?.format.style ?? model.styles.defaultParagraph ?? "",
      styles: [...model.styles.definitions].filter(([, style]) => style.type === "paragraph").map(([id, style]) =>
        ({ id, name: style.name, points: Number(style.run.sizeHalfPoints ?? 24) / 2 })),
      paragraph: block?.kind === "paragraph" ? paragraphStyle(model, block).properties : {},
      footnotes: [...model.footnotes].filter(([, note]) => note.label).map(([id, note]) =>
        ({ id, label: note.label, text: auxiliaryText(note.blocks) })),
    };
  }

  function settingsCommand(command, value, selection) {
    if (command === "paragraph") return paragraphFormat(selection, "layout", value);
    if (!model.blocks.length) return;
    const before = { styles: model.styles, sections: model.sections, footnotes: model.footnotes, settingsEdits: model.settingsEdits };
    const edits = {
      styles: new Set(before.settingsEdits?.styles), sections: new Set(before.settingsEdits?.sections),
      margins: new Map(before.settingsEdits?.margins), footnotes: new Set(before.settingsEdits?.footnotes),
    };
    const after = { ...before, settingsEdits: edits };
    let blocks = model.blocks.map((block) => ({ ...block }));
    let nextSelection = selection ?? caretAt(model.blocks[0].id, 0);
    if (command === "style") {
      const style = model.styles.definitions.get(value.id);
      if (!style || style.type !== "paragraph") return;
      const definitions = new Map(model.styles.definitions);
      definitions.set(value.id, { ...style, run: { ...style.run, sizeHalfPoints: String(Math.round(value.points * 2)) } });
      after.styles = { ...before.styles, definitions };
      edits.styles.add(value.id);
    } else if (command === "section" || command === "header" || command === "footer") {
      const current = model.sections[value.index];
      if (!current) return;
      const sections = before.sections.slice();
      if (command === "section") {
        const settings = Object.fromEntries(["width", "height", "top", "right", "bottom", "left"].map((key) => [key, String(Math.round(value[key] * 20))]));
        sections[value.index] = { ...current, ...settings, orientation: value.width > value.height ? "landscape" : "portrait" };
        edits.sections.add(value.index);
      } else {
        const variant = new Map(current[command]);
        variant.set("default", auxiliaryBlocks(value.text));
        sections[value.index] = { ...current, [command]: variant };
        edits.margins.set(`${value.index}:${command}`, value.text);
      }
      after.sections = sections;
    } else if (command === "note-edit" || command === "note-add") {
      const notes = new Map(before.footnotes);
      let id = value.id;
      if (command === "note-add") {
        const point = selection?.focus;
        const index = positions.get(point?.blockId);
        const block = model.blocks[index];
        if (!editableParagraph(block)) return;
        id = String(Math.max(0, ...[...notes.keys()].map(Number).filter(Number.isFinite)) + 1);
        const [head, tail] = splitChildren(block.children, point.offset);
        const note = { id: nextInline--, kind: "noteReference", noteId: id, text: "1" };
        const run = { id: nextInline--, kind: "run", format: {}, children: [note] };
        blocks[index] = { ...block, children: [...head, run, ...tail] };
        nextSelection = caretAt(block.id, point.offset + 1);
      } else if (!notes.has(id)) return;
      notes.set(id, { ...notes.get(id), blocks: auxiliaryBlocks(value.text) });
      if (command === "note-add") {
        const used = new Map();
        function relabel(node) {
          if (node.kind !== "noteReference" || !notes.has(node.noteId)) return [node];
          if (!used.has(node.noteId)) used.set(node.noteId, String(used.size + 1));
          const label = used.get(node.noteId);
          notes.set(node.noteId, { ...notes.get(node.noteId), label });
          return [{ ...node, text: label }];
        }
        blocks = blocks.map((block) => block.children ? { ...block, children: rewrite(block.children, relabel) } : block);
      }
      after.footnotes = notes;
      edits.footnotes.add(id);
    } else return;
    Object.assign(model, after);
    return commit(0, model.blocks.length, blocks, selection ?? nextSelection, nextSelection,
      { settingsBefore: before, settingsAfter: after });
  }

  function tableState(target) {
    const block = model.blocks[positions.get(target?.blockId)];
    const tables = block?.table;
    const row = tables?.rows[target.row];
    const cell = row?.cells[target.column];
    if (!cell || block.vertical) return;
    return {
      text: cellText(cell), editable: editableCell(cell), repeat: Boolean(tables.rows[0]?.repeat),
      keepTogether: Boolean(row.keepTogether), rows: tables.rows.length, columns: row.cells.length,
    };
  }

  function targetPicture(target) {
    if (!target) return;
    const block = model.blocks[positions.get(target.blockId)];
    if (!editableParagraph(block)) return;
    const node = [...inlineLeaves(block.children)].find((leaf) => leaf.kind === "picture" && leaf.id === target.id);
    return node && { block, node };
  }

  function pictureCommand(command, target, selection, value) {
    if (command === "insert") {
      const span = range(selection);
      if (!span || span.first !== span.last) return;
      const split = splitSelection(span, true);
      if (!split) return;
      const block = split.between[0];
      const node = { id: nextInline--, kind: "picture", picture: value, text: "\ufffc" };
      const run = { id: nextInline--, kind: "run", format: {}, children: [node] };
      const changed = { ...block, children: [...split.head, run, ...split.tail] };
      const next = commit(span.first, 1, [changed], selection, caretAt(block.id, span.start + 1), {}, [selection]);
      return { selection: next, target: { blockId: block.id, id: node.id }, remap: true };
    }
    const match = targetPicture(target);
    if (!match) return;
    const { block, node } = match;
    const picture = { ...node.picture, ...value };
    const children = rewrite(block.children, (leaf) => {
      if (leaf !== node) return [leaf];
      return command === "remove" ? [] : [{ ...node, picture, text: picture.inline ? "\ufffc" : "" }];
    });
    const caret = selection && range(selection) ? selection : caretAt(block.id, 0);
    return { selection: commit(positions.get(block.id), 1, [{ ...block, children }], caret, caret),
      target: command === "remove" ? undefined : target, remap: command === "remove" ? node.picture.inline : node.picture.inline !== picture.inline };
  }

  return { replace: replaceInline, replaceSelection, pasteSelection, findMatches, replaceMatches,
    characterFormat, paragraphFormat, copySelection, formattedSelection,
    range, bounds, edge, move, lineAt, tableCommand, tableState, pictureCommand, reviewCommand, reviewState,
    settingsCommand, settingsState,
    pictureState: (target) => targetPicture(target)?.node.picture, undo, redo, history, future };
}
