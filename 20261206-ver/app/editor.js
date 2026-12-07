import { readClipboardHtml, writeClipboardHtml } from "./clipboard.js";
import { paintRow, ROW } from "./measure.js";
import { caretAt, collapsed, createTextSession } from "./text-edit.js";

const graphemes = new Intl.Segmenter("ja", { granularity: "grapheme" });

function textPoint(row, offset) {
  const walker = document.createTreeWalker(row, NodeFilter.SHOW_TEXT);
  let node;
  while ((node = walker.nextNode())) {
    if (offset <= node.length) return [node, offset];
    offset -= node.length;
  }
  return [row, row.childNodes.length];
}

function caretX(row, offset, range) {
  const [node, local] = textPoint(row, offset);
  if (node.parentElement?.classList.contains("doc-picture-marker")) {
    const picture = node.parentElement.parentElement.getBoundingClientRect();
    return local ? picture.right : picture.left;
  }
  range.setStart(node, local);
  range.collapse(true);
  const caret = range.getClientRects()[0];
  if (caret) return caret.left;
  const { left, right } = row.getBoundingClientRect();
  const start = left + (parseFloat(row.style.paddingLeft) || 0);
  if (row.style.textAlign === "center") return (start + right) / 2;
  return row.style.textAlign === "right" ? right : start;
}

function nearestCaretOffset(row, x) {
  const text = row.textContent;
  const range = document.createRange();
  let closest = text.length;
  let distance = Math.abs(caretX(row, closest, range) - x);
  for (const { index } of graphemes.segment(text)) {
    const next = Math.abs(caretX(row, index, range) - x);
    if (next < distance) {
      closest = index;
      distance = next;
    }
  }
  return closest;
}

function selectText(row, start, end = start) {
  const [anchor, anchorOffset] = textPoint(row, start);
  const [focus, focusOffset] = textPoint(row, end);
  row.focus({ preventScroll: true });
  getSelection().setBaseAndExtent(anchor, anchorOffset, focus, focusOffset);
}

function spliceSpans(spans, start, end, text) {
  const before = [];
  const after = [];
  let position = 0;
  let format;
  for (const span of spans) {
    const next = position + span.text.length;
    if (position <= start && start < next) format = span.format;
    if (position < start) before.push({ ...span, text: span.text.slice(0, start - position) });
    if (end < next) after.push({ ...span, text: span.text.slice(Math.max(0, end - position)) });
    position = next;
  }
  if (text) before.push({ text, format: format ?? spans.at(-1)?.format ?? {} });
  return [...before, ...after];
}

export function createBodyEditor(container, { onEdit, onIdle, onReveal, onAdjacentPage, onControls }) {
  const rows = new WeakMap();
  let display = new WeakMap();
  let session;
  let model;
  let enabled = false;
  let locked = false;
  let remapping = false;
  let transient;
  let composition;
  let selection;
  let preferredCaretX;
  let modelSelection = false;
  let drag;
  let searchMatch;
  let tableTarget;
  let pictureTarget;
  let pictureDrag;

  function writable(row = document.activeElement) {
    return enabled && !locked && (!remapping || row === transient);
  }

  function refreshEditableRows() {
    for (const row of container.querySelectorAll(".doc-row")) {
      if (rows.has(row)) row.contentEditable = writable(row) ? "plaintext-only" : "false";
    }
  }

  function notify() {
    const range = session?.range(selection);
    const block = range ? model.blocks[range.first] : undefined;
    onControls({
      enabled: enabled && !locked && !composition,
      hasSelection: Boolean(range),
      hasText: Boolean(range && !collapsed(selection)),
      style: block?.format?.style ?? "",
      canUndo: Boolean(session?.history.length),
      canRedo: Boolean(session?.future.length),
      table: session?.tableState(tableTarget),
      picture: session?.pictureState(pictureTarget),
    });
  }

  function tableCell(element) {
    const cell = element?.closest?.(".doc-table-cell");
    if (cell && container.contains(cell)) return {
      blockId: Number(cell.dataset.tableBlock), row: Number(cell.dataset.tableRow), column: Number(cell.dataset.tableColumn),
    };
  }

  container.addEventListener("focusin", (event) => {
    const target = tableCell(event.target);
    if (target || rows.has(event.target)) {
      tableTarget = target;
      if (target && pictureTarget) {
        pictureTarget = undefined;
        refreshHighlight();
      }
      notify();
    }
  });

  function rowState(item, blockItems) {
    let state = display.get(item);
    if (!state) {
      state = { item, blockItems, blockId: item.blockId, start: item.start, spans: item.spans };
      display.set(item, state);
    }
    return state;
  }

  function pointAt(node, offset) {
    const row = (node?.nodeType === Node.ELEMENT_NODE ? node : node?.parentElement)?.closest(".doc-row");
    const state = rows.get(row);
    if (!row?.isConnected || !state) return;
    const prefix = document.createRange();
    prefix.selectNodeContents(row);
    prefix.setEnd(node, offset);
    return { row, state, point: { blockId: state.blockId, offset: state.start + prefix.toString().length } };
  }

  function nativeRange() {
    const current = getSelection();
    const a = current.rangeCount && pointAt(current.anchorNode, current.anchorOffset);
    const b = current.rangeCount && pointAt(current.focusNode, current.focusOffset);
    return a && b ? { anchor: a.point, focus: b.point } : undefined;
  }

  function captureSelection() {
    return (modelSelection || (remapping && document.activeElement !== transient) ? selection : nativeRange()) ?? selection;
  }

  function highlight(name, boundsForRow) {
    const ranges = new Highlight();
    if (boundsForRow && !composition && !remapping) {
      for (const row of container.querySelectorAll(".doc-row")) {
        const state = rows.get(row);
        const bounds = state && boundsForRow(state.blockId);
        if (!bounds) continue;
        const start = Math.max(0, bounds[0] - state.start);
        const end = Math.min(row.textContent.length, bounds[1] - state.start);
        if (start >= end) continue;
        const range = document.createRange();
        range.setStart(...textPoint(row, start));
        range.setEnd(...textPoint(row, end));
        ranges.add(range);
      }
    }
    if (ranges.size) CSS.highlights.set(name, ranges);
    else CSS.highlights.delete(name);
  }

  function renderedCells(match) {
    return container.querySelectorAll(`[data-table-block="${match.blockId}"][data-table-row="${match.table.row}"][data-table-column="${match.table.column}"]`);
  }

  function tableSearchRanges(match) {
    const found = [];
    for (const cell of renderedCells(match)) {
      const lines = cell.querySelectorAll("[data-cell-offset]");
      for (const line of lines.length ? lines : [cell]) {
        const offset = Number(line.dataset.cellOffset) || 0;
        const start = Math.max(0, match.start - offset);
        const end = Math.min(line.textContent.length, match.end - offset);
        if (start >= end) continue;
        const range = document.createRange();
        range.setStart(...textPoint(line, start));
        range.setEnd(...textPoint(line, end));
        found.push({ line, range });
      }
    }
    return found;
  }

  function refreshHighlight() {
    for (const picture of container.querySelectorAll("[data-picture-id]")) {
      const row = picture.closest(".doc-row");
      picture.classList.toggle("selected-picture", Number(picture.dataset.pictureId) === pictureTarget?.id &&
        Number(row?.dataset.blockId) === pictureTarget.blockId);
    }
    if (!globalThis.CSS?.highlights) return;
    const selected = modelSelection && selection && !collapsed(selection);
    highlight("document-selection", selected && ((id) => session.bounds(selection, id)));
    if (!searchMatch?.table) {
      highlight("document-search", searchMatch && ((id) =>
        id === searchMatch.blockId ? [searchMatch.start, searchMatch.end] : undefined));
    } else {
      const ranges = !composition && !remapping ? tableSearchRanges(searchMatch) : [];
      if (ranges.length) CSS.highlights.set("document-search", new Highlight(...ranges.map(({ range }) => range)));
      else CSS.highlights.delete("document-search");
    }
  }

  function restore(row, state, start, end = start) {
    paintRow(row, state.spans);
    if (row === document.activeElement) selectText(row, start, end);
  }

  function compatible(row, state, chosen) {
    return chosen && chosen.anchor.blockId === state.blockId && chosen.focus.blockId === state.blockId &&
      Math.min(chosen.anchor.offset, chosen.focus.offset) >= state.start &&
      Math.max(chosen.anchor.offset, chosen.focus.offset) <= state.start + row.textContent.length;
  }

  function apply(row, state, { start, end }, text) {
    if (!writable(row)) return;
    if (!session.replace({ blockId: state.blockId, start: state.start + start, end: state.start + end, text })) {
      restore(row, state, start, end);
      return;
    }
    preferredCaretX = undefined;
    const delta = text.length - (end - start);
    for (let index = state.item.index + 1; index < state.blockItems.length; index += 1) {
      const next = state.blockItems[index];
      if (next.kind === ROW) rowState(next, state.blockItems).start += delta;
    }
    state.spans = spliceSpans(state.spans, start, end, text);
    restore(row, state, start + text.length);
    selection = caretAt(state.blockId, state.start + start + text.length);
    modelSelection = false;
    refreshHighlight();
    notify();
    onEdit();
  }

  function placeTemporaryCaret(next) {
    const row = document.activeElement;
    const previous = rows.get(row);
    const line = session.lineAt(next.focus);
    if (!previous || !line || locked) return;
    // Keep a native editing host available while a structural edit is repaginated.
    const item = {
      blockId: next.focus.blockId, index: 0, kind: ROW, start: line.start,
      spans: [{ text: line.text, format: previous.spans[0]?.format ?? {} }],
    };
    rows.set(row, rowState(item, [item]));
    row.dataset.blockId = item.blockId;
    transient = row;
    row.contentEditable = "plaintext-only";
    paintRow(row, item.spans);
    selectText(row, next.focus.offset - line.start);
    modelSelection = !collapsed(next);
  }

  function update(next, needsRemapping, change) {
    if (!next) return false;
    preferredCaretX = undefined;
    selection = next;
    modelSelection = true;
    if (needsRemapping) {
      remapping = true;
      placeTemporaryCaret(next);
      refreshEditableRows();
    }
    refreshHighlight();
    notify();
    onEdit(change);
    return true;
  }

  function replaceSelection(chosen, value, row, state) {
    if (!chosen) return;
    if (!value.includes("\n") && row && state && compatible(row, state, chosen)) {
      const start = Math.min(chosen.anchor.offset, chosen.focus.offset) - state.start;
      const end = Math.max(chosen.anchor.offset, chosen.focus.offset) - state.start;
      apply(row, state, { start, end }, value);
    } else if (!update(session.replaceSelection(chosen, value), true)) {
      restoreSelection(chosen);
    }
  }

  function perform(command, value) {
    if (!enabled || locked || composition) return;
    const chosen = captureSelection();
    if (command === "undo" || command === "redo") {
      update(session[command](), true);
    } else if (command === "bold" || command === "italic") {
      update(session.characterFormat(chosen, command), false);
    } else if (["heading", "style", "bullet"].includes(command)) {
      update(session.paragraphFormat(chosen, command === "heading" ? "style" : command,
        command === "heading" ? model.headingId : value), false);
    }
  }

  container.addEventListener("compositionstart", (event) => {
    const row = event.target;
    const state = writable(row) && rows.get(row);
    const chosen = state && captureSelection();
    if (!state || !chosen) return;
    preferredCaretX = undefined;
    composition = { row, state, chosen, local: nativeRange() };
    refreshHighlight();
    notify();
  });

  container.addEventListener("compositionend", (event) => {
    if (event.target !== composition?.row) return;
    const { row, state, chosen, local } = composition;
    composition = undefined;
    // Chrome's temporary DOM may be shorter than the committed selection after a cancellation.
    paintRow(row, state.spans);
    if (event.data) replaceSelection(chosen, event.data, row, state);
    else restoreSelection(chosen ?? local);
    notify();
    onIdle();
  });

  function deleteFrom(chosen, direction, row, state) {
    if (!chosen) return;
    if (collapsed(chosen)) {
      const next = session.move(chosen.focus, direction);
      if (!next) return;
      chosen = { anchor: chosen.focus, focus: next };
      if (collapsed(chosen)) return;
    }
    replaceSelection(chosen, "", row, state);
  }

  container.addEventListener("beforeinput", (event) => {
    if (locked || (remapping && event.target !== transient)) {
      event.preventDefault();
      return;
    }
    const row = event.target;
    const state = writable(row) && rows.get(row);
    if (!state || event.isComposing || composition || !event.cancelable) return;
    event.preventDefault();
    const chosen = captureSelection();
    const { inputType } = event;
    if (inputType === "insertText" || inputType === "insertReplacementText" || inputType === "insertFromPaste") {
      const text = event.data ?? event.dataTransfer?.getData("text/plain");
      if (text) replaceSelection(chosen, text.replace(/\r\n?/gu, "\n"), row, state);
    } else if (inputType === "insertParagraph" || inputType === "insertLineBreak") {
      replaceSelection(chosen, "\n", row, state);
    } else if (inputType === "deleteContentBackward" || inputType === "deleteContentForward") {
      deleteFrom(chosen, inputType === "deleteContentBackward" ? -1 : 1, row, state);
    } else if (inputType === "deleteByCut" && chosen && !collapsed(chosen)) {
      replaceSelection(chosen, "", row, state);
    } else if (inputType === "historyUndo" || inputType === "historyRedo") {
      perform(inputType === "historyUndo" ? "undo" : "redo");
    }
  });

  container.addEventListener("paste", (event) => {
    if (!rows.has(event.target)) return;
    if (!writable(event.target) || composition) { event.preventDefault(); return; }
    const html = event.clipboardData?.getData("text/html");
    if (!html) return;
    const paragraphs = readClipboardHtml(html);
    if (!paragraphs.length) return;
    event.preventDefault();
    update(session.pasteSelection(captureSelection(), paragraphs), true);
  });

  function locate(point) {
    let candidate;
    for (const row of container.querySelectorAll(`.doc-row[data-block-id="${point.blockId}"]`)) {
      const state = rows.get(row);
      if (!state || state.start > point.offset) continue;
      candidate = { row, state, offset: Math.min(row.textContent.length, point.offset - state.start) };
      if (point.offset < state.start + row.textContent.length) break;
    }
    return candidate;
  }

  function locateInRow(row, point) {
    const state = rows.get(row);
    if (!state || !row.isConnected || state.blockId !== point.blockId) return;
    const offset = point.offset - state.start;
    if (offset >= 0 && offset <= row.textContent.length) return { row, offset };
  }

  function restoreSelection(chosen, { focus = true, focusRow } = {}) {
    if (!chosen || !session?.range(chosen)) return;
    selection = chosen;
    const end = focus && (locateInRow(focusRow, chosen.focus) ?? locate(chosen.focus));
    if (end && writable(end.row)) {
      const start = focusRow ? locateInRow(end.row, chosen.anchor) : locate(chosen.anchor);
      if (start?.row === end.row) {
        modelSelection = false;
        selectText(end.row, start.offset, end.offset);
      } else {
        modelSelection = true;
        selectText(end.row, end.offset);
      }
    } else {
      modelSelection = true;
    }
    refreshHighlight();
    notify();
  }

  function moveSelection(next, reveal = true) {
    selection = next;
    modelSelection = true;
    if (reveal) {
      onReveal(next.focus);
      restoreSelection(next);
    } else {
      refreshHighlight();
      notify();
    }
  }

  function moveVertically(row, chosen, direction, extend) {
    const source = locateInRow(row, chosen.focus) ?? locate(chosen.focus);
    if (!source) return;
    preferredCaretX ??= caretX(source.row, source.offset, document.createRange()) + window.scrollX;
    const adjacent = direction < 0 ? "previousElementSibling" : "nextElementSibling";
    let target = source.row[adjacent];
    while (target && !rows.has(target)) target = target[adjacent];
    if (!target) {
      const page = source.row.closest(".printed-page");
      const body = page && onAdjacentPage(Number(page.dataset.pageNumber) - 1, direction)?.querySelector(".printed-body");
      target = direction < 0 ? body?.lastElementChild : body?.firstElementChild;
      while (target && !rows.has(target)) target = target[adjacent];
    }
    if (!target || !writable(target)) return;
    const state = rows.get(target);
    const offset = nearestCaretOffset(target, preferredCaretX - window.scrollX);
    const focus = { blockId: state.blockId, offset: state.start + offset };
    // A wrapped line's end can share its document offset with the next line's start.
    restoreSelection({ anchor: extend ? chosen.anchor : focus, focus }, { focusRow: target });

    const box = target.getBoundingClientRect();
    const top = document.querySelector("header").getBoundingClientRect().bottom;
    if (box.top < top) window.scrollBy(0, box.top - top);
    else if (box.bottom > window.innerHeight) window.scrollBy(0, box.bottom - window.innerHeight);
  }

  document.addEventListener("selectionchange", () => {
    if (!writable() || composition || modelSelection) return;
    const next = nativeRange();
    if (next && session.range(next)) {
      if (selection?.focus.blockId !== next.focus.blockId || selection.focus.offset !== next.focus.offset) {
        preferredCaretX = undefined;
      }
      selection = next;
      refreshHighlight();
      notify();
    }
  });

  function pointerPosition(event) {
    const caret = document.caretPositionFromPoint(event.clientX, event.clientY);
    return caret && pointAt(caret.offsetNode, caret.offset);
  }

  container.addEventListener("pointerdown", (event) => {
    if (event.button !== 0) return;
    preferredCaretX = undefined;
    const picture = event.target.closest("[data-picture-id]");
    const owner = picture?.closest(".doc-row");
    if (picture && rows.has(owner) && writable(owner)) {
      event.preventDefault();
      tableTarget = undefined;
      pictureTarget = { blockId: Number(owner.dataset.blockId), id: Number(picture.dataset.pictureId) };
      const bounds = picture.getBoundingClientRect();
      pictureDrag = { picture, owner, x: event.clientX, y: event.clientY, bounds };
      refreshHighlight();
      notify();
      return;
    }
    if (pictureTarget) { pictureTarget = undefined; refreshHighlight(); notify(); }
    const hit = pointerPosition(event);
    if (!hit || !writable(hit.row)) return;
    const previous = captureSelection();
    if (event.shiftKey && previous) {
      event.preventDefault();
      moveSelection({ anchor: previous.anchor, focus: hit.point });
    } else {
      modelSelection = false;
      selection = caretAt(hit.point.blockId, hit.point.offset);
      drag = { x: event.clientX, y: event.clientY, anchor: hit, extended: false };
      refreshHighlight();
      notify();
    }
  });

  window.addEventListener("pointermove", (event) => {
    if (pictureDrag && event.buttons & 1) {
      const x = event.clientX - pictureDrag.x;
      const y = event.clientY - pictureDrag.y;
      if (Math.hypot(x, y) > 3) pictureDrag.picture.style.transform = `translate(${x}px, ${y}px)`;
      return;
    }
    if (!drag || !writable() || !(event.buttons & 1) || composition) return;
    const hit = pointerPosition(event);
    if (!hit || (!drag.extended && hit.row === drag.anchor.row) ||
        Math.hypot(event.clientX - drag.x, event.clientY - drag.y) < 3) return;
    event.preventDefault();
    drag.extended = true;
    moveSelection({ anchor: drag.anchor.point, focus: hit.point }, false);
  });

  window.addEventListener("pointerup", (event) => {
    if (pictureDrag) {
      const { picture, owner, bounds, x, y } = pictureDrag;
      pictureDrag = undefined;
      picture.style.transform = "";
      const dx = event.clientX - x;
      const dy = event.clientY - y;
      if (Math.hypot(dx, dy) > 3) pictureCommand("place", {
        inline: false, wrap: session.pictureState(pictureTarget)?.wrap ?? "wrapSquare",
        relativeX: "margin", relativeY: "paragraph",
        x: Math.max(0, bounds.left - owner.closest(".printed-body").getBoundingClientRect().left + dx),
        y: Math.max(0, bounds.top - owner.getBoundingClientRect().top + dy),
      });
      return;
    }
    if (drag?.extended) restoreSelection(selection);
    drag = undefined;
  });
  window.addEventListener("pointercancel", () => {
    if (pictureDrag) pictureDrag.picture.style.transform = "";
    pictureDrag = drag = undefined;
  });

  function pictureCommand(command, value) {
    if (!enabled || locked || composition) return;
    const beginning = session.edge();
    const chosen = captureSelection() ?? (beginning && caretAt(beginning.blockId, beginning.offset));
    const change = session.pictureCommand(command, pictureTarget, chosen, value);
    if (!change) return;
    pictureTarget = change.target;
    update(change.selection, change.remap);
  }

  document.addEventListener("keydown", (event) => {
    const row = event.target.closest?.(".doc-row");
    if ((!rows.has(row) && !tableCell(event.target) && !event.target.closest?.("#ribbon")) ||
        !enabled || locked || composition || event.isComposing) return;
    const shortcut = (event.ctrlKey || event.metaKey) && !event.altKey;
    const key = event.key.toLowerCase();
    const vertical = (key === "arrowup" || key === "arrowdown") && !event.altKey && !event.ctrlKey && !event.metaKey;
    if (!vertical && !["shift", "control", "alt", "meta"].includes(key)) preferredCaretX = undefined;
    if (shortcut && ["z", "y", "b", "i"].includes(key)) {
      event.preventDefault();
      perform(key === "b" ? "bold" : key === "i" ? "italic" : key === "y" || event.shiftKey ? "redo" : "undo");
      return;
    }
    if (!rows.has(row) || !writable(row)) return;
    const chosen = captureSelection();
    if (shortcut && key === "a") {
      event.preventDefault();
      const anchor = session.edge();
      const focus = session.edge(true);
      if (anchor && focus) moveSelection({ anchor, focus }, false);
      return;
    }
    if (!chosen) return;
    const state = rows.get(row);
    if (vertical) {
      event.preventDefault();
      moveVertically(row, chosen, key === "arrowup" ? -1 : 1, event.shiftKey);
    } else if (modelSelection && !collapsed(chosen) && (key === "delete" || key === "backspace")) {
      event.preventDefault();
      replaceSelection(chosen, "", row, state);
    } else if (event.shiftKey && (key === "home" || key === "end")) {
      event.preventDefault();
      const focus = shortcut ? session.edge(key === "end") :
        { blockId: state.blockId, offset: state.start + (key === "end" ? row.textContent.length : 0) };
      if (focus) moveSelection({ anchor: chosen.anchor, focus });
    } else if (["arrowleft", "arrowright"].includes(key) && !shortcut) {
      const direction = key === "arrowleft" ? -1 : 1;
      const local = chosen.focus.offset - state.start;
      const boundary = collapsed(chosen) && (direction < 0 ? local === 0 : local === row.textContent.length);
      if (event.shiftKey || modelSelection || boundary) {
        event.preventDefault();
        const extent = session.range(chosen);
        const focus = !event.shiftKey && !collapsed(chosen) && modelSelection ?
          { blockId: model.blocks[direction < 0 ? extent.first : extent.last].id, offset: direction < 0 ? extent.start : extent.end } :
          session.move(chosen.focus, direction);
        if (focus) moveSelection({ anchor: event.shiftKey ? chosen.anchor : focus, focus });
      }
    }
  });

  for (const kind of ["copy", "cut"]) {
    document.addEventListener(kind, (event) => {
      if (!enabled || !rows.has(document.activeElement) || composition) return;
      const chosen = captureSelection();
      if (!chosen || collapsed(chosen)) return;
      event.preventDefault();
      event.clipboardData?.setData("text/plain", session.copySelection(chosen));
      event.clipboardData?.setData("text/html", writeClipboardHtml(session.formattedSelection(chosen)));
      if (kind === "cut" && writable()) {
        const row = document.activeElement;
        replaceSelection(chosen, "", row, rows.get(row));
      }
    });
  }

  function lock() {
    let chosen = captureSelection();
    locked = true;
    if (composition) {
      const { row, state, chosen: original } = composition;
      chosen = original;
      composition = undefined;
      const clean = row.cloneNode(false);
      clean.contentEditable = "false";
      paintRow(clean, state.spans);
      rows.set(clean, state);
      if (transient === row) transient = clean;
      row.blur();
      row.replaceWith(clean);
    }
    refreshEditableRows();
    notify();
    return chosen;
  }

  return {
    open(document) {
      composition = drag = selection = transient = searchMatch = tableTarget = pictureTarget = pictureDrag = undefined;
      preferredCaretX = undefined;
      modelSelection = enabled = locked = remapping = false;
      display = new WeakMap();
      model = document;
      session = createTextSession(model);
      refreshHighlight();
      notify();
    },
    resetDisplay() { display = new WeakMap(); remapping = false; transient = undefined; },
    register(row, item, blockItems) {
      if (!item.placeholder) {
        const state = rowState(item, blockItems);
        rows.set(row, state);
        if (state.spans !== item.spans) paintRow(row, state.spans);
        if (writable(row)) row.contentEditable = "plaintext-only";
      }
    },
    pinnedElement() {
      const focused = document.activeElement;
      return composition?.row ?? (rows.has(focused) || tableCell(focused) ? focused : undefined);
    },
    enable() {
      if (!enabled) {
        enabled = true;
        refreshEditableRows();
        notify();
      }
    },
    perform,
    reviewCommand(command, value) {
      if (!session) return;
      if (["author", "track"].includes(command)) { session.reviewCommand(command, undefined, value); return; }
      if (enabled && !locked && !composition) update(session.reviewCommand(command, captureSelection(), value), true);
    },
    reviewState: () => session?.reviewState(),
    settingsState: () => session?.settingsState(captureSelection()),
    settingsCommand(command, value) {
      if (enabled && !locked && !composition) update(session.settingsCommand(command, value, captureSelection()), true);
    },
    pictureCommand,
    tableCommand(command, value) {
      if (!enabled || locked || composition) return;
      const chosen = captureSelection();
      const target = command === "insert" ? { blockId: chosen?.focus.blockId ?? session.edge()?.blockId } : tableTarget;
      if (target) update(session.tableCommand(command, target, chosen, value), false);
    },
    focusTable() {
      if (!session?.tableState(tableTarget)) return false;
      renderedCells({ blockId: tableTarget.blockId, table: tableTarget })[0]?.focus({ preventScroll: true });
      return true;
    },
    find: (query, options) => session?.findMatches(query, options) ?? [],
    replaceMatches(query, value, match, options) {
      if (!enabled || locked || composition) return;
      const change = session.replaceMatches(query, value, match, captureSelection(), options);
      if (change) update(change.selection, true, change);
    },
    setSearchMatch(match) {
      searchMatch = match;
      refreshHighlight();
    },
    scrollToSearchMatch() {
      if (!searchMatch) return;
      const hit = searchMatch.table ? undefined : locate({ blockId: searchMatch.blockId, offset: searchMatch.start });
      const target = searchMatch.table ? tableSearchRanges(searchMatch)[0]?.line : hit?.row;
      if (!target || (hit && hit.offset >= hit.row.textContent.length)) return;
      const box = target.getBoundingClientRect();
      if (box.top < document.querySelector("header").getBoundingClientRect().bottom || box.bottom > innerHeight) {
        target.scrollIntoView({ block: "center", inline: "nearest" });
      }
    },
    refreshHighlight,
    lock,
    unlock(chosen, { focus = true } = {}) {
      locked = false;
      refreshEditableRows();
      if (document.activeElement === document.body || rows.has(document.activeElement)) restoreSelection(chosen, { focus });
      notify();
    },
    isLocked: () => locked,
    isComposing: () => Boolean(composition),
    captureSelection,
    restoreSelection,
  };
}
