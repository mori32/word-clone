import { createBodyEditor } from "./editor.js";
import { layoutUnits, measureDocument, NOTE_ROW, pageGeometry, renderMargin, renderNoteRow, renderRow, ROW, TABLE_HEADER } from "./measure.js";
import { createPageWindow, geometryForPage, pageAt, rowsForPage, sectionForPage } from "./page-window.js";

const BATCH_SIZE = 96;
const FRAME_BUDGET = 5;
const MEASUREMENT_WORDS = 6;

function changesBetween(before, after) {
  if (before.length === after.length && before.every((block, index) => block.id === after[index].id)) {
    const changes = [];
    for (let start = 0; start < after.length;) {
      if (before[start] === after[start]) { start += 1; continue; }
      let end = start + 1;
      while (end < after.length && before[end] !== after[end]) end += 1;
      changes.push({ start, removed: end - start, blocks: after.slice(start, end) });
      start = end;
    }
    return changes;
  }

  let start = 0;
  while (start < before.length && before[start] === after[start]) start += 1;
  let endBefore = before.length;
  let endAfter = after.length;
  while (endBefore > start && endAfter > start && before[endBefore - 1] === after[endAfter - 1]) {
    endBefore -= 1;
    endAfter -= 1;
  }
  return [{ start, removed: endBefore - start, blocks: after.slice(start, endAfter) }];
}

function packItem(packet, item) {
  const isRow = item.kind === ROW;
  const height = isRow ? item.lineHeight + (item.reserve ?? 0) :
    item.kind === NOTE_ROW ? item.lineHeight + item.before + item.after : item.bodyHeight ?? 0;
  packet.push(item.blockId, item.index, layoutUnits(height), item.kind | (item.rules ?? 0),
    isRow ? layoutUnits(item.before) : 0, isRow ? layoutUnits(item.after) : 0);
}

function pageBounds(bounds) {
  if (!(bounds instanceof Uint32Array) || bounds.length % 4) throw new Error("Invalid page boundaries.");
  const pages = [];
  for (let index = 0; index < bounds.length; index += 4) pages.push([...bounds.subarray(index, index + 4)]);
  return pages;
}

export function createPreview(worker, container, status, { onControls, onDocumentChange, keepSearchFocus }) {
  let sessionId = 0;
  let version = 0;
  let model;
  let geometries;
  let active;
  let accepted;
  let visible;
  let searchMatch;
  let revealSearch = false;
  const editor = createBodyEditor(container, {
    onEdit: (change) => start({ onStarted: () => onDocumentChange(change) }),
    onIdle: () => present(active),
    onReveal: (point) => view.reveal(pageAt(visible, point)),
    onAdjacentPage: (page, direction) => {
      for (let index = page + direction; index >= 0 && index < (visible?.pages.length ?? 0); index += direction) {
        for (const { item } of rowsForPage(visible, index)) {
          if (item.kind === ROW && !item.placeholder) return view.refresh(index);
        }
      }
    },
    onControls,
  });
  const view = createPageWindow(container, makePage, editor.pinnedElement, () => {
    refreshPageFields();
    editor.refreshHighlight();
  });

  function refreshPageFields() {
    for (const field of container.querySelectorAll("[data-docx-field]")) {
      const number = field.closest(".printed-page").dataset.pageNumber;
      const total = visible?.done && active === visible ? String(visible.pages.length) : "…";
      const value = field.dataset.docxField === "PAGE" ? number : total;
      if (field.textContent !== value) field.textContent = value;
    }
  }

  function showSearchMatch() {
    const ready = visible === active && active?.presented;
    editor.setSearchMatch(ready ? searchMatch : undefined);
    if (ready && revealSearch && searchMatch) {
      const { blockId, start: offset, table } = searchMatch;
      view.reveal(pageAt(visible, { blockId, offset, table }));
      editor.scrollToSearchMatch();
      revealSearch = false;
    }
  }

  function send(type, job, fields = {}, transfer = []) {
    worker.postMessage({ type, sessionId: job.sessionId, version: job.version, ...fields }, transfer);
  }

  function stop(job) {
    cancelAnimationFrame(job.frame);
    job.generator.return();
    if (!job.done) send("cancel", job);
  }

  function showError(job, error) {
    if (job !== active || container.dataset.layout !== "pending") return;
    if (job) stop(job);
    active = undefined;
    container.dataset.layout = "error";
    status.textContent = "ページを表示できませんでした。文書を開き直してください。";
    console.error(error);
  }

  function sendChanges(job) {
    const ranges = [];
    const packet = [];
    for (const change of job.changes) {
      const previous = packet.length;
      for (const block of change.blocks) {
        for (const item of job.items.get(block.id)) packItem(packet, item);
      }
      ranges.push(change.start, change.removed, (packet.length - previous) / MEASUREMENT_WORDS);
    }
    const encoded = Uint32Array.from(ranges);
    const items = Uint32Array.from(packet);
    send("applyChanges", job, { baseVersion: job.base.version, ranges: encoded, items }, [encoded.buffer, items.buffer]);
  }

  function measureChunk(job) {
    if (active !== job) return;
    const deadline = performance.now() + FRAME_BUDGET;
    const packet = [];
    let count = 0;
    let final = false;
    try {
      do {
        const next = job.generator.next();
        final = next.done;
        if (final) break;
        const item = next.value;
        if (item.index === 0) job.items.set(item.blockId, []);
        job.items.get(item.blockId).push(item);
        if (!job.base) packItem(packet, item);
        count += 1;
      } while (count < BATCH_SIZE && performance.now() < deadline);

      if (!job.base) {
        const items = Uint32Array.from(packet);
        send("appendMeasurements", job, { items, final }, [items.buffer]);
      } else if (final) {
        sendChanges(job);
      }
      if (!final) job.frame = requestAnimationFrame(() => measureChunk(job));
    } catch (error) {
      showError(job, error);
    }
  }

  function makePage(snapshot, index) {
    const page = document.createElement("section");
    const number = index + 1;
    page.dataset.pageNumber = number;
    page.className = "paper printed-page";
    page.setAttribute("aria-label", `${number}ページ目`);
    const geometry = geometryForPage(snapshot, index);
    const { width, height, top, right, bottom, left } = geometry;
    page.style.width = `${width}px`;
    page.style.height = `${height}px`;
    page.style.padding = `${top}px ${right}px ${bottom}px ${left}px`;
    const body = document.createElement("div");
    body.className = "printed-body";
    body.style.minHeight = `${geometry.bodyHeight}px`;
    const notes = document.createElement("div");
    notes.className = "doc-footnotes";
    const items = [...rowsForPage(snapshot, index)];
    const first = items[0];
    if (first?.item.table && !(first.item.rules & TABLE_HEADER)) {
      const headers = first.blockItems.filter((item) => item.rules & TABLE_HEADER);
      const headerHeight = headers.reduce((sum, item) => sum + item.lineHeight, 0);
      if (first.item.index > 0 && headerHeight + first.item.lineHeight <= geometry.bodyHeight) {
        for (const header of headers) body.append(renderRow({ ...header, repeated: true }));
      }
    }
    let after = 0;
    for (let at = 0; at < items.length; at += 1) {
      const { item, blockItems } = items[at];
      if (item.kind === NOTE_ROW) {
        notes.append(renderNoteRow(item));
        continue;
      }
      let draw = item;
      if (item.table?.slice) {
        const slices = [item.table.slice];
        let height = item.lineHeight;
        let lastSlice = item.table.lastSlice;
        for (let next = items[at + 1]?.item; next?.table?.slice && next.blockId === item.blockId &&
            next.table.rowIndex === item.table.rowIndex; next = items[at + 1]?.item) {
          slices.push(next.table.slice);
          height += next.lineHeight;
          lastSlice = next.table.lastSlice;
          at += 1;
        }
        draw = { ...item, lineHeight: height, table: { ...item.table, slices, lastSlice } };
      }
      const row = renderRow({ ...draw, before: Math.max(draw.before, after), after: draw.reserve ?? 0 });
      after = draw.after;
      editor.register(row, draw, blockItems);
      body.append(row);
    }
    if (notes.childElementCount) body.append(notes);
    page.append(body);
    const sectionId = sectionForPage(snapshot, index);
    const section = model.sections[sectionId];
    const sectionFirst = index === 0 || sectionForPage(snapshot, index - 1) !== sectionId;
    const variant = sectionFirst && section.firstPage ? "first" : model.evenAndOddHeaders && number % 2 === 0 ? "even" : "default";
    for (const kind of ["header", "footer"]) {
      const blocks = section[kind].get(variant);
      if (!blocks?.length) continue;
      const margin = renderMargin(blocks, model, kind);
      margin.style.left = `${left}px`;
      margin.style.right = `${right}px`;
      margin.style[kind === "header" ? "top" : "bottom"] = `${geometry[kind + "Distance"]}px`;
      page.append(margin);
    }
    return page;
  }

  function present(job) {
    if (job !== active || !job?.done || job.presented || editor.isLocked() || editor.isComposing()) return;
    job.presented = true;
    const selection = editor.captureSelection();
    const focus = !keepSearchFocus();
    if (visible !== job) {
      visible = job;
      editor.resetDisplay();
      view.show(visible, true, pageAt(visible, selection?.focus));
      if (!focus || !editor.focusTable()) editor.restoreSelection(selection, { focus });
    }
    editor.enable();
    container.dataset.layoutVersion = String(job.version);
    container.dataset.layout = "complete";
    status.textContent = "";
    refreshPageFields();
    showSearchMatch();
  }

  worker.addEventListener("message", ({ data }) => {
    const job = active;
    if (!job || data.sessionId !== job.sessionId || data.version !== job.version) return;
    if (data.type === "error") {
      showError(job, new Error(data.message));
      return;
    }
    if (data.type === "baseMismatch") {
      start({ forceFull: true });
      return;
    }
    if (data.type !== "pages" || job.done) return;
    try {
      const pages = pageBounds(data.bounds);
      if (job.base) {
        if (!data.done || data.baseVersion !== job.base.version || accepted !== job.base) {
          start({ forceFull: true });
          return;
        }
        const { start, removed } = data;
        const old = job.base.pages;
        if (!Number.isInteger(start) || !Number.isInteger(removed) || start < 0 || removed < 0 || start + removed > old.length) {
          throw new Error("Invalid page patch.");
        }
        job.pages = [...old.slice(0, start), ...pages, ...old.slice(start + removed)];
      } else {
        job.pages.push(...pages);
      }
      if (job.initial) {
        visible = job;
        view.show(job);
      }
      if (data.done) {
        job.done = true;
        send("accept", job);
        accepted = job;
        // Completed measurements and page boundaries are a base. The previous job can be collected.
        job.base = undefined;
        job.changes = undefined;
        present(job);
      }
    } catch (error) {
      showError(job, error);
    }
  });

  worker.addEventListener("error", (event) => showError(active, new Error(event.message)));
  document.fonts.addEventListener("loadingdone", () => {
    if (model && active) start({ initial: !accepted, forceFull: true });
  });

  function start({ initial = false, forceFull = false, onStarted } = {}) {
    if (active) stop(active);
    const blocks = model.blocks.slice();
    const ordinals = new Map(blocks.map((block, index) => [block.id, index]));
    const sectionStarts = new Set(blocks.filter((block, index) => index > 0 && block.section !== blocks[index - 1].section)
      .map((block) => block.id));
    geometries = model.sections.map(pageGeometry);
    const sectionChanges = accepted && (sectionStarts.size !== accepted.sectionStarts.size ||
      [...sectionStarts].some((id) => !accepted.sectionStarts.has(id)) || geometries.some((geometry, index) =>
        Object.keys(geometry).some((key) => geometry[key] !== accepted.geometries[index]?.[key])));
    const base = forceFull || sectionChanges ? undefined : accepted;
    const changes = base && changesBetween(base.blocks, blocks);
    if (changes?.length === 0) {
      // A quick Undo can return to the already accepted document while its replacement is pending.
      active = base;
      visible = undefined;
      base.presented = false;
      onStarted?.();
      present(base);
      return;
    }
    const items = new Map();
    const toMeasure = [];
    if (base) {
      for (const block of blocks) {
        const old = base.blocks[base.ordinals.get(block.id)];
        if (old === block) items.set(block.id, base.items.get(block.id));
        else toMeasure.push(block);
      }
    }
    const job = {
      sessionId, version: ++version, initial, base, changes, blocks, ordinals, geometries, items, sectionStarts,
      generator: measureDocument(model, geometries, sectionStarts, base ? toMeasure : blocks),
      pages: [], frame: 0,
    };
    active = job;
    refreshPageFields();
    editor.setSearchMatch(undefined);
    container.dataset.layout = "pending";
    onStarted?.();
    if (!base) send("reset", job, { pageHeight: layoutUnits(geometries[0].bodyHeight) });
    job.frame = requestAnimationFrame(() => measureChunk(job));
  }

  return {
    perform: editor.perform,
    reviewCommand: editor.reviewCommand,
    reviewState: editor.reviewState,
    settingsCommand: editor.settingsCommand,
    settingsState: editor.settingsState,
    pictureCommand: editor.pictureCommand,
    tableCommand: editor.tableCommand,
    find: editor.find,
    replaceMatches: editor.replaceMatches,
    setSearchMatch(match, scroll) {
      searchMatch = match;
      revealSearch = Boolean(match && (scroll || revealSearch));
      showSearchMatch();
    },
    lockEditing: editor.lock,
    unlockEditing(selection) {
      view.refresh(pageAt(visible, selection?.focus));
      editor.unlock(selection, { focus: !keepSearchFocus() });
      present(active);
    },
    open(document) {
      if (active) stop(active);
      for (const image of model?.imageSources.values() ?? []) {
        if (image.url) URL.revokeObjectURL(image.url);
        image.url = undefined;
      }
      active = accepted = visible = undefined;
      searchMatch = undefined;
      revealSearch = false;
      sessionId += 1;
      version = 0;
      model = document;
      geometries = model.sections.map(pageGeometry);
      editor.open(model);
      view.clear(geometries);
      window.scrollTo(0, 0);
      status.textContent = "ページを計算中…";
      start({ initial: true });
    },
  };
}
