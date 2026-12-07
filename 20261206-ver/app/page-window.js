import { NOTE_ROW, ROW } from "./measure.js";

const OVERSCAN = 2;
const PAGE_GAP = 16;

export function* rowsForPage(snapshot, index) {
  const [first, start, last, end] = snapshot.pages[index];
  if (!first) return;
  const begin = snapshot.ordinals.get(first);
  const stop = last ? snapshot.ordinals.get(last) : snapshot.blocks.length;
  if (begin === undefined || stop === undefined || stop < begin) throw new Error("Unknown page boundary.");
  for (let block = begin; block <= stop && block < snapshot.blocks.length; block += 1) {
    const blockItems = snapshot.items.get(snapshot.blocks[block].id);
    const from = block === begin ? start : 0;
    const to = block === stop ? end : blockItems.length;
    for (let at = from; at < to; at += 1) {
      const item = blockItems[at];
      if (item.kind === ROW || item.kind === NOTE_ROW) yield { item, blockItems };
    }
  }
}

export function pageAt(snapshot, selection) {
  if (!snapshot || !selection) return undefined;
  const block = snapshot.ordinals.get(selection.blockId);
  const blockItems = snapshot.items.get(selection.blockId);
  if (block === undefined || !blockItems) return undefined;

  let row = 0;
  for (const item of blockItems) {
    if (item.kind !== ROW) continue;
    if (selection.table && item.table?.rowIndex === selection.table.row) {
      const slice = item.table.slice?.[selection.table.column];
      if (!item.table.slice || slice && selection.offset >= slice.offset) row = item.index;
      if (!item.table.slice || slice && selection.offset < slice.offset) break;
    }
    if (selection.table) continue;
    if (item.start > selection.offset) break;
    row = item.index;
  }
  let low = 0;
  let high = snapshot.pages.length;
  while (low < high) {
    const middle = (low + high) >>> 1;
    const [id, index] = snapshot.pages[middle];
    const at = snapshot.ordinals.get(id) ?? Infinity;
    if (at < block || (at === block && index <= row)) low = middle + 1;
    else high = middle;
  }
  return Math.max(0, low - 1);
}

export function sectionForPage(snapshot, index) {
  const blockId = snapshot.pages[index][0];
  const block = blockId ? snapshot.blocks[snapshot.ordinals.get(blockId)] : snapshot.blocks.at(-1);
  return block?.section ?? 0;
}

export function geometryForPage(snapshot, index) {
  return snapshot.geometries[sectionForPage(snapshot, index)];
}

export function createPageWindow(container, renderPage, pinnedElement, onRefresh) {
  let snapshot;
  let frame = 0;
  let offsets = [];
  const mounted = new Map();
  container.classList.add("page-window");

  function clear(geometries) {
    snapshot = undefined;
    mounted.clear();
    container.replaceChildren();
    container.style.height = "0px";
    container.style.minWidth = `${geometries.reduce((widest, { width }) => Math.max(widest, width), 0)}px`;
    container.dataset.pageCount = "0";
    delete container.dataset.layoutVersion;
  }

  function indexAt(position) {
    let low = 0;
    let high = offsets.length;
    while (low < high) {
      const middle = (low + high) >>> 1;
      if (offsets[middle] <= position) low = middle + 1;
      else high = middle;
    }
    return Math.max(0, low - 1);
  }

  function refresh(extra) {
    if (!snapshot?.pages.length) return;
    const top = container.getBoundingClientRect().top;
    const count = snapshot.pages.length;
    const first = Math.max(0, indexAt(-top) - OVERSCAN);
    const last = Math.min(count - 1, indexAt(window.innerHeight - top) + OVERSCAN);
    const keep = new Set();
    for (let index = first; index <= last; index += 1) keep.add(index);
    const pinned = pinnedElement()?.closest(".printed-page");
    if (pinned?.parentElement === container) keep.add(Number(pinned.dataset.pageNumber) - 1);
    if (Number.isInteger(extra) && extra >= 0 && extra < count) keep.add(extra);

    for (const [index, element] of mounted) {
      if (!keep.has(index)) {
        element.remove();
        mounted.delete(index);
      }
    }
    let next = null;
    for (const index of [...keep].sort((a, b) => b - a)) {
      if (!mounted.has(index)) {
        const element = renderPage(snapshot, index);
        element.style.top = `${offsets[index]}px`;
        container.insertBefore(element, next);
        mounted.set(index, element);
      }
      next = mounted.get(index);
    }
    onRefresh();
    return mounted.get(extra);
  }

  function reveal(index) {
    if (!Number.isInteger(index) || offsets[index] === undefined || !snapshot?.pages.length) return;
    const top = container.getBoundingClientRect().top + offsets[index];
    if (top + geometryForPage(snapshot, index).height <= 0 || top >= innerHeight) {
      window.scrollTo(0, scrollY + top);
    }
    refresh(index);
  }

  function schedule() {
    if (frame) return;
    frame = requestAnimationFrame(() => {
      frame = 0;
      refresh();
    });
  }

  window.addEventListener("scroll", schedule, { passive: true });
  window.addEventListener("resize", schedule);

  return {
    clear,
    refresh,
    reveal,
    show(next, replace = false, extra) {
      if (replace) {
        mounted.clear();
        container.replaceChildren();
      }
      snapshot = next;
      container.style.minWidth = `${snapshot.geometries.reduce((widest, { width }) => Math.max(widest, width), 0)}px`;
      const count = next.pages.length;
      let height = 0;
      offsets = snapshot.pages.map((_, index) => {
        const start = height;
        height += geometryForPage(snapshot, index).height + PAGE_GAP;
        return start;
      });
      container.dataset.pageCount = String(count);
      container.style.height = `${count ? height - PAGE_GAP : 0}px`;
      refresh(extra);
    },
  };
}
