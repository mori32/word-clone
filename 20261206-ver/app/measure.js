import { paragraphStyle, runStyle } from "./document-format.js";

const graphemes = new Intl.Segmenter("ja", { granularity: "grapheme" });
const eastAsianRuns = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\u3000-\u303f\uff01-\uff60][\p{M}\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\u3000-\u303f\uff01-\uff60]*/gu;

export const ROW = 0;
export const PAGE_BREAK = 1;
export const START_PAGE = 2;
export const SECTION = 3;
export const KEEP_LINES = 4;
export const KEEP_NEXT = 8;
export const WIDOW_CONTROL = 16;
export const NOTE_ANCHOR = 32;
export const NOTE_ROW = 64;
export const TABLE_ROW = 128;
export const TABLE_HEADER = 256;
export const layoutUnits = (px) => Math.round(px * 64);
const fixedPx = (px) => layoutUnits(px) / 64;

function twips(value, fallback) {
  return value != null && value !== "" && Number.isFinite(Number(value)) && Number(value) >= 0
    ? Number(value) / 15 : fallback;
}

export function pageGeometry(page) {
  let width = fixedPx(twips(page.width, 0) || 210 * 96 / 25.4);
  let height = fixedPx(twips(page.height, 0) || 297 * 96 / 25.4);
  if (page.orientation === "landscape" && width < height) [width, height] = [height, width];
  const edges = [page.top, page.right, page.bottom, page.left].map((edge) => fixedPx(twips(edge, 96)));
  if (edges[1] + edges[3] >= width) edges[1] = edges[3] = fixedPx(width / 8);
  if (edges[0] + edges[2] >= height) edges[0] = edges[2] = fixedPx(height / 8);
  const [top, right, bottom, left] = edges;
  return { width, height, top, right, bottom, left, bodyWidth: width - left - right, bodyHeight: height - top - bottom,
    linePitch: ["lines", "linesAndChars", "snapToChars"].includes(page.gridType) ? twips(page.linePitch, 0) : 0,
    headerDistance: fixedPx(twips(page.headerDistance, top / 2)), footerDistance: fixedPx(twips(page.footerDistance, bottom / 2)) };
}

function fontPixels(value, fallback) {
  const size = Number(value);
  return Number.isFinite(size) && size > 0 ? size * 2 / 3 : fallback;
}

function fontFamily(format) {
  const font = format.eastAsiaFont || format.font;
  return font ? `${JSON.stringify(font)}, Meiryo, sans-serif` : 'Meiryo, "Yu Gothic", sans-serif';
}

function fontDeclaration(format, pixels) {
  return `${format.italic ? "italic" : "normal"} ${format.bold ? 700 : 400} ${pixels}px ${fontFamily(format)}`;
}

function lineGridMetrics() {
  const ratios = new Map();
  let context;
  return (format) => {
    const referenceSize = 256;
    const font = fontDeclaration(format, referenceSize);
    if (!ratios.has(font)) {
      if (context === undefined) context = document.createElement("canvas").getContext("2d");
      if (context) context.font = font;
      const metrics = context?.measureText("Ag");
      const ratio = metrics && (metrics.fontBoundingBoxAscent + metrics.fontBoundingBoxDescent) / referenceSize;
      ratios.set(font, ratio || 1);
    }
    // Word's single-line box includes leading beyond the font ascent and descent.
    return fontPixels(format.sizeHalfPoints, 16) * ratios.get(font) * 1.3;
  };
}

function eastAsianAdvances() {
  const context = document.createElement("canvas").getContext("2d");
  const corrections = new Map();
  return function* correct(part) {
    if (!context || !part.text || part.format.picture || part.format.noteId) {
      yield part;
      return;
    }
    const size = fontPixels(part.format.sizeHalfPoints, 16);
    const font = fontDeclaration(part.format, size);
    if (!corrections.has(font)) {
      const sample = "日";
      const referenceSize = 256;
      context.font = fontDeclaration(part.format, referenceSize);
      const em = context.measureText(sample).width / referenceSize;
      context.font = font;
      // At some fractional sizes Chrome rounds each fullwidth glyph to a device pixel.
      corrections.set(font, em === 1 ? size - context.measureText(sample).width : 0);
    }
    const letterSpacing = corrections.get(font);
    if (Math.abs(letterSpacing) < 1 / 64) {
      yield part;
      return;
    }
    const format = { ...part.format, letterSpacing };
    let end = 0;
    for (const match of part.text.matchAll(eastAsianRuns)) {
      if (match.index > end) yield { ...part, text: part.text.slice(end, match.index) };
      yield { ...part, format, text: match[0] };
      end = match.index + match[0].length;
    }
    if (end < part.text.length) yield { ...part, text: part.text.slice(end) };
  };
}

function pictureBox(picture, load, id) {
  const box = document.createElement("span");
  box.className = "doc-picture";
  if (id !== undefined) box.dataset.pictureId = id;
  box.style.width = `${picture.width}px`;
  box.style.height = `${picture.height}px`;
  const url = load && picture.image?.createUrl();
  if (url) {
    const img = document.createElement("img");
    img.alt = picture.alternative;
    img.src = url;
    box.append(img);
  } else if (load) {
    box.setAttribute("role", "img");
    box.setAttribute("aria-label", picture.external ? "リンク画像" : picture.alternative);
    box.dataset.placeholder = picture.external ? "リンク画像" : picture.alternative;
  }
  return box;
}

function textSpan({ text, format }, load = false) {
  if (format.picture) {
    const box = pictureBox(format.picture, load, format.pictureId);
    const marker = document.createElement("span");
    marker.className = "doc-picture-marker";
    marker.textContent = text;
    box.prepend(marker);
    return box;
  }
  const span = document.createElement("span");
  const font = format.eastAsiaFont || format.font;
  if (font) span.style.fontFamily = fontFamily(format);
  span.style.fontSize = `${fontPixels(format.sizeHalfPoints, 16)}px`;
  if (format.letterSpacing) span.style.letterSpacing = `${format.letterSpacing}px`;
  if (format.kerningHalfPoints !== undefined) {
    span.style.fontKerning = Number(format.kerningHalfPoints) <= fontPixels(format.sizeHalfPoints, 16) * 1.5 ? "normal" : "none";
  }
  span.style.fontWeight = format.bold ? "700" : "400";
  span.style.fontStyle = format.italic ? "italic" : "normal";
  if (format.noteId) {
    span.className = "footnote-reference";
    span.style.fontSize = `${fontPixels(format.sizeHalfPoints, 16) * 0.67}px`;
  }
  span.textContent = text;
  return span;
}

function* inlineParts(inlines, base, styles) {
  for (const element of inlines) {
    switch (element.kind) {
      case "run": {
        const format = runStyle({ styles }, element.format, base);
        yield* inlineParts(element.children, format, styles);
        break;
      }
      case "hyperlink":
        yield* inlineParts(element.children, base, styles);
        break;
      case "revision":
        if (element.name === "ins") yield* inlineParts(element.children, base, styles);
        break;
      case "text":
        yield { text: element.text, format: base };
        break;
      case "tab":
        yield { text: "\t", format: base };
        break;
      case "break":
        yield { breakType: element.breakType };
        break;
      case "noteReference":
        if (element.text) yield { text: element.text, format: { ...base, noteId: element.noteId } };
        break;
      case "picture":
        if (element.picture.inline) yield { text: element.text, format: { ...base, picture: element.picture, pictureId: element.id } };
        else yield { float: element.picture, pictureId: element.id };
        break;
      case "field": {
        const field = fieldName(element.instruction);
        if (field) yield { field, format: base };
        else yield* inlineParts(element.children, base, styles);
        break;
      }
      case "fieldMark":
        yield { marker: element.marker, format: base };
        break;
      case "fieldInstruction":
        yield { instruction: element.text };
        break;
    }
  }
}

function fieldName(instruction) {
  return /^\s*(NUMPAGES|PAGE)(?=\s|$)/iu.exec(instruction)?.[1].toUpperCase();
}

export function renderMargin(blocks, model, name) {
  const region = document.createElement("div");
  region.className = `doc-${name}`;
  for (const block of blocks) {
    if (block.kind !== "paragraph") continue;
    const layout = paragraphLayout(block, model);
    const paragraph = document.createElement("div");
    paragraph.className = "doc-margin-line";
    paragraph.style.textAlign = layout.properties.alignment === "both" ? "justify" : layout.properties.alignment ?? "left";
    const fields = [];
    for (const part of layout.parts) {
      if (part.marker === "begin") fields.push({ instruction: "", resolved: false });
      const active = fields.at(-1);
      if (active && part.instruction) active.instruction += part.instruction;
      if (active && part.marker === "separate") {
        active.resolved = true;
        active.field = fieldName(active.instruction);
        if (active.field) appendField(active.field, part.format);
      }
      if (part.marker === "end") fields.pop();
      if (active && (!active.resolved || active.field)) continue;
      if (part.field) appendField(part.field, part.format);
      if (part.text) paragraph.append(textSpan(part));
      if (part.breakType) paragraph.append(document.createElement("br"));
    }
    function appendField(field, format) {
      const span = textSpan({ text: "…", format });
      span.dataset.docxField = field;
      paragraph.append(span);
    }
    region.append(paragraph);
  }
  return region;
}

function* segments(parts) {
  let spans = [];
  let start = 0;
  let position = 0;
  for (const part of parts) {
    if (part.breakType) {
      yield { spans, start, pageBreak: part.breakType === "page" };
      spans = [];
      start = ++position;
    } else if (part.text) {
      const pieces = part.text.split(/(\r\n|[\r\n])/u);
      for (const [index, text] of pieces.entries()) {
        if (index % 2) {
          yield { spans, start, pageBreak: false };
          spans = [];
          start = position + text.length;
        } else if (text) {
          spans.push({ ...part, text, start: position });
        }
        position += text.length;
      }
    }
  }
  yield { spans, start, pageBreak: false };
}

function* measuredRows(flow, spans, width, lineHeight, floats = []) {
  if (!spans.length) {
    yield [];
    return;
  }
  flow.style.width = `${width}px`;
  flow.style.lineHeight = `${lineHeight}px`;
  const content = document.createDocumentFragment();
  for (const float of floats) {
    const reservation = document.createElement("div");
    reservation.style.cssFloat = float.side;
    reservation.style.width = `${float.reservedWidth}px`;
    reservation.style.height = `${float.bottom}px`;
    content.append(reservation);
  }
  for (const part of spans) content.append(textSpan(part));
  flow.replaceChildren(content);
  const top = flow.getBoundingClientRect().top;
  const range = document.createRange();
  let current = 0;
  let row = [];
  for (const [index, part] of spans.entries()) {
    const span = flow.children[index + floats.length];
    const node = part.format.picture ? span.firstChild.firstChild : span.firstChild;
    const rowAt = (offset) => {
      range.setStart(node, offset);
      range.setEnd(node, offset + 1);
      const rect = range.getClientRects()[0];
      return rect ? Math.max(0, Math.floor((rect.top + rect.height / 2 - top) / lineHeight)) : current;
    };
    let offset = 0;
    let boundaries;
    const last = part.text.length - 1;
    const lastRow = rowAt(last);
    while (offset <= last) {
      const nextRow = rowAt(offset);
      while (nextRow > current) {
        yield row;
        row = [];
        current += 1;
      }
      let end = part.text.length;
      if (lastRow > current) {
        let low = offset + 1;
        let high = last;
        while (low < high) {
          const middle = low + Math.floor((high - low) / 2);
          if (rowAt(middle) <= current) low = middle + 1;
          else high = middle;
        }
        boundaries ??= graphemes.segment(part.text);
        const boundary = boundaries.containing(low);
        end = boundary.index > offset ? boundary.index : boundary.index + boundary.segment.length;
      }
      row.push({ ...part, text: part.text.slice(offset, end), start: part.start + offset });
      offset = end;
    }
  }
  yield row;
}

function sliceSpans(spans, start, end = Infinity) {
  const pieces = [];
  for (const part of spans) {
    const from = Math.max(start, part.start);
    const to = Math.min(end, part.start + part.text.length);
    if (from < to) pieces.push({ ...part, start: from, text: part.text.slice(from - part.start, to - part.start) });
  }
  return pieces;
}

function* rowsWithHangingPunctuation(flow, inlineFlow, spans, width, lineHeight) {
  let remaining = spans;
  while (remaining.length) {
    const rows = measuredRows(flow, remaining, width, lineHeight);
    let row = rows.next().value;
    let wrapped = false;
    for (const next of rows) {
      const head = next.map(({ text }) => text).join("").match(/^(?:[^\s、。])?[、。]/u)?.[0];
      if (head && row.length) {
        const start = next[0].start;
        const end = start + head.length;
        const prefix = sliceSpans(next, start, end - 1);
        inlineFlow.replaceChildren(...[...row, ...prefix].map((part) => textSpan(part)));
        if (inlineFlow.getBoundingClientRect().width <= width) {
          yield [...row, ...sliceSpans(next, start, end)];
          remaining = sliceSpans(remaining, end);
          wrapped = true;
          break;
        }
      }
      yield row;
      row = next;
    }
    if (!wrapped) {
      yield row;
      return;
    }
  }
  if (!spans.length) yield [];
}

function paragraphLayout(block, model, grid) {
  const styles = model.styles;
  const { properties, run: base } = paragraphStyle(model, block);
  const parts = [...inlineParts(block.children, base, styles)];
  let size = fontPixels(base.sizeHalfPoints, 16);
  for (const part of parts) size = Math.max(size, fontPixels(part.format?.sizeHalfPoints, 0));
  const line = twips(properties.line, 0);
  const preferredHeight = properties.lineRule === "exact" || properties.lineRule === "atLeast"
    ? line : size * (Number(properties.line) > 0 ? Number(properties.line) / 240 : 1.25);
  const pictureHeight = parts.reduce((largest, part) => Math.max(largest, part.format?.picture?.height ?? 0), 0);
  let height = Math.max(Math.ceil(size * 1.18), preferredHeight, pictureHeight);
  if (grid?.pitch && properties.lineRule === "exact" && line > 0) {
    height = line;
  } else if (grid?.pitch && properties.snapToGrid !== false) {
    let single = 0;
    for (const part of parts) {
      if (part.text && !part.format.picture) single = Math.max(single, grid.metrics(part.format));
    }
    if (!single) single = grid.metrics(base);
    const desired = properties.lineRule === "atLeast" ? Math.max(line, single) : single * (Number(properties.line) > 0 ? Number(properties.line) / 240 : 1);
    height = Math.ceil(Math.max(desired, pictureHeight) / grid.pitch) * grid.pitch;
  }
  return {
    parts, properties, lineHeight: fixedPx(height),
    bullet: model.numbering.get(properties.numberingId)?.get(properties.numberingLevel ?? "0") === "bullet",
  };
}

function placeFloat(picture, geometry) {
  const x = picture.x === undefined ? (picture.side === "center" ? (geometry.bodyWidth - picture.width) / 2 :
    picture.side === "left" ? 0 : geometry.bodyWidth - picture.width) :
    picture.x - (picture.relativeX === "page" ? geometry.left : 0);
  const y = Math.max(0, (picture.y ?? 0) - (picture.relativeY === "page" ? geometry.top : 0));
  const side = x + picture.width / 2 < geometry.bodyWidth / 2 ? "left" : "right";
  const wraps = ["wrapSquare", "wrapTight", "wrapThrough", "wrapTopAndBottom"].includes(picture.wrap);
  const marginWidth = side === "left" ? x + picture.width + (picture.gap.right ?? 0) : geometry.bodyWidth - x + (picture.gap.left ?? 0);
  return { picture, x, y, side, wraps,
    reservedWidth: picture.wrap === "wrapTopAndBottom" ? geometry.bodyWidth : Math.max(0, Math.min(geometry.bodyWidth, marginWidth)),
    bottom: y + picture.height + (picture.gap.bottom ?? 0) };
}

function* wrapAroundPicture(flow, spans, width, lineHeight, picture, height, indentation) {
  const left = picture.x - (picture.picture.gap.left ?? 0) - indentation;
  const right = picture.x + picture.picture.width + (picture.picture.gap.right ?? 0);
  const top = picture.y - (picture.picture.gap.top ?? 0);
  let remaining = spans;

  function takeLine(available) {
    const row = measuredRows(flow, remaining, available, lineHeight).next().value;
    const last = row.at(-1);
    if (last) remaining = sliceSpans(remaining, last.start + last.text.length);
    return row;
  }

  while (remaining.length && height < picture.bottom) {
    if (height + lineHeight > top) {
      const leading = takeLine(left);
      const trailing = remaining.length ? takeLine(width - right) : [];
      const rightWrap = trailing.length ? { x: right, offset: trailing[0].start - (leading[0] ?? trailing[0]).start } : undefined;
      yield { row: [...leading, ...trailing], rightWrap };
    } else {
      yield { row: takeLine(width - indentation) };
    }
    height += lineHeight;
  }
  if (remaining.length) {
    for (const row of measuredRows(flow, remaining, width - indentation, lineHeight)) yield { row };
  }
}

function tableParagraphs(cell) {
  const paragraphs = cell.blocks.filter((block) => block.kind === "paragraph");
  if (cell.text === undefined) return paragraphs;
  return cell.text.split("\n").map((text, index) => {
    const prior = paragraphs[index];
    const run = prior?.children.find((node) => node.kind === "run");
    return { format: prior?.format ?? {}, children: [{ kind: "run", format: run?.format ?? {}, children: [{ kind: "text", text }] }] };
  });
}

function cellPadding(table, cell) {
  const margins = { ...table.margins, ...cell.margins };
  return { top: twips(margins.top, 0), right: twips(margins.right, 5), bottom: twips(margins.bottom, 0), left: twips(margins.left, 5) };
}

function renderTableRow({ table, row, width, model, slices = [], lineGrid, firstSlice, lastSlice }, load, coordinates) {
  const grid = document.createElement("table");
  grid.className = "doc-display-table";
  if (lineGrid) grid.classList.add("doc-grid-table");
  const gridWidth = table.grid.reduce((total, column) => total + column, 0);
  const preferred = table.preferredWidth || gridWidth;
  const equalColumns = !table.fixed && table.rows.every((row) => row.cells.every((cell) => !cell.preferredWidth && cell.span === 1));
  grid.style.width = `${preferred > 0 ? Math.min(width, preferred / 15) : width}px`;
  if (gridWidth > 0) {
    const group = grid.appendChild(document.createElement("colgroup"));
    for (const value of table.grid) {
      const column = group.appendChild(document.createElement("col"));
      column.style.width = `${equalColumns ? 100 / table.grid.length : 100 * value / gridWidth}%`;
    }
  }
  const line = grid.insertRow();
  if (!slices.length) line.style.height = `${twips(row.minimum, 0)}px`;
  for (const [column, entry] of row.cells.entries()) {
    const { span, blocks, text, vertical } = entry;
    const cell = line.insertCell();
    cell.colSpan = span;
    if (lineGrid) {
      const padding = cellPadding(table, entry);
      if (firstSlice === false) padding.top = 0;
      if (lastSlice === false) padding.bottom = 0;
      cell.style.padding = `${padding.top}px ${padding.right}px ${padding.bottom}px ${padding.left}px`;
    }
    if (coordinates) {
      cell.className = "doc-table-cell";
      cell.tabIndex = coordinates.repeated ? -1 : 0;
      cell.dataset.tableBlock = coordinates.blockId;
      cell.dataset.tableRow = coordinates.rowIndex;
      cell.dataset.tableColumn = column;
    }
    if (slices.length) {
      for (const slice of slices) {
        const content = slice[column];
        if (!content) continue;
        const paragraph = document.createElement("div");
        paragraph.className = "doc-cell-line";
        paragraph.dataset.cellOffset = content.offset;
        paragraph.style.lineHeight = `${content.height}px`;
        if (content.before) paragraph.style.marginTop = `${content.before}px`;
        if (content.after) paragraph.style.marginBottom = `${content.after}px`;
        for (const part of content.spans) paragraph.append(textSpan(part, load));
        cell.append(paragraph);
      }
      continue;
    }
    if (vertical || (text !== undefined && !lineGrid)) {
      cell.textContent = vertical ? "縦書きのため編集対象外" : text;
      continue;
    }
    for (const block of lineGrid ? tableParagraphs(entry) : blocks) {
      if (block.kind !== "paragraph") continue;
      const { parts, properties, lineHeight } = paragraphLayout(block, model, lineGrid);
      const paragraph = document.createElement("div");
      paragraph.style.lineHeight = `${lineHeight}px`;
      paragraph.style.marginTop = `${twips(properties.before, 0)}px`;
      paragraph.style.marginBottom = `${twips(properties.after, 0)}px`;
      for (const part of parts) {
        if (part.text) paragraph.append(textSpan(part, load));
        if (part.breakType) paragraph.append(document.createElement("br"));
      }
      if (lineGrid && !paragraph.childNodes.length) paragraph.append(document.createElement("br"));
      cell.append(paragraph);
    }
  }
  return grid;
}

function measureCell(flow, cell, width, model, lineGrid) {
  const lines = [];
  if (cell.vertical) return [{ spans: [{ text: "縦書きのため編集対象外", format: {} }], height: 20, offset: 0 }];
  const paragraphs = lineGrid ? tableParagraphs(cell) : cell.text === undefined ? cell.blocks.filter((block) => block.kind === "paragraph") :
    [{ format: {}, children: [{ kind: "text", text: cell.text }] }];
  let offset = 0;
  for (const paragraph of paragraphs) {
    const { parts, properties, lineHeight } = paragraphLayout(paragraph, model, lineGrid);
    const start = lines.length;
    for (const segment of segments(parts)) {
      for (const spans of measuredRows(flow, segment.spans, width, lineHeight)) {
        lines.push({ spans, height: lineHeight, offset: offset + (spans[0]?.start ?? segment.start) });
      }
    }
    if (lineGrid && lines.length > start) {
      lines[start].before = twips(properties.before, 0);
      lines.at(-1).after = twips(properties.after, 0);
    }
    offset += 1 + parts.reduce((size, part) => size + (part.breakType ? 1 : part.text?.length ?? 0), 0);
  }
  return lines;
}

function* measureTable(flow, cellFlow, table, geometry, model, lineGrid) {
  let headers = true;
  for (const [rowIndex, row] of table.rows.entries()) {
    const layout = { table, row, rowIndex, width: geometry.bodyWidth, model, lineGrid };
    const element = renderTableRow(layout, false);
    flow.replaceChildren(element);
    const fullHeight = fixedPx(Math.max(1, element.getBoundingClientRect().height));
    const widths = [...element.querySelectorAll("td")].map((cell) => {
      const style = getComputedStyle(cell);
      const width = lineGrid ? cell.getBoundingClientRect().width : cell.clientWidth;
      return Math.max(1, width - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight));
    });
    headers = headers && Boolean(row.repeat) && fullHeight < geometry.bodyHeight;
    const lines = row.cells.map((cell, index) => measureCell(cellFlow, cell, widths[index], model, lineGrid));
    const count = lines.reduce((max, cell) => Math.max(max, cell.length), 0);
    if (count < 2 || headers || (row.keepTogether && fullHeight <= geometry.bodyHeight)) {
      yield { table: layout, lineHeight: fullHeight, rules: TABLE_ROW | (headers ? TABLE_HEADER : 0) };
      continue;
    }
    let height = 0;
    const padding = lineGrid && row.cells.map((cell) => cellPadding(table, cell));
    for (let index = 0; index < count; index += 1) {
      const slice = lines.map((cell) => cell[index]);
      if (slice.every((cell) => !cell)) continue;
      const firstSlice = index === 0;
      const lastSlice = index === count - 1;
      const measured = slice.reduce((max, cell, column) => {
        const content = cell ? cell.height + (cell.before ?? 0) + (cell.after ?? 0) : 0;
        const edges = padding ? (firstSlice ? padding[column].top : 0) + (lastSlice ? padding[column].bottom : 0) : 0;
        return Math.max(max, content + edges);
      }, 0);
      const lineHeight = lastSlice ? Math.max(measured, fullHeight - height) : measured + (firstSlice && !lineGrid ? 3 : 0);
      height += lineHeight;
      yield { table: { ...layout, slice, firstSlice, lastSlice }, lineHeight, rules: TABLE_ROW };
    }
  }
}

export function* measureDocument(model, geometries, sectionStarts, blocks) {
  const flow = document.createElement("div");
  flow.className = "doc-flow";
  flow.setAttribute("aria-hidden", "true");
  const noteFlow = flow.cloneNode(false);
  const inlineFlow = flow.cloneNode(false);
  inlineFlow.style.cssText = "white-space:pre;width:max-content";
  document.body.append(flow, noteFlow, inlineFlow);
  const metrics = lineGridMetrics();
  const correctAdvances = model.eastAsianLayout && eastAsianAdvances();
  try {
    for (const block of blocks) {
      let index = 0;
      const record = (kind, options = {}) => ({ blockId: block.id, index: index++, kind, ...options });
      const geometry = geometries[block.section ?? 0];
      const lineGrid = geometry.linePitch ? { pitch: geometry.linePitch, metrics } : undefined;
      if (sectionStarts.has(block.id)) yield record(SECTION, { bodyHeight: geometry.bodyHeight });
      if (block.vertical) {
        yield record(ROW, { spans: [{ text: "縦書きのため編集対象外", format: {} }], lineHeight: 24,
          before: 0, after: 8, placeholder: true });
        continue;
      }
      if (block.kind !== "paragraph") {
        if (block.table?.rows.length) {
          flow.style.width = `${geometry.bodyWidth}px`;
          for (const item of measureTable(flow, noteFlow, block.table, geometry, model, model.adjustLineHeightInTable ? lineGrid : undefined)) {
            yield record(ROW, { ...item, spans: [], before: 0, after: 0, placeholder: true });
          }
          continue;
        }
        const text = block.name === "tbl" ? "表" : "表示対象外の要素";
        yield record(ROW, { spans: [{ text, format: {} }], lineHeight: 24, before: 0, after: 8, placeholder: true });
        continue;
      }
      const { parts, properties, lineHeight, bullet } = paragraphLayout(block, model, lineGrid);
      const bodyParts = correctAdvances ? parts.flatMap((part) => [...correctAdvances(part)]) : parts;
      if (properties.pageBreakBefore) yield record(START_PAGE);
      const before = fixedPx(twips(properties.before, 0));
      const after = fixedPx(twips(properties.after, lineGrid ? 0 : 6));
      const alignment = ["center", "right"].includes(properties.alignment) ? properties.alignment : "left";
      const indentation = bullet ? Math.min(24, geometry.bodyWidth / 4) : 0;
      const floats = parts.filter((part) => part.float).map((part) => ({ ...placeFloat(part.float, geometry), id: part.pictureId }));
      const square = floats.length === 1 ? floats[0] : undefined;
      const bothSides = square?.picture.wrap === "wrapSquare" && square.picture.wrapText === "bothSides" &&
        square.x - square.picture.gap.left - indentation >= 16 &&
        geometry.bodyWidth - square.x - square.picture.width - square.picture.gap.right >= 16;
      const rules = (properties.keepLines || floats.some((float) => float.wraps) ? KEEP_LINES : 0) |
        (properties.keepWithNext ? KEEP_NEXT : 0) | (properties.widowControl !== false ? WIDOW_CONTROL : 0);
      let first = true;
      let measuredHeight = 0;
      let pending;
      const placedNotes = new Set();
      function* emitRow(row) {
        const notes = new Set(row.spans.map((span) => span.format.noteId).filter((id) => id && !placedNotes.has(id)));
        yield record(ROW, { ...row, rules: rules | (notes.size ? NOTE_ANCHOR : 0) });
        for (const id of notes) {
          placedNotes.add(id);
          const note = model.footnotes.get(id);
          let leading = true;
          for (const paragraph of note.blocks) {
            if (paragraph.kind !== "paragraph") continue;
            const { parts, properties, lineHeight } = paragraphLayout(paragraph, model);
            for (const { spans } of segments(parts)) {
              for (const noteRow of measuredRows(noteFlow, spans, geometry.bodyWidth - 18, lineHeight)) {
                yield record(NOTE_ROW, { spans: noteRow, lineHeight, before: leading ? 6 : 0,
                  after: 0, label: leading ? note.label : "", alignment: properties.alignment });
                leading = false;
              }
            }
          }
        }
      }
      for (const { spans, start, pageBreak } of segments(bodyParts)) {
        // An inline page break needs no synthetic line before it.
        if (spans.length || !pageBreak) {
          const wrap = floats.filter((float) => float.wraps && float.bottom > measuredHeight)
            .map((float) => ({ ...float, bottom: float.bottom - measuredHeight }));
          const aroundPicture = bothSides && spans.length && measuredHeight < square.bottom;
          const width = geometry.bodyWidth - indentation;
          const hangs = model.eastAsianLayout && properties.overflowPunctuation !== false && !wrap.length;
          const rows = aroundPicture ? wrapAroundPicture(flow, spans, geometry.bodyWidth, lineHeight, square, measuredHeight, indentation) :
            hangs ? rowsWithHangingPunctuation(flow, inlineFlow, spans, width, lineHeight) : measuredRows(flow, spans, width, lineHeight, wrap);
          for (const measured of rows) {
            const { row, rightWrap } = aroundPicture ? measured : { row: measured };
            if (pending) yield* emitRow(pending);
            const leftFloat = (aroundPicture ? [] : floats).filter((float) => float.wraps && float.side === "left" &&
              float.picture.wrap !== "wrapTopAndBottom" && float.bottom > measuredHeight)
              .reduce((width, float) => Math.max(width, float.reservedWidth), 0);
            pending = {
              spans: row, start: row[0]?.start ?? start, lineHeight, before: first ? before : 0, after: 0,
              bullet: first && bullet, indentation: indentation + leftFloat, alignment, rightWrap,
              floating: first ? floats : undefined,
            };
            measuredHeight += lineHeight;
            first = false;
          }
        }
        if (pageBreak) {
          if (pending) yield* emitRow(pending);
          pending = undefined;
          yield record(PAGE_BREAK);
        }
      }
      const reserve = floats.filter((float) => float.wraps).reduce((height, float) => Math.max(height, float.bottom - measuredHeight), 0);
      if (pending) yield* emitRow({ ...pending, after, reserve });
    }
  } finally {
    flow.remove();
    noteFlow.remove();
    inlineFlow.remove();
  }
}

export function renderRow(item) {
  const row = document.createElement("div");
  row.className = item.placeholder ? "doc-row doc-placeholder" : "doc-row";
  row.dataset.blockId = item.blockId;
  row.style.height = `${item.lineHeight}px`;
  row.style.lineHeight = `${item.lineHeight}px`;
  row.style.marginTop = `${item.before}px`;
  row.style.marginBottom = `${item.after}px`;
  row.style.paddingLeft = `${item.indentation ?? 0}px`;
  row.style.textAlign = item.alignment ?? "left";
  if (item.bullet) row.classList.add("doc-bullet");
  if (item.table) {
    row.classList.add("doc-table-row");
    if (item.repeated) row.classList.add("doc-table-repeat");
    row.append(renderTableRow(item.table, true,
      { blockId: item.blockId, rowIndex: item.table.rowIndex, repeated: item.repeated }));
  } else {
    if (item.rightWrap) {
      row.dataset.wrapOffset = item.rightWrap.offset;
      row.style.setProperty("--wrap-right", `${item.rightWrap.x}px`);
    }
    paintRow(row, item.spans);
    for (const { picture, x, y, id } of item.floating ?? []) {
      const box = pictureBox(picture, true, id);
      box.classList.add("doc-floating-picture");
      box.style.left = `${x}px`;
      box.style.top = `${y}px`;
      row.append(box);
    }
  }
  return row;
}

export function renderNoteRow(item) {
  const row = document.createElement("div");
  row.className = "doc-note-row";
  row.style.lineHeight = `${item.lineHeight}px`;
  row.style.height = `${item.lineHeight}px`;
  row.style.marginTop = `${item.before}px`;
  row.style.textAlign = item.alignment ?? "left";
  if (item.label) row.dataset.footnoteNumber = item.label;
  paintRow(row, item.spans);
  return row;
}

export function paintRow(row, spans) {
  const floats = [...row.children].filter((child) => child.classList.contains("doc-floating-picture"));
  const content = document.createDocumentFragment();
  if (row.dataset.wrapOffset === undefined) {
    for (const span of spans) content.append(textSpan(span, true));
  } else {
    const trailing = document.createElement("span");
    trailing.className = "doc-wrap-right";
    let remaining = Number(row.dataset.wrapOffset);
    for (const span of spans) {
      if (remaining > 0) content.append(textSpan({ ...span, text: span.text.slice(0, remaining) }, true));
      if (span.text.length > remaining) trailing.append(textSpan({ ...span, text: span.text.slice(remaining) }, true));
      remaining = Math.max(0, remaining - span.text.length);
    }
    if (trailing.childNodes.length) content.append(trailing);
  }
  row.replaceChildren(content, ...floats);
}
