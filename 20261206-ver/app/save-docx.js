import { readXml } from "./docx.js";
import { patchReviewParts } from "./review.js";
import { patchPicture } from "./picture.js";
import { marginParts } from "./doc-settings.js";
import { formatParts, patchFormat, xmlBytes } from "./save-format.js";

const XML = "http://www.w3.org/XML/1998/namespace";
const MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const invalidXmlText = /[^\u0009\u000A\u000D\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/u;
const itemNames = { paragraph: "p", run: "r", text: "t", tab: "tab", hyperlink: "hyperlink", break: "br", picture: "drawing",
  noteReference: "footnoteReference" };

function patchBody(model) {
  const root = readXml(model.originalPackage, model.mainPart);
  const document = root.ownerDocument;
  const ns = root.namespaceURI;
  const body = [...root.children].find((element) => element.namespaceURI === ns && element.localName === "body");
  const changedText = [];
  const originalBody = body.cloneNode(true);
  const originalByPath = new Map();
  function indexSource(children) {
    for (const item of children) {
      originalByPath.set(item.source.path.join("/"), item);
      if (item.children) indexSource(item.children);
    }
  }
  indexSource(model.originalBlocks);
  const makeElement = (name) => document.createElementNS(ns, root.prefix ? `${root.prefix}:${name}` : name);
  let shapeId = [...root.getElementsByTagNameNS("*", "docPr")]
    .reduce((max, shape) => Math.max(max, Number(shape.getAttribute("id")) || 0), 0);

  function sourceElement(parent, node) {
    const path = node.source?.path;
    const element = path && node.source.part === model.mainPart && parent.children[path.at(-1)];
    const expected = itemNames[node.kind];
    const equivalentText = node.kind === "text" && element?.localName === "delText";
    if (!element || (expected && ((!equivalentText && element.localName !== expected) || element.namespaceURI !== ns))) {
      throw new Error("The edited element could not be matched to the original DOCX.");
    }
    return element;
  }

  function newElement(node) {
    if (node.source) {
      const path = node.source.path;
      const original = originalByPath.get(path.join("/"));
      const element = path.reduce((parent, index) => parent?.children[index], originalBody)?.cloneNode(true);
      if (!element || !original || original.kind !== node.kind) throw new Error("Invalid DOCX element source.");
      if (node.kind === "paragraph" && node.id !== original.id) {
        for (const name of ["paraId", "textId"]) element.removeAttributeNS("http://schemas.microsoft.com/office/word/2010/wordml", name);
      }
      patchNode(element, original, node);
      return element;
    }

    const name = node.table ? "tbl" : node.kind === "review" || node.kind === "revision" ? node.name : itemNames[node.kind];
    if (!name || node.kind === "hyperlink") throw new Error("The new document element cannot be saved.");
    const element = makeElement(name);
    if (node.kind === "break" && node.breakType !== "textWrapping") {
      element.setAttributeNS(ns, root.prefix ? `${root.prefix}:type` : "w:type", node.breakType);
    }
    if (node.kind === "review") element.setAttributeNS(ns, `${root.prefix || "w"}:id`, node.commentId);
    if (node.kind === "noteReference") element.setAttributeNS(ns, `${root.prefix || "w"}:id`, node.noteId);
    if (node.kind === "revision") {
      for (const [key, value] of Object.entries(node.revision)) element.setAttributeNS(ns, `${root.prefix || "w"}:${key}`, value);
    }
    patchNode(element, undefined, node);
    return element;
  }

  function patchNode(element, original, node) {
    if (original === node) return;
    if (node.table && original?.table !== node.table) patchTable(element, original?.table, node.table);
    if (node.kind === "picture" && original?.picture !== node.picture) patchPicture(element, node.picture, original?.picture, () => ++shapeId);
    if (node.kind === "text" && original?.text !== node.text) changedText.push([element, node.text]);
    if (node.children) {
      patchChildren(element, original?.children ?? [], node.children);
      patchFormat(element, node.kind, original?.format, node.format);
    }
  }

  function childrenNamed(parent, name) {
    return [...parent.children].filter((node) => node.namespaceURI === ns && node.localName === name);
  }

  function setProperty(parent, name, value, nsName = "val") {
    let node = childrenNamed(parent, name)[0];
    if (value === undefined || value === false) { node?.remove(); return; }
    if (!node) node = parent.appendChild(makeElement(name));
    if (value !== true) node.setAttributeNS(ns, `${root.prefix || "w"}:${nsName}`, String(value));
  }

  function patchCell(cell, value) {
    const originals = childrenNamed(cell, "p");
    for (const [index, line] of value.split("\n").entries()) {
      const paragraph = originals[index] ?? cell.appendChild(makeElement("p"));
      const originalRun = paragraph.getElementsByTagNameNS(ns, "r")[0];
      const properties = originalRun && childrenNamed(originalRun, "rPr")[0];
      for (const node of [...paragraph.children]) if (node.localName !== "pPr") node.remove();
      if (!line) continue;
      const run = paragraph.appendChild(makeElement("r"));
      if (properties) run.append(properties.cloneNode(true));
      changedText.push([run.appendChild(makeElement("t")), line]);
    }
    for (const paragraph of originals.slice(value.split("\n").length)) paragraph.remove();
  }

  function patchTable(element, original, table) {
    const originalRows = childrenNamed(element, "tr");
    if (!original && !childrenNamed(element, "tblPr").length) {
      const properties = element.insertBefore(makeElement("tblPr"), element.firstChild);
      const width = properties.appendChild(makeElement("tblW"));
      width.setAttributeNS(ns, `${root.prefix || "w"}:type`, "auto");
      width.setAttributeNS(ns, `${root.prefix || "w"}:w`, "0");
    }
    let grid = childrenNamed(element, "tblGrid")[0];
    if (!grid) grid = element.insertBefore(makeElement("tblGrid"), originalRows[0] ?? null);
    if (table.grid !== original?.grid) {
      for (const column of childrenNamed(grid, "gridCol")) column.remove();
      for (const width of table.grid) {
        const column = grid.appendChild(makeElement("gridCol"));
        column.setAttributeNS(ns, `${root.prefix || "w"}:w`, String(width));
      }
    }
    for (const row of table.rows) {
      const prior = original?.rows.find((candidate) => candidate.sourceIndex === row.sourceIndex);
      const entry = originalRows[row.sourceIndex]?.cloneNode(true) ?? makeElement("tr");
      const oldCells = childrenNamed(entry, "tc");
      if (row.repeat !== prior?.repeat || row.keepTogether !== prior?.keepTogether) {
        const properties = childrenNamed(entry, "trPr")[0] ?? entry.insertBefore(makeElement("trPr"), entry.firstChild);
        if (row.keepTogether !== prior?.keepTogether) setProperty(properties, "cantSplit", row.keepTogether);
        if (row.repeat !== prior?.repeat) setProperty(properties, "tblHeader", row.repeat);
      }
      if (row !== prior) {
        for (const cell of row.cells) {
          const previous = oldCells[cell.sourceIndex];
          const next = previous?.cloneNode(true) ?? makeElement("tc");
          if (!previous && cell.span > 1) setProperty(next.appendChild(makeElement("tcPr")), "gridSpan", cell.span);
          if (cell.text !== undefined || !previous) patchCell(next, cell.text ?? "");
          entry.append(next);
        }
        for (const cell of oldCells) cell.remove();
      }
      element.append(entry);
    }
    for (const row of originalRows) row.remove();
  }

  function patchChildren(parent, original, edited) {
    if (original === edited) return;

    // Locate the original XML siblings before insertions or deletions change their indices.
    const sources = new Map(original.map((node) => [node.id, { node, element: sourceElement(parent, node) }]));
    let next = original.length ? sources.get(original.at(-1).id).element.nextSibling :
      parent === body ? [...body.children].find((item) => item.localName === "sectPr" && item.namespaceURI === ns) ?? null : null;
    for (let i = edited.length - 1; i >= 0; i -= 1) {
      const node = edited[i];
      const found = sources.get(node.id);
      if (!found) {
        const element = newElement(node);
        parent.insertBefore(element, next);
        next = element;
        continue;
      }
      sources.delete(node.id);
      next = found.element;
      patchNode(next, found.node, node);
    }

    for (const { node, element } of sources.values()) {
      if (parent === body && node.kind !== "paragraph") throw new Error("An unsupported document block cannot be removed.");
      element.remove();
    }
  }

  patchChildren(body, model.originalBlocks, model.blocks);

  if (model.settingsEdits?.sections.size || model.settingsEdits?.margins.size) {
    const sections = [...body.children].flatMap((block) => block.localName === "sectPr" ? [block] :
      childrenNamed(block, "pPr").flatMap((properties) => childrenNamed(properties, "sectPr")));
    const sectionAt = (index) => sections[index] ??= body.appendChild(makeElement("sectPr"));
    const wordAttribute = (element, key, value) => element.setAttributeNS(ns, `${root.prefix || "w"}:${key}`, value);
    for (const index of model.settingsEdits.sections) {
      const section = sectionAt(index);
      const settings = model.sections[index];
      let size = childrenNamed(section, "pgSz")[0];
      if (!size) size = section.insertBefore(makeElement("pgSz"), childrenNamed(section, "pgMar")[0] ?? null);
      let margins = childrenNamed(section, "pgMar")[0];
      if (!margins) margins = section.insertBefore(makeElement("pgMar"), size.nextSibling);
      for (const [name, key] of [["w", "width"], ["h", "height"], ["orient", "orientation"]]) wordAttribute(size, name, settings[key]);
      for (const name of ["top", "right", "bottom", "left"]) wordAttribute(margins, name, settings[name]);
    }
    for (const margin of marginParts(model)) {
      const section = sectionAt(margin.index);
      const name = `${margin.kind}Reference`;
      const reference = childrenNamed(section, name).find((node) => node.getAttributeNS(ns, "type") === "default") ??
        section.insertBefore(makeElement(name), [...section.children].find((node) => margin.kind === "header" ?
          node.localName !== "headerReference" : !["headerReference", "footerReference"].includes(node.localName)) ?? null);
      wordAttribute(reference, "type", "default");
      const relationshipNs = ns.startsWith("http://purl.oclc.org/") ? "http://purl.oclc.org/ooxml/officeDocument/relationships" :
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
      reference.setAttributeNS(relationshipNs, "r:id", margin.id);
    }
  }

  function setText(element, value) {
    if (/^[ \t\r\n]|[ \t\r\n]$/u.test(value)) element.setAttributeNS(XML, "xml:space", "preserve");
    element.textContent = value;
  }

  for (const [element, text] of changedText) {
    if (invalidXmlText.test(text)) throw new Error("The document contains a character that cannot be saved to DOCX.");
    const pieces = text.split("\t");
    setText(element, pieces[0]);
    let last = element;
    for (const piece of pieces.slice(1)) {
      const tab = makeElement("tab");
      const following = element.cloneNode(false);
      setText(following, piece);
      last.after(tab, following);
      last = following;
    }
  }

  if (model.blocks.some((block) => block.children?.some((node) => node.kind === "revision")) ||
      model.originalBlocks.some((block) => block.children?.some((node) => node.kind === "revision"))) {
    for (const node of [...body.getElementsByTagNameNS(ns, "t"), ...body.getElementsByTagNameNS(ns, "delText")]) {
      let parent = node.parentElement;
      while (parent && parent !== body && !["del", "moveFrom"].includes(parent.localName)) parent = parent.parentElement;
      const name = parent && parent !== body ? "delText" : "t";
      if (node.localName === name) continue;
      const replacement = makeElement(name);
      for (const attr of node.attributes) replacement.setAttributeNS(attr.namespaceURI, attr.name, attr.value);
      replacement.textContent = node.textContent;
      node.replaceWith(replacement);
    }
  }
  const review = patchReviewParts(model, readXml, xmlBytes);
  const parts = [{ path: model.mainPart, bytes: xmlBytes(document) }, ...review, ...formatParts(model, ns, review)];
  return [...new Map(parts.map((part) => [part.path, part])).values()];
}

function packageInWorker(archive, bodyPath, replacements) {
  return new Promise((resolve, reject) => {
    const worker = new Worker(new URL("./save-worker.js", import.meta.url), { type: "module" });
    function fail(message) {
      worker.terminate();
      reject(new Error(message));
    }
    worker.addEventListener("message", ({ data }) => {
      if (data?.archive instanceof Uint8Array) {
        worker.terminate();
        resolve(data.archive);
      } else {
        fail(data?.error || "DOCX generation failed.");
      }
    }, { once: true });
    worker.addEventListener("error", (event) => {
      event.preventDefault();
      fail(event.message || "The DOCX save Worker could not start.");
    }, { once: true });
    worker.addEventListener("messageerror", () => fail("The generated DOCX could not be read."), { once: true });
    try {
      worker.postMessage({ archive, bodyPath, replacements }, [archive.buffer, ...replacements.map(({ bytes }) => bytes.buffer)]);
    } catch (error) {
      fail(String(error));
    }
  });
}

export async function writeDocx(model) {
  if (model.blocks.length === model.originalBlocks.length &&
      model.blocks.every((block, index) => block === model.originalBlocks[index])) {
    return model.originalPackage.copyArchive();
  }
  const replacements = patchBody(model);
  return packageInWorker(model.originalPackage.copyArchive(), model.mainPart, replacements);
}

export function downloadDocx(archive, name) {
  const blob = new Blob([archive], { type: MIME });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  try {
    anchor.href = url;
    anchor.download = /\.docx$/iu.test(name) ? name : `${name}.docx`;
    document.body.append(anchor);
    anchor.click();
  } finally {
    anchor.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
}
