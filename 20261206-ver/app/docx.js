import { unzipSync } from "./vendor/fflate.js";
import { configureFormatting } from "./document-format.js";
import { readReview } from "./review.js";

const wordNamespaces = new Set([
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  "http://purl.oclc.org/ooxml/wordprocessingml/main",
]);
const packageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
const contentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
const officeRelationships = [
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/",
  "http://purl.oclc.org/ooxml/officeDocument/relationships/",
];
const MAX_FILE_BYTES = 128 * 1024 * 1024;
const MAX_XML_BYTES = 32 * 1024 * 1024;

function isOfficeRelationship(type, name) {
  return officeRelationships.some((prefix) => type === prefix + name);
}

function isPartPath(path) {
  return typeof path === "string" &&
    !/[\\:#?]/u.test(path) &&
    path.split("/").every((segment) => segment && segment !== "." && segment !== "..");
}

function resolveTarget(target, fromPart = "") {
  if (!target || /[\\:#?]/u.test(target) || target.startsWith("//")) {
    throw new Error("Invalid internal DOCX relationship.");
  }
  const parent = target.startsWith("/") ? [] : fromPart.split("/").slice(0, -1);
  for (const segment of target.replace(/^\//u, "").split("/")) {
    if (segment === ".") continue;
    if (segment === "..") {
      if (!parent.length) throw new Error("Relationship leaves the DOCX package.");
      parent.pop();
    } else {
      const decoded = decodeURIComponent(segment);
      if (!isPartPath(decoded) || decoded.includes("/")) throw new Error("Invalid DOCX part name.");
      parent.push(decoded);
    }
  }
  return parent.join("/");
}

function openPackage(archive) {
  return {
    copyArchive: () => archive.slice(),
    readPart(path, limit = MAX_FILE_BYTES) {
      if (!isPartPath(path)) throw new Error("Invalid DOCX part name.");
      let matched = false;
      const entries = unzipSync(archive, {
        filter({ name, originalSize }) {
          if (name !== path) return false;
          if (matched || originalSize > limit) throw new Error("Invalid DOCX part size or duplicate name.");
          matched = true;
          return true;
        },
      });
      return Object.hasOwn(entries, path) ? entries[path] : null;
    },
  };
}

export function readXml(pkg, part, required = true) {
  const bytes = pkg.readPart(part, MAX_XML_BYTES);
  if (!bytes && !required) return null;
  if (!bytes) throw new Error(`Missing DOCX part: ${part}`);
  const utf16 = (bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff);
  const encoding = utf16 ? (bytes[0] === 0xff ? "utf-16le" : "utf-16be") : "utf-8";
  const text = new TextDecoder(encoding, { fatal: true }).decode(bytes);
  const document = new DOMParser().parseFromString(text, "application/xml");
  const parseError = document.documentElement?.localName === "parsererror" ||
    document.getElementsByTagNameNS("http://www.mozilla.org/newlayout/xml/parsererror.xml", "parsererror").length ||
    document.getElementsByTagNameNS("http://www.w3.org/1999/xhtml", "parsererror").length;
  if (document.doctype || parseError) {
    throw new Error(`Invalid XML in DOCX part: ${part}`);
  }
  return document.documentElement;
}

export function relationshipPart(fromPart = "") {
  const segments = fromPart.split("/");
  const filename = segments.pop();
  return [...segments, "_rels", `${filename}.rels`].join("/");
}

function readRelationships(pkg, fromPart = "") {
  const relsPart = relationshipPart(fromPart);
  const root = readXml(pkg, relsPart, !fromPart);
  if (!root) return [];
  if (!isElement(root, packageRelationships, "Relationships")) throw new Error("Invalid DOCX relationships.");
  return [...root.children]
    .filter((element) => isElement(element, packageRelationships, "Relationship"))
    .map((element) => ({
      id: element.getAttribute("Id"),
      type: element.getAttribute("Type"),
      target: element.getAttribute("Target"),
      external: element.getAttribute("TargetMode") === "External",
    }));
}

function isElement(element, namespace, name) {
  return element.namespaceURI === namespace && element.localName === name;
}

function child(element, namespace, name) {
  return element ? [...element.children].find((node) => isElement(node, namespace, name)) : undefined;
}

function property(element, ns, name) {
  return child(element, ns, name)?.getAttributeNS(ns, "val") ?? undefined;
}

function toggle(element, ns, name) {
  const node = child(element, ns, name);
  if (!node) return undefined;
  return !["0", "false", "off"].includes(node.getAttributeNS(ns, "val"));
}

function runProperties(properties, ns) {
  const fonts = child(properties, ns, "rFonts");
  return {
    style: property(properties, ns, "rStyle"),
    bold: toggle(properties, ns, "b"),
    italic: toggle(properties, ns, "i"),
    font: fonts?.getAttributeNS(ns, "ascii") ?? undefined,
    eastAsiaFont: fonts?.getAttributeNS(ns, "eastAsia") ?? undefined,
    sizeHalfPoints: property(properties, ns, "sz"),
    kerningHalfPoints: property(properties, ns, "kern"),
  };
}

function paragraphProperties(properties, ns) {
  const numbering = child(properties, ns, "numPr");
  const spacing = child(properties, ns, "spacing");
  return {
    style: property(properties, ns, "pStyle"),
    alignment: property(properties, ns, "jc"),
    numberingId: property(numbering, ns, "numId"),
    numberingLevel: property(numbering, ns, "ilvl"),
    pageBreakBefore: toggle(properties, ns, "pageBreakBefore"),
    keepWithNext: toggle(properties, ns, "keepNext"),
    keepLines: toggle(properties, ns, "keepLines"),
    widowControl: toggle(properties, ns, "widowControl"),
    overflowPunctuation: toggle(properties, ns, "overflowPunct"),
    snapToGrid: toggle(properties, ns, "snapToGrid"),
    before: spacing?.getAttributeNS(ns, "before") ?? undefined,
    after: spacing?.getAttributeNS(ns, "after") ?? undefined,
    line: spacing?.getAttributeNS(ns, "line") ?? undefined,
    lineRule: spacing?.getAttributeNS(ns, "lineRule") ?? undefined,
  };
}

function relatedXml(pkg, part, relationships, type) {
  const path = relatedPath(part, relationships, type);
  return path ? readXml(pkg, path, false) : null;
}

export function relatedPath(part, relationships, type) {
  const relation = relationships.find(({ type: value, external }) => isOfficeRelationship(value, type) && !external);
  return relation ? resolveTarget(relation.target, part) : undefined;
}

function readStyles(pkg, part, relationships, ns) {
  const root = relatedXml(pkg, part, relationships, "styles");
  const defaults = child(root, ns, "docDefaults");
  const definitions = new Map();
  let defaultParagraph;
  for (const style of root?.children ?? []) {
    if (!isElement(style, ns, "style")) continue;
    const id = style.getAttributeNS(ns, "styleId");
    if (!id) continue;
    definitions.set(id, {
      name: property(style, ns, "name") ?? id,
      type: style.getAttributeNS(ns, "type"),
      basedOn: property(style, ns, "basedOn"),
      paragraph: paragraphProperties(child(style, ns, "pPr"), ns),
      run: runProperties(child(style, ns, "rPr"), ns),
    });
    if (style.getAttributeNS(ns, "type") === "paragraph" &&
        ["1", "true", "on"].includes(style.getAttributeNS(ns, "default"))) defaultParagraph = id;
  }
  return {
    definitions,
    defaultParagraph,
    paragraph: paragraphProperties(child(child(defaults, ns, "pPrDefault"), ns, "pPr"), ns),
    run: runProperties(child(child(defaults, ns, "rPrDefault"), ns, "rPr"), ns),
  };
}

function readNumbering(pkg, part, relationships, ns) {
  const root = relatedXml(pkg, part, relationships, "numbering");
  const abstract = new Map();
  const numbering = new Map();
  for (const node of root?.children ?? []) {
    if (isElement(node, ns, "abstractNum")) {
      abstract.set(node.getAttributeNS(ns, "abstractNumId"), new Map([...node.children]
        .filter((level) => isElement(level, ns, "lvl"))
        .map((level) => [level.getAttributeNS(ns, "ilvl"), property(level, ns, "numFmt")])));
    } else if (isElement(node, ns, "num")) {
      numbering.set(node.getAttributeNS(ns, "numId"), property(node, ns, "abstractNumId"));
    }
  }
  return new Map([...numbering].map(([id, abstractId]) => [id, abstract.get(abstractId)]));
}

function readPage(section, ns) {
  const size = child(section, ns, "pgSz");
  const margins = child(section, ns, "pgMar");
  const grid = child(section, ns, "docGrid");
  return {
    width: size?.getAttributeNS(ns, "w"),
    height: size?.getAttributeNS(ns, "h"),
    top: margins?.getAttributeNS(ns, "top"),
    right: margins?.getAttributeNS(ns, "right"),
    bottom: margins?.getAttributeNS(ns, "bottom"),
    left: margins?.getAttributeNS(ns, "left"),
    orientation: size?.getAttributeNS(ns, "orient"),
    breakType: property(section, ns, "type"),
    headerDistance: margins?.getAttributeNS(ns, "header"),
    footerDistance: margins?.getAttributeNS(ns, "footer"),
    firstPage: toggle(section, ns, "titlePg"),
    vertical: /^(?:tb|bt|vert)/iu.test(property(section, ns, "textDirection")),
    gridType: grid?.getAttributeNS(ns, "type"),
    linePitch: grid?.getAttributeNS(ns, "linePitch"),
  };
}

function readSections(body, blocks, ns, readMargin) {
  const sections = [];
  const inherited = { header: new Map(), footer: new Map() };
  function add(section) {
    for (const kind of ["header", "footer"]) {
      for (const reference of section?.children ?? []) {
        if (!isElement(reference, ns, kind + "Reference")) continue;
        const id = [...reference.attributes].find((attribute) => attribute.localName === "id")?.value;
        const type = reference.getAttributeNS(ns, "type");
        if (id && type) inherited[kind].set(type, readMargin(id, kind));
      }
    }
    sections.push({ ...readPage(section, ns), header: new Map(inherited.header), footer: new Map(inherited.footer) });
  }
  for (const block of blocks) {
    block.section = sections.length;
    if (!block.sectionBreak) continue;
    const paragraph = body.children[block.source.path[0]];
    add(child(child(paragraph, ns, "pPr"), ns, "sectPr"));
  }
  add(child(body, ns, "sectPr"));
  return sections;
}

function localChild(element, name) {
  return [...(element?.children ?? [])].find((child) => child.localName === name);
}

function localAttribute(element, name) {
  return [...(element?.attributes ?? [])].find((attribute) => attribute.localName === name)?.value;
}

function readPicture(element, resolveImage) {
  const frame = localChild(element, "inline") ?? localChild(element, "anchor");
  const extent = localChild(frame, "extent");
  if (!extent) return;
  const pixels = (units) => Number(units) / 9525;
  const width = pixels(extent.getAttribute("cx"));
  const height = pixels(extent.getAttribute("cy"));
  if (!(width > 0) || !(height > 0) || !Number.isFinite(width + height)) return;
  const blip = element.getElementsByTagNameNS("*", "blip")[0];
  const relationshipId = localAttribute(blip, "embed") ?? localAttribute(blip, "link");
  if (!relationshipId) return;
  const resolved = resolveImage?.(relationshipId) ?? {};
  const properties = localChild(frame, "docPr");
  const horizontal = localChild(frame, "positionH");
  const vertical = localChild(frame, "positionV");
  const wrap = [...frame.children].find((node) => node.localName.startsWith("wrap"));
  const gap = (side) => Math.max(0, pixels(frame.getAttribute(`dist${side}`)) || 0);
  return {
    width, height, ...resolved,
    alternative: properties?.getAttribute("descr") || properties?.getAttribute("name") || "図",
    inline: frame.localName === "inline",
    wrap: wrap?.localName,
    wrapText: wrap?.getAttribute("wrapText"),
    side: localChild(horizontal, "align")?.textContent.trim(),
    relativeX: horizontal?.getAttribute("relativeFrom"),
    relativeY: vertical?.getAttribute("relativeFrom"),
    x: horizontal && Number.isFinite(pixels(localChild(horizontal, "posOffset")?.textContent)) ?
      pixels(localChild(horizontal, "posOffset").textContent) : undefined,
    y: vertical && Number.isFinite(pixels(localChild(vertical, "posOffset")?.textContent)) ?
      pixels(localChild(vertical, "posOffset").textContent) : undefined,
    gap: { left: gap("L"), right: gap("R"), top: gap("T"), bottom: gap("B") },
  };
}

function readBody(body, ns, mainPart, auxiliary = false, resolveImage) {
  let nextId = 0;
  const base = (path) => ({ id: ++nextId, source: { part: mainPart, path } });
  const readInline = (element, path) => {
    const key = base(path);
    if (isElement(element, ns, "r")) {
      return {
        ...key, kind: "run", format: runProperties(child(element, ns, "rPr"), ns),
        children: readChildren(element, path, "rPr", readInline),
      };
    }
    if (isElement(element, ns, "t") || isElement(element, ns, "delText")) {
      return { ...key, kind: "text", text: element.textContent };
    }
    if (isElement(element, ns, "br")) {
      return { ...key, kind: "break", breakType: element.getAttributeNS(ns, "type") ?? "textWrapping" };
    }
    if (isElement(element, ns, "tab")) return { ...key, kind: "tab" };
    if (["commentRangeStart", "commentRangeEnd", "commentReference"].some((name) => isElement(element, ns, name))) {
      return { ...key, kind: "review", name: element.localName, commentId: element.getAttributeNS(ns, "id") };
    }
    if (isElement(element, ns, "ins") || isElement(element, ns, "del")) {
      return { ...key, kind: "revision", name: element.localName, revision: {
        id: element.getAttributeNS(ns, "id"), author: element.getAttributeNS(ns, "author"), date: element.getAttributeNS(ns, "date"),
      }, children: readChildren(element, path, "", readInline) };
    }
    if (isElement(element, ns, "drawing")) {
      const picture = readPicture(element, resolveImage);
      if (picture) return { ...key, kind: "picture", picture, text: picture.inline ? "\ufffc" : "" };
    }
    if (isElement(element, ns, "footnoteReference")) {
      return { ...key, kind: "noteReference", noteId: element.getAttributeNS(ns, "id"), text: "" };
    }
    if (auxiliary) {
      if (isElement(element, ns, "fldSimple")) return { ...key, kind: "field", instruction: element.getAttributeNS(ns, "instr"),
        children: readChildren(element, path, "", readInline) };
      if (isElement(element, ns, "fldChar")) return { ...key, kind: "fieldMark", marker: element.getAttributeNS(ns, "fldCharType") };
      if (isElement(element, ns, "instrText")) return { ...key, kind: "fieldInstruction", text: element.textContent };
    }
    if (isElement(element, ns, "hyperlink")) {
      return { ...key, kind: "hyperlink", children: readChildren(element, path, "", readInline) };
    }
    return { ...key, kind: "opaque", name: element.localName };
  };

  function readChildren(element, path, propertyName, read) {
    return [...element.children].flatMap((node, index) =>
      isElement(node, ns, propertyName) ? [] : [read(node, [...path, index])]);
  }

  return readChildren(body, [], "sectPr", (element, path) => {
    const key = base(path);
    if (!isElement(element, ns, "p")) {
      if (!isElement(element, ns, "tbl")) return { ...key, kind: "opaque", name: element.localName };
      const properties = child(element, ns, "tblPr");
      const width = child(properties, ns, "tblW");
      const readCellMargins = (element) => Object.fromEntries(["top", "right", "bottom", "left"].flatMap((side) => {
        const margin = child(element, ns, side);
        return margin?.getAttributeNS(ns, "type") === "dxa" ? [[side, margin.getAttributeNS(ns, "w")]] : [];
      }));
      const table = {
        fixed: child(properties, ns, "tblLayout")?.getAttributeNS(ns, "type") === "fixed",
        preferredWidth: width?.getAttributeNS(ns, "type") === "dxa" ? Number(width.getAttributeNS(ns, "w")) : undefined,
        margins: readCellMargins(child(properties, ns, "tblCellMar")),
        grid: [...(child(element, ns, "tblGrid")?.children ?? [])].filter((column) => isElement(column, ns, "gridCol"))
          .map((column) => Number(column.getAttributeNS(ns, "w"))),
        rows: [...element.children].filter((row) => isElement(row, ns, "tr")).map((row, sourceIndex) => ({
          sourceIndex,
          minimum: property(child(row, ns, "trPr"), ns, "trHeight"),
          keepTogether: toggle(child(row, ns, "trPr"), ns, "cantSplit"),
          repeat: toggle(child(row, ns, "trPr"), ns, "tblHeader"),
          cells: [...row.children].filter((cell) => isElement(cell, ns, "tc")).map((cell, sourceIndex) => ({
            sourceIndex,
            span: Math.max(1, Math.min(128, Number(property(child(cell, ns, "tcPr"), ns, "gridSpan")) || 1)),
            preferredWidth: Number(child(child(cell, ns, "tcPr"), ns, "tcW")?.getAttributeNS(ns, "w")) || undefined,
            margins: readCellMargins(child(child(cell, ns, "tcPr"), ns, "tcMar")),
            vertical: /^(?:tb|bt|vert)/iu.test(property(child(cell, ns, "tcPr"), ns, "textDirection")),
            blocks: readBody(cell, ns, mainPart, auxiliary, resolveImage),
          })),
        })),
      };
      return { ...key, kind: "opaque", name: "tbl", table };
    }
    return {
      ...key, kind: "paragraph", format: paragraphProperties(child(element, ns, "pPr"), ns),
      sectionBreak: Boolean(child(child(element, ns, "pPr"), ns, "sectPr")),
      children: readChildren(element, path, "pPr", readInline),
    };
  });
}

function readFootnotes(pkg, mainPart, relationships, ns, blocks) {
  const path = relatedPath(mainPart, relationships, "footnotes");
  const root = path && readXml(pkg, path, false);
  const notes = new Map();
  for (const note of root?.children ?? []) {
    if (!isElement(note, ns, "footnote") || note.hasAttributeNS(ns, "type") && note.getAttributeNS(ns, "type") !== "normal") continue;
    notes.set(note.getAttributeNS(ns, "id"), { blocks: readBody(note, ns, path, true), label: "" });
  }
  let next = 1;
  function label(nodes) {
    for (const node of nodes) {
      if (node.children) label(node.children);
      const footnote = node.kind === "noteReference" && notes.get(node.noteId);
      if (footnote) {
        footnote.label ||= String(next++);
        node.text = footnote.label;
      }
    }
  }
  label(blocks);
  return notes;
}

export async function readDocx(file) {
  if (file.size > MAX_FILE_BYTES) throw new Error("DOCX file is too large.");
  const archive = new Uint8Array(await file.arrayBuffer());
  const pkg = openPackage(archive);
  const types = readXml(pkg, "[Content_Types].xml");
  if (!isElement(types, contentTypes, "Types")) throw new Error("Invalid DOCX content types.");
  const main = readRelationships(pkg).find(({ type, external }) =>
    isOfficeRelationship(type, "officeDocument") && !external);
  if (!main) throw new Error("Missing main DOCX relationship.");
  const mainPart = resolveTarget(main.target);
  const root = readXml(pkg, mainPart);
  const ns = root.namespaceURI;
  const body = child(root, ns, "body");
  if (!wordNamespaces.has(ns) || !isElement(root, ns, "document") || !body) {
    throw new Error("The package does not contain a Word document body.");
  }
  const relationships = readRelationships(pkg, mainPart);
  const margins = new Map();
  const relationsById = new Map(relationships.map((relation) => [relation.id, relation]));
  const imageTypes = new Map([["png", "image/png"], ["jpg", "image/jpeg"], ["jpeg", "image/jpeg"],
    ["gif", "image/gif"], ["bmp", "image/bmp"], ["webp", "image/webp"]]);
  const imageSources = new Map();
  const blocks = readBody(body, ns, mainPart, false, (id) => {
    const relation = relationsById.get(id);
    if (!relation || !isOfficeRelationship(relation.type, "image")) return;
    if (relation.external) return { external: true };
    const part = resolveTarget(relation.target, mainPart);
    const mediaType = imageTypes.get(part.split(".").at(-1).toLowerCase());
    if (!mediaType) return;
    if (!imageSources.has(part)) imageSources.set(part, {
      part, mediaType,
      createUrl() {
        if (this.url === undefined) {
          try {
            const bytes = pkg.readPart(part);
            this.url = bytes ? URL.createObjectURL(new Blob([bytes], { type: mediaType })) : null;
          } catch {
            this.url = null;
          }
        }
        return this.url;
      },
    });
    return { image: imageSources.get(part) };
  });
  const sections = readSections(body, blocks, ns, (id, kind) => {
    if (margins.has(id)) return margins.get(id);
    const relation = relationsById.get(id);
    const path = relation && !relation.external && isOfficeRelationship(relation.type, kind) && resolveTarget(relation.target, mainPart);
    const root = path && readXml(pkg, path, false);
    const contents = root ? readBody(root, ns, path, true) : [];
    margins.set(id, contents);
    return contents;
  });
  const settings = relatedXml(pkg, mainPart, relationships, "settings");
  const compatibility = child(settings, ns, "compat");
  const reviewParts = new Map();
  for (const name of ["comments", "commentsExtended", "commentsIds", "commentsExtensible"]) {
    const relationship = relationships.find(({ type, external }) => !external &&
      (isOfficeRelationship(type, name) || (type?.startsWith("http://schemas.microsoft.com/office/") && type.endsWith("/relationships/" + name))));
    if (!relationship) continue;
    const path = resolveTarget(relationship.target, mainPart);
    const root = readXml(pkg, path, false);
    if (root) reviewParts.set(name, { path, root });
  }
  for (const block of blocks) {
    if (sections[block.section].vertical) block.vertical = true;
  }
  return configureFormatting({
    name: file.name,
    mainPart,
    blocks,
    originalBlocks: blocks.slice(),
    relationships,
    evenAndOddHeaders: toggle(settings, ns, "evenAndOddHeaders"),
    adjustLineHeightInTable: toggle(compatibility, ns, "adjustLineHeightInTable"),
    eastAsianLayout: toggle(compatibility, ns, "useFELayout"),
    footnotes: readFootnotes(pkg, mainPart, relationships, ns, blocks),
    imageSources,
    review: readReview(reviewParts),
    page: sections[0],
    sections,
    styles: readStyles(pkg, mainPart, relationships, ns),
    numbering: readNumbering(pkg, mainPart, relationships, ns),
    originalPackage: pkg,
  });
}
