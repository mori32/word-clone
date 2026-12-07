import { readXml, relatedPath, relationshipPart } from "./docx.js";
import { generatedImages } from "./picture.js";
import { reviewAdditions } from "./review.js";
import { marginParts } from "./doc-settings.js";

const WORD_STRICT = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const TYPES = "http://schemas.openxmlformats.org/package/2006/content-types";
const COMMENT_PARAGRAPH = "http://schemas.microsoft.com/office/word/2010/wordml";
const EXTENDED_COMMENT = "http://schemas.microsoft.com/office/word/2012/wordml";
const XMLNS = "http://www.w3.org/2000/xmlns/";
const MARKUP_COMPATIBILITY = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const commentSchemas = {
  commentsExtended: { namespace: EXTENDED_COMMENT, root: "w15:commentsEx", relation: "http://schemas.microsoft.com/office/2011/relationships/commentsExtended" },
  commentsIds: { namespace: "http://schemas.microsoft.com/office/word/2016/wordml/cid", root: "w16cid:commentsIds",
    relation: "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds" },
  commentsExtensible: { namespace: "http://schemas.microsoft.com/office/word/2018/wordml/cex", root: "w16cex:commentsExtensible",
    relation: "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible" },
};
const order = {
  pPr: "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange",
  rPr: "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange",
  numPr: "ilvl numId numberingChange ins",
};
for (const name of Object.keys(order)) order[name] = order[name].split(" ");

export function xmlBytes(document) {
  const xml = new XMLSerializer().serializeToString(document).replace(/^<\?xml\s[^?]*\?>/u, (declaration) =>
    declaration.replace(/\bencoding\s*=\s*(["'])[^"']+\1/u, 'encoding="UTF-8"'));
  return new TextEncoder().encode(xml);
}

function child(parent, name) {
  return [...parent.children].find((item) => item.localName === name && item.namespaceURI === parent.namespaceURI);
}

export function wordElement(parent, name, value) {
  const ns = parent.namespaceURI;
  const prefix = parent.ownerDocument.documentElement.prefix;
  const element = parent.ownerDocument.createElementNS(ns, prefix ? `${prefix}:${name}` : name);
  if (value !== undefined) wordAttr(element, "val", value);
  return element;
}

function wordAttr(element, name, value) {
  const prefix = element.prefix || "w";
  element.setAttributeNS(element.namespaceURI, `${prefix}:${name}`, String(value));
}

function ensure(parent, name) {
  let node = child(parent, name);
  if (node) return node;
  node = wordElement(parent, name);
  const positions = order[parent.localName];
  const index = positions?.indexOf(name);
  const after = positions?.length && index >= 0 ? [...parent.children].find((entry) =>
    entry.namespaceURI === parent.namespaceURI && positions.indexOf(entry.localName) > index) : undefined;
  if (name === "pPr" || name === "rPr") parent.prepend(node);
  else parent.insertBefore(node, after ?? null);
  return node;
}

function changeProperty(parent, name, value, previous) {
  if (value === previous) return;
  if (value === undefined) child(parent, name)?.remove();
  else wordAttr(ensure(parent, name), "val", typeof value === "boolean" ? Number(value) : value);
}

export function patchFormat(element, kind, original, current) {
  const before = original ?? {};
  const after = current ?? {};
  if (before === after) return;
  if (kind === "run" && (before.bold !== after.bold || before.italic !== after.italic)) {
    const properties = ensure(element, "rPr");
    changeProperty(properties, "b", after.bold, before.bold);
    changeProperty(properties, "i", after.italic, before.italic);
  }
  if (kind !== "paragraph") return;
  const toggles = { keepNext: "keepWithNext", keepLines: "keepLines", widowControl: "widowControl", pageBreakBefore: "pageBreakBefore" };
  if (before.style === after.style && Object.values(toggles).every((name) => before[name] === after[name]) &&
      before.numberingId === after.numberingId && before.numberingLevel === after.numberingLevel) return;
  const properties = ensure(element, "pPr");
  changeProperty(properties, "pStyle", after.style, before.style);
  for (const [name, key] of Object.entries(toggles)) changeProperty(properties, name, after[key], before[key]);
  if (before.numberingId !== after.numberingId || before.numberingLevel !== after.numberingLevel) {
    if (after.numberingId === undefined) child(properties, "numPr")?.remove();
    else {
      const numbering = ensure(properties, "numPr");
      changeProperty(numbering, "ilvl", after.numberingLevel, before.numberingLevel);
      changeProperty(numbering, "numId", after.numberingId, before.numberingId);
    }
  }
}

function append(parent, name, value) {
  const element = wordElement(parent, name, value);
  parent.append(element);
  return element;
}

function addHeading(root, model, id, level) {
  const style = append(root, "style");
  wordAttr(style, "styleId", id);
  wordAttr(style, "type", "paragraph");
  append(style, "name", `heading ${level}`);
  const defaultId = model.styles.defaultParagraph;
  if (defaultId) append(style, "basedOn", defaultId);
  append(style, "qFormat");
  const properties = append(style, "pPr");
  const spacing = append(properties, "spacing");
  wordAttr(spacing, "before", 200);
  wordAttr(spacing, "after", 80);
  append(properties, "outlineLvl", level - 1);
  const run = append(style, "rPr");
  append(run, "b");
  append(run, "sz", model.styles.definitions.get(id).run.sizeHalfPoints);
}

function addBullet(root, model) {
  const used = new Set([...root.children].filter((entry) => entry.localName === "abstractNum")
    .map((entry) => entry.getAttributeNS(root.namespaceURI, "abstractNumId")));
  let id = 0;
  while (used.has(String(id))) id += 1;
  const definition = wordElement(root, "abstractNum");
  root.insertBefore(definition, child(root, "num") ?? child(root, "numIdMac") ?? null);
  wordAttr(definition, "abstractNumId", id);
  append(definition, "multiLevelType", "singleLevel");
  const level = append(definition, "lvl");
  wordAttr(level, "ilvl", 0);
  append(level, "start", 1);
  append(level, "numFmt", "bullet");
  append(level, "lvlText", "•");
  append(level, "lvlJc", "left");
  const properties = append(level, "pPr");
  const indent = append(properties, "ind");
  wordAttr(indent, "left", 360);
  wordAttr(indent, "hanging", 270);
  const instance = wordElement(root, "num");
  root.insertBefore(instance, child(root, "numIdMac") ?? null);
  wordAttr(instance, "numId", model.generatedBullet);
  append(instance, "abstractNumId", id);
}

export function formatParts(model, namespace, alreadyPatched = []) {
  const headings = new Set(model.blocks.map((block) => block.format?.style).filter((id) => model.generatedHeadings.has(id)));
  const bullet = model.generatedBullet && model.blocks.some((block) => block.format?.numberingId === model.generatedBullet);
  const images = generatedImages(model.blocks);
  const addedComments = reviewAdditions(model.blocks);
  const settings = model.settingsEdits;
  const margins = marginParts(model);
  if (!headings.size && !bullet && !images.size && !addedComments.length && !settings) return [];

  const previous = new Map(alreadyPatched.map(({ path, bytes }) => [path, bytes]));
  const pkg = { readPart: (path, limit) => previous.get(path) ?? model.originalPackage.readPart(path, limit) };
  const relsPath = relationshipPart(model.mainPart);
  const parent = model.mainPart.slice(0, model.mainPart.lastIndexOf("/") + 1);
  const replacements = [];
  let relations;
  let types;

  const relationBase = namespace === WORD_STRICT ? "http://purl.oclc.org/ooxml/officeDocument/relationships/" :
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
  function relationshipRoot() {
    return relations ??= readXml(pkg, relsPath, false) ?? document.implementation.createDocument(RELS, "Relationships").documentElement;
  }

  function writeAuxiliary(parent, blocks, footnote = false) {
    for (const [index, block] of blocks.entries()) {
      const paragraph = append(parent, "p");
      if (footnote && index === 0) append(append(paragraph, "r"), "footnoteRef");
      for (const node of block.children) {
        if (node.kind === "field") {
          const field = append(paragraph, "fldSimple");
          wordAttr(field, "instr", node.instruction);
          append(append(field, "r"), "t").textContent = "1";
        } else {
          const run = append(paragraph, "r");
          for (const [index, part] of node.text.split("\t").entries()) {
            if (index) append(run, "tab");
            const text = append(run, "t");
            text.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
            text.textContent = part;
          }
        }
      }
    }
  }

  for (const margin of margins) {
    const rels = relationshipRoot();
    const relationship = rels.ownerDocument.createElementNS(RELS, "Relationship");
    relationship.setAttribute("Id", margin.id);
    relationship.setAttribute("Type", relationBase + margin.kind);
    relationship.setAttribute("Target", margin.path.slice(parent.length));
    rels.append(relationship);
    types ??= readXml(pkg, "[Content_Types].xml");
    const override = types.ownerDocument.createElementNS(TYPES, "Override");
    override.setAttribute("PartName", "/" + margin.path);
    override.setAttribute("ContentType", `application/vnd.openxmlformats-officedocument.wordprocessingml.${margin.kind}+xml`);
    types.append(override);
    const root = document.implementation.createDocument(namespace, margin.kind === "header" ? "w:hdr" : "w:ftr").documentElement;
    writeAuxiliary(root, margin.blocks);
    replacements.push({ path: margin.path, bytes: xmlBytes(root.ownerDocument) });
  }

  for (const image of images) {
    const root = relationshipRoot();
    const relation = root.ownerDocument.createElementNS(RELS, "Relationship");
    relation.setAttribute("Id", image.relationshipId);
    relation.setAttribute("Type", relationBase + "image");
    relation.setAttribute("Target", image.part.slice(parent.length));
    root.append(relation);
    types ??= readXml(pkg, "[Content_Types].xml");
    const existingType = [...types.children].find((entry) => entry.getAttribute("Extension") === image.extension);
    if (!existingType || existingType.getAttribute("ContentType") !== image.mediaType) {
      const contentType = types.ownerDocument.createElementNS(TYPES, "Override");
      contentType.setAttribute("PartName", "/" + image.part);
      contentType.setAttribute("ContentType", image.mediaType);
      types.append(contentType);
    }
    replacements.push({ path: image.part, bytes: image.bytes.slice() });
  }

  function part(kind, update) {
    const schema = commentSchemas[kind];
    let path = model.review.parts.get(kind) ?? relatedPath(model.mainPart, model.relationships, kind);
    let root = path && readXml(pkg, path, false);
    if (!root) {
      root = document.implementation.createDocument(schema?.namespace ?? namespace, schema?.root ?? `w:${kind}`).documentElement;
      if (!path) {
        let suffix = 0;
        let filename;
        do {
          filename = `editor-${kind}${suffix ? "-" + suffix : ""}.xml`;
          path = parent + filename;
          suffix += 1;
        } while (pkg.readPart(path));

        relationshipRoot();
        const relationship = relations.ownerDocument.createElementNS(RELS, "Relationship");
        const ids = new Set([...relations.children].map((entry) => entry.getAttribute("Id")));
        let id = 1;
        while (ids.has("rId" + id)) id += 1;
        relationship.setAttribute("Id", "rId" + id);
        relationship.setAttribute("Type", schema?.relation ?? relationBase + kind);
        relationship.setAttribute("Target", filename);
        relations.append(relationship);
      }

      types ??= readXml(pkg, "[Content_Types].xml");
      const partName = "/" + path;
      const override = [...types.children].find((entry) => entry.getAttribute("PartName") === partName) ??
        types.ownerDocument.createElementNS(TYPES, "Override");
      override.setAttribute("PartName", partName);
      override.setAttribute("ContentType", `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`);
      if (!override.parentNode) types.append(override);
    }
    update(root, model);
    replacements.push({ path, bytes: xmlBytes(root.ownerDocument) });
  }

  if (headings.size || settings?.styles.size) part("styles", (root) => {
    for (const id of headings) addHeading(root, model, id, model.generatedHeadings.get(id));
    for (const id of settings?.styles ?? []) {
      let style = [...root.children].find((entry) => entry.getAttributeNS(namespace, "styleId") === id);
      if (!style && model.generatedHeadings.has(id)) {
        addHeading(root, model, id, model.generatedHeadings.get(id));
        continue;
      }
      if (style) wordAttr(ensure(ensure(style, "rPr"), "sz"), "val", model.styles.definitions.get(id).run.sizeHalfPoints);
    }
  });
  if (bullet) part("numbering", addBullet);
  if (settings?.footnotes.size) part("footnotes", (root) => {
    for (const id of settings.footnotes) {
      const note = model.footnotes.get(id);
      if (!note) continue;
      const element = [...root.children].find((entry) => entry.getAttributeNS(namespace, "id") === id) ?? append(root, "footnote");
      wordAttr(element, "id", id);
      element.replaceChildren();
      writeAuxiliary(element, note.blocks, true);
    }
  });
  if (addedComments.length) {
    const parentIds = new Map([...model.review.comments.values(), ...addedComments].map((comment) =>
      [comment.id, comment.paragraphIds.at(-1) ?? (0x44000000 + Number(comment.id)).toString(16).toUpperCase().slice(-8)]));
    part("comments", (root) => {
      root.setAttributeNS(XMLNS, "xmlns:w14", COMMENT_PARAGRAPH);
      const ignorable = new Set((root.getAttributeNS(MARKUP_COMPATIBILITY, "Ignorable") ?? "").split(/\s+/u).filter(Boolean));
      ignorable.add("w14");
      root.setAttributeNS(MARKUP_COMPATIBILITY, "mc:Ignorable", [...ignorable].join(" "));
      const parents = new Set(addedComments.map((comment) => comment.parent).filter((id) => id !== undefined));
      for (const existing of root.children) {
        const id = existing.getAttributeNS(namespace, "id");
        if (!parents.has(id)) continue;
        const paragraph = [...existing.getElementsByTagNameNS(namespace, "p")].at(-1);
        if (paragraph && !paragraph.hasAttributeNS(COMMENT_PARAGRAPH, "paraId")) {
          paragraph.setAttributeNS(COMMENT_PARAGRAPH, "w14:paraId", parentIds.get(id));
        }
      }
      for (const comment of addedComments) {
        const entry = append(root, "comment");
        for (const name of ["id", "author", "date"]) wordAttr(entry, name, comment[name]);
        wordAttr(entry, "initials", Array.from(comment.author).slice(0, 2).join(""));
        const lines = comment.text.split("\n");
        for (const [index, line] of lines.entries()) {
          const paragraph = append(entry, "p");
          if (index === lines.length - 1) paragraph.setAttributeNS(COMMENT_PARAGRAPH, "w14:paraId", parentIds.get(comment.id));
          if (index === 0) append(append(paragraph, "r"), "annotationRef");
          const text = append(append(paragraph, "r"), "t");
          text.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
          text.textContent = line;
        }
      }
    });
    if (addedComments.some((comment) => comment.parent !== undefined)) part("commentsExtended", (root) => {
      const known = new Set([...root.children].map((entry) => entry.getAttributeNS(EXTENDED_COMMENT, "paraId")));
      for (const comment of addedComments) {
        const parent = parentIds.get(comment.parent);
        if (parent && !known.has(parent)) {
          const parentEntry = append(root, "commentEx");
          wordAttr(parentEntry, "paraId", parent);
          wordAttr(parentEntry, "done", "0");
          known.add(parent);
        }
        const id = parentIds.get(comment.id);
        if (known.has(id)) continue;
        const entry = append(root, "commentEx");
        wordAttr(entry, "paraId", id);
        wordAttr(entry, "done", "0");
        if (parent) wordAttr(entry, "paraIdParent", parent);
        known.add(id);
      }
    });
    const durable = new Map();
    part("commentsIds", (root) => {
      const used = new Set([...root.children].map((entry) => entry.getAttributeNS(root.namespaceURI, "durableId")));
      const participants = new Set(addedComments.flatMap((comment) => comment.parent === undefined ? [comment.id] : [comment.parent, comment.id]));
      for (const id of participants) {
        const paraId = parentIds.get(id);
        if ([...root.children].some((entry) => entry.getAttributeNS(root.namespaceURI, "paraId") === paraId)) continue;
        let number = 0x45000000 + Number(id);
        let assigned = number.toString(16).toUpperCase();
        while (used.has(assigned)) assigned = (++number).toString(16).toUpperCase();
        used.add(assigned);
        const entry = append(root, "commentId");
        wordAttr(entry, "paraId", paraId);
        wordAttr(entry, "durableId", assigned);
        durable.set(id, assigned);
      }
    });
    if (durable.size) part("commentsExtensible", (root) => {
      for (const [id, durableId] of durable) {
        const comment = addedComments.find((entry) => entry.id === id) ?? model.review.comments.get(id);
        const entry = append(root, "commentExtensible");
        wordAttr(entry, "durableId", durableId);
        if (comment?.date) wordAttr(entry, "dateUtc", comment.date);
      }
    });
  }
  if (relations) replacements.push({ path: relsPath, bytes: xmlBytes(relations.ownerDocument) });
  if (types) replacements.push({ path: "[Content_Types].xml", bytes: xmlBytes(types.ownerDocument) });
  return replacements;
}
