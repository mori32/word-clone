const extensions = new Map([["image/png", "png"], ["image/jpeg", "jpg"], ["image/gif", "gif"],
  ["image/bmp", "bmp"], ["image/webp", "webp"]]);
const drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
const positioning = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const pictures = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

export async function pictureFromFile(model, file) {
  const extension = extensions.get(file.type);
  if (!extension || file.size > 128 * 1024 * 1024) throw new Error("Unsupported picture.");
  const bytes = new Uint8Array(await file.arrayBuffer());
  const hash = new Uint8Array(await crypto.subtle.digest("SHA-256", bytes)).toHex();
  const bitmap = await createImageBitmap(file);
  const width = bitmap.width;
  const height = bitmap.height;
  bitmap.close();
  const directory = model.mainPart.slice(0, model.mainPart.lastIndexOf("/") + 1);
  let part = `${directory}media/editor-${hash}.${extension}`;
  let id = `rIdEditorImage${hash.slice(0, 24)}`;
  while (model.relationships.some((entry) => entry.id === id)) id += "_";
  const same = [...model.imageSources.values()].find((image) => image.digest === hash);
  if (same) return { image: same, width, height, alternative: file.name, inline: true, gap: {} };
  for (let suffix = 1; model.originalPackage.readPart(part); suffix += 1) {
    part = `${directory}media/editor-${hash}-${suffix}.${extension}`;
  }
  const image = { part, extension, mediaType: file.type, bytes, relationshipId: id, digest: hash,
    createUrl() { return this.url ??= URL.createObjectURL(new Blob([this.bytes], { type: this.mediaType })); } };
  model.imageSources.set(part, image);
  return { image, width, height, alternative: file.name, inline: true, gap: {} };
}

export function generatedImages(blocks) {
  const used = new Set();
  function visit(nodes) {
    for (const node of nodes) {
      if (node.kind === "picture" && node.picture.image?.bytes) used.add(node.picture.image);
      if (node.children) visit(node.children);
    }
  }
  visit(blocks);
  return used;
}

function find(node, name) { return [...(node?.children ?? [])].find((child) => child.localName === name); }
function emu(px) { return String(Math.round(px * 9525)); }

export function patchPicture(element, current, original, nextShapeId) {
  const existing = find(element, "inline") ?? find(element, "anchor");
  const doc = element.ownerDocument;
  const ns = existing?.namespaceURI ?? positioning;
  const maker = (parent, space, name) => parent.appendChild(doc.createElementNS(space, name));
  const attributes = (node, values) => {
    for (const [name, value] of Object.entries(values)) node.setAttribute(name, String(value));
    return node;
  };
  const size = { cx: emu(current.width), cy: emu(current.height) };
  function graphic(frame) {
    const previous = find(existing, "graphic");
    if (previous) return frame.appendChild(previous.cloneNode(true));
    const graphic = maker(frame, drawing, "a:graphic");
    const data = attributes(maker(graphic, drawing, "a:graphicData"), { uri: pictures });
    const picture = maker(data, pictures, "pic:pic");
    const metadata = maker(picture, pictures, "pic:nvPicPr");
    attributes(maker(metadata, pictures, "pic:cNvPr"), { id: 0, name: current.alternative });
    maker(metadata, pictures, "pic:cNvPicPr");
    const source = maker(picture, pictures, "pic:blipFill");
    maker(source, drawing, "a:blip").setAttributeNS(relationships, "r:embed", current.image.relationshipId);
    maker(maker(source, drawing, "a:stretch"), drawing, "a:fillRect");
    const properties = maker(picture, pictures, "pic:spPr");
    const transform = maker(properties, drawing, "a:xfrm");
    attributes(maker(transform, drawing, "a:off"), { x: 0, y: 0 });
    maker(transform, drawing, "a:ext");
    maker(attributes(maker(properties, drawing, "a:prstGeom"), { prst: "rect" }), drawing, "a:avLst");
    return graphic;
  }
  const positionChange = !original || original.inline !== current.inline || original.wrap !== current.wrap ||
    original.x !== current.x || original.y !== current.y;
  let frame = existing;
  if (positionChange) {
    frame = doc.createElementNS(ns, current.inline ? "wp:inline" : "wp:anchor");
    for (const [side, letter] of [["top", "T"], ["right", "R"], ["bottom", "B"], ["left", "L"]]) {
      frame.setAttribute(`dist${letter}`, emu(current.gap[side] ?? 0));
    }
    if (!current.inline) {
      attributes(frame, { simplePos: 0, relativeHeight: 1, behindDoc: 0, locked: 0, layoutInCell: 1, allowOverlap: 1 });
      attributes(maker(frame, ns, "wp:simplePos"), { x: 0, y: 0 });
      const horizontal = attributes(maker(frame, ns, "wp:positionH"), { relativeFrom: current.relativeX ?? "margin" });
      const vertical = attributes(maker(frame, ns, "wp:positionV"), { relativeFrom: current.relativeY ?? "paragraph" });
      if (current.x === undefined) maker(horizontal, ns, "wp:align").textContent = current.side || "right";
      else maker(horizontal, ns, "wp:posOffset").textContent = emu(current.x);
      maker(vertical, ns, "wp:posOffset").textContent = emu(current.y ?? 0);
    }
    maker(frame, ns, "wp:extent");
    const effects = find(existing, "effectExtent");
    if (effects) frame.append(effects.cloneNode(true));
    if (!current.inline) {
      const wrap = ["wrapSquare", "wrapTopAndBottom", "wrapNone"].includes(current.wrap) ? current.wrap : "wrapSquare";
      const wrapElement = maker(frame, ns, `wp:${wrap}`);
      if (wrap === "wrapSquare") wrapElement.setAttribute("wrapText", "bothSides");
    }
    const existingProperties = find(existing, "docPr");
    if (existingProperties) frame.append(existingProperties.cloneNode(true));
    else attributes(maker(frame, ns, "wp:docPr"), { id: nextShapeId(), name: current.alternative });
    const locks = find(existing, "cNvGraphicFramePr");
    if (locks) frame.append(locks.cloneNode(true));
    graphic(frame);
    if (existing) existing.replaceWith(frame);
    else element.append(frame);
  }
  attributes(find(frame, "extent"), size);
  const transform = frame.getElementsByTagNameNS("*", "xfrm")[0];
  const internal = find(transform, "ext");
  if (internal) attributes(internal, size);
}
