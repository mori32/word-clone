function attribute(element, name) {
  return [...element.attributes].find((item) => item.localName === name)?.value;
}

export function readReview(parts) {
  const comments = new Map();
  const idByParagraph = new Map();
  for (const comment of parts.get("comments")?.root.children ?? []) {
    if (comment.localName !== "comment") continue;
    const id = attribute(comment, "id");
    const paragraphIds = [...comment.getElementsByTagNameNS("*", "p")].map((node) => attribute(node, "paraId")).filter(Boolean);
    if (id === undefined) continue;
    const text = [...comment.getElementsByTagNameNS("*", "p")].map((paragraph) =>
      [...paragraph.getElementsByTagNameNS("*", "t")].map((node) => node.textContent).join("")).join("\n");
    comments.set(id, { id, paragraphIds, text, author: attribute(comment, "author") ?? "", date: attribute(comment, "date") });
    for (const paragraphId of paragraphIds) idByParagraph.set(paragraphId, id);
  }
  const parents = new Map();
  for (const entry of parts.get("commentsExtended")?.root.children ?? []) {
    const id = idByParagraph.get(attribute(entry, "paraId"));
    const parent = idByParagraph.get(attribute(entry, "paraIdParent"));
    if (id !== undefined && parent !== undefined && id !== parent) parents.set(id, parent);
  }
  return { comments, parents, parts: new Map([...parts].map(([name, { path }]) => [name, path])) };
}

export function visitReviewNodes(nodes, visit, length = () => 0, start = 0, run) {
  let position = start;
  for (const node of nodes) {
    if (node.kind === "review") visit(node, position, run);
    else if (node.children) position = visitReviewNodes(node.children, visit, length, position, node.kind === "run" ? node : run);
    else position += length(node);
  }
  return position;
}

function attachedComments(blocks) {
  const ids = new Set();
  visitReviewNodes(blocks, (node) => ids.add(node.commentId));
  return ids;
}

function includeReplies(ids, parents) {
  // Resolve chains in document order without assuming replies follow their parent.
  for (const id of parents.keys()) {
    const visited = new Set();
    for (let parent = parents.get(id); parent !== undefined && !visited.has(parent); parent = parents.get(parent)) {
      if (ids.has(parent)) { ids.add(id); break; }
      visited.add(parent);
    }
  }
  return ids;
}

export function removedReviewIds(model) {
  const before = attachedComments(model.originalBlocks);
  const after = attachedComments(model.blocks);
  return includeReplies(new Set([...before].filter((id) => !after.has(id))), model.review.parents);
}

export function commentsCovered(blocks, ranges, review, length) {
  if (!ranges.length || !(review?.comments.size || review?.authored)) return new Set();
  const coordinates = new Map();
  const anchors = new Map();
  let position = 0;
  for (const block of blocks) {
    coordinates.set(block.id, position);
    position = visitReviewNodes(block.children ?? [], (node, at) => {
      const current = anchors.get(node.commentId) ?? {};
      if (node.name === "commentRangeStart") current.start = at;
      if (node.name === "commentRangeEnd") current.end = at;
      anchors.set(node.commentId, current);
    }, length, position) + 1;
  }
  const contiguous = [];
  for (const { anchor, focus } of ranges) {
    const a = coordinates.get(anchor.blockId) + anchor.offset;
    const b = coordinates.get(focus.blockId) + focus.offset;
    const start = Math.min(a, b);
    const end = Math.max(a, b);
    const previous = contiguous.at(-1);
    if (previous && previous.end === start) previous.end = end;
    else if (start < end) contiguous.push({ start, end });
  }
  const removed = new Set();
  for (const [id, { start, end }] of anchors) {
    if (start < end && contiguous.some((range) => range.start <= start && range.end >= end)) removed.add(id);
  }
  return includeReplies(removed, review.parents);
}

export function reviewAdditions(blocks) {
  const additions = [];
  visitReviewNodes(blocks, (node) => {
    if (node.addedComment) additions.push(node.addedComment);
    if (node.addedReplies) additions.push(...node.addedReplies);
  });
  return additions;
}

export function reviewComments(model) {
  const removed = removedReviewIds(model);
  const original = [...model.review.comments.values()].filter((comment) => !removed.has(comment.id))
    .map((comment) => ({ ...comment, parent: model.review.parents.get(comment.id) }));
  return [...original, ...reviewAdditions(model.blocks)];
}

export function removeReviewMarkers(nodes, removed) {
  let changed = false;
  const updated = [];
  for (const node of nodes) {
    if (node.kind === "review" && removed.has(node.commentId)) { changed = true; continue; }
    const children = node.children && removeReviewMarkers(node.children, removed);
    if (children && children !== node.children) {
      changed = true;
      // Keep empty source runs so their formatting and OOXML source identity remain available.
      updated.push({ ...node, children });
    } else updated.push(node);
  }
  return changed ? updated : nodes;
}

export function patchReviewParts(model, readXml, xmlBytes) {
  if (!model.review?.comments.size) return [];
  const ids = removedReviewIds(model);
  if (!ids.size) return [];
  const paragraphs = new Set([...ids].flatMap((id) => model.review.comments.get(id)?.paragraphIds ?? []));
  const durableIds = new Set();
  const replacements = [];
  for (const name of ["comments", "commentsExtended", "commentsIds", "commentsExtensible"]) {
    const path = model.review.parts.get(name);
    if (!path) continue;
    const root = readXml(model.originalPackage, path);
    let changed = false;
    for (const item of [...root.children]) {
      const durableId = attribute(item, "durableId");
      const targeted = name === "comments" ? ids.has(attribute(item, "id")) :
        name === "commentsExtensible" ? durableIds.has(durableId) : paragraphs.has(attribute(item, "paraId"));
      if (!targeted) continue;
      if (name === "commentsIds" && durableId) durableIds.add(durableId);
      item.remove();
      changed = true;
    }
    if (changed) replacements.push({ path, bytes: xmlBytes(root.ownerDocument) });
  }
  return replacements;
}
