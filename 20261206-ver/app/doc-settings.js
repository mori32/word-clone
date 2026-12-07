const fieldToken = /(\{(?:PAGE|NUMPAGES)\})/gu;

export function auxiliaryBlocks(text) {
  return text.split("\n").map((line) => ({ kind: "paragraph", format: {}, children: line.split(fieldToken).filter(Boolean).map((part) =>
    /^\{(?:PAGE|NUMPAGES)\}$/u.test(part) ? { kind: "field", instruction: part.slice(1, -1), children: [] } : { kind: "text", text: part }) }));
}

export function auxiliaryText(blocks) {
  return (blocks ?? []).filter(({ kind }) => kind === "paragraph").map((block) => {
    let complex;
    function flatten(nodes) {
      let text = "";
      for (const node of nodes) {
        if (node.kind === "fieldMark") {
          if (node.marker === "begin") complex = { instruction: "", resolved: false };
          else if (node.marker === "separate" && complex) {
            complex.resolved = true;
            const field = /^\s*(PAGE|NUMPAGES)\b/iu.exec(complex.instruction)?.[1];
            if (field) { text += `{${field.toUpperCase()}}`; complex.ignore = true; }
          } else if (node.marker === "end") complex = undefined;
        } else if (node.kind === "fieldInstruction" && complex) complex.instruction += node.text;
        else if (node.kind === "field") {
          const field = /^\s*(PAGE|NUMPAGES)\b/iu.exec(node.instruction)?.[1];
          text += field ? `{${field.toUpperCase()}}` : flatten(node.children);
        } else if (node.children) text += flatten(node.children);
        else if (!complex || (complex.resolved && !complex.ignore)) {
          if (node.kind === "text") text += node.text;
          if (node.kind === "tab") text += "\t";
          if (node.kind === "break") text += "\n";
        }
      }
      return text;
    }
    return flatten(block.children);
  }).join("\n");
}

export function marginParts(model) {
  const parent = model.mainPart.slice(0, model.mainPart.lastIndexOf("/") + 1);
  const parts = [];
  for (const [key, text] of model.settingsEdits?.margins ?? []) {
    const [index, kind] = key.split(":");
    let stem = `editor-${kind}-${Number(index) + 1}`;
    while (model.originalPackage.readPart(`${parent}${stem}.xml`)) stem += "-new";
    const path = `${parent}${stem}.xml`;
    let id = `rIdEditor${kind}${index}`;
    while (model.relationships.some((relation) => relation.id === id)) id += "_";
    parts.push({ index: Number(index), kind, path, id, blocks: auxiliaryBlocks(text) });
  }
  return parts;
}
