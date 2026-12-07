export function overlay(target, ...sources) {
  for (const source of sources) {
    for (const [key, value] of Object.entries(source ?? {})) {
      if (value !== undefined) target[key] = value;
    }
  }
  return target;
}

export function styleChain(styles, id) {
  const chain = [];
  const visited = new Set();
  while (id && !visited.has(id)) {
    visited.add(id);
    const style = styles.definitions.get(id);
    if (!style) break;
    chain.unshift(style);
    id = style.basedOn;
  }
  return chain;
}

export function paragraphStyle(model, block) {
  const styles = model.styles;
  const id = block.format.style ?? styles.defaultParagraph;
  const chain = styleChain(styles, id);
  return {
    properties: overlay({}, styles.paragraph, ...chain.map((style) => style.paragraph), block.format),
    run: overlay({}, styles.run, ...chain.map((style) => style.run)),
  };
}

export function runStyle(model, format, base) {
  return overlay({}, base, ...styleChain(model.styles, format.style).map((style) => style.run), format);
}

export function headingLevel(id, style) {
  if (style?.type !== "paragraph") return;
  const label = /^(?:heading|見出し)\s*([1-9])$/iu;
  const level = label.exec(id)?.[1] ?? label.exec(style.name)?.[1];
  if (level) return Number(level);
}

export function ensureHeading(model, level) {
  const { definitions, defaultParagraph } = model.styles;
  const existing = [...definitions].find(([id, style]) => headingLevel(id, style) === level);
  if (existing) return existing[0];
  let id = `Heading${level}`;
  while (definitions.has(id)) id += "_";
  definitions.set(id, {
    name: `見出し ${level}`, type: "paragraph", basedOn: defaultParagraph,
    paragraph: { before: "200", after: "80" },
    run: { bold: true, sizeHalfPoints: String(Math.max(22, 34 - 2 * level)) },
  });
  model.generatedHeadings.set(id, level);
  return id;
}

export function configureFormatting(model) {
  model.generatedHeadings = new Map();
  model.headingId = ensureHeading(model, 1);

  const bullet = [...model.numbering].find(([id, levels]) => id !== "0" && levels?.get("0") === "bullet");
  model.bulletId = bullet?.[0];
  if (!model.bulletId) {
    let id = 1;
    while (model.numbering.has(String(id))) id += 1;
    model.generatedBullet = model.bulletId = String(id);
    model.numbering.set(model.bulletId, new Map([["0", "bullet"]]));
  }
  return model;
}
