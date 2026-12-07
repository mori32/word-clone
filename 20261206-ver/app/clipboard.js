const paragraphTags = /^(?:p|li|h[1-6])$/u;
const containers = new Set(["article", "aside", "blockquote", "div", "main", "section"]);
const ignored = new Set(["audio", "base", "button", "embed", "iframe", "img", "input", "link", "meta",
  "object", "script", "style", "svg", "table", "template", "title", "video"]);

function cssValue(css, property) {
  const match = new RegExp(`(?:^|;)\\s*${property}\\s*:\\s*([^;]+)`, "iu").exec(css);
  return match?.[1].trim().replace(/\s*!important$/iu, "");
}

function wordRules(root) {
  const rules = new Map();
  const bullets = new Set();
  for (const sheet of root.querySelectorAll("style")) {
    const text = sheet.textContent.replace(/\/\*[\s\S]*?\*\/|<!--|-->/gu, "");
    for (const [, selectors, css] of text.matchAll(/([^{}]+)\{([^{}]*)\}/gu)) {
      const list = /@list\s+(\w+):level(\d+)/iu.exec(selectors);
      if (list && /^bullet$/iu.test(cssValue(css, "mso-level-number-format"))) bullets.add(`${list[1]}:${list[2]}`);
      for (const item of selectors.split(",")) {
        const selector = item.trim().toLowerCase();
        if (/^(?:[a-z][a-z0-9]*)?\.[\w-]+$/u.test(selector)) rules.set(selector, css);
      }
    }
  }
  return { rules, bullets };
}

function stylesFor(element, rules) {
  const styles = [];
  for (const name of element.classList) {
    const key = `.${name.toLowerCase()}`;
    styles.push(rules.get(key), rules.get(element.localName + key));
  }
  styles.push(element.getAttribute("style"));
  return (property) => styles.reduce((value, css) => css ? cssValue(css, property) ?? value : value, undefined);
}

function paragraphStyleFor(element, style, list, bullets) {
  const outline = /^([1-9])$/u.exec(style("mso-outline-level"));
  const heading = outline?.[1] ?? /^h([1-6])$/u.exec(element.localName)?.[1] ??
    /(?:^|\s)(?:mso)?heading([1-9])(?:\s|$)/iu.exec(element.className)?.[1];
  const wordList = /\b(\w+)\s+level(\d+)\b/iu.exec(style("mso-list"));
  const marker = wordList && [...element.querySelectorAll("[style]")].find((node) =>
    /^ignore$/iu.test(cssValue(node.getAttribute("style"), "mso-list")));
  const bullet = element.localName === "li" && list || Boolean(wordList &&
    (bullets.has(`${wordList[1]}:${wordList[2]}`) || /^[•·▪●○◦■□●❖●\uf0b7\uf0a7\uf0d8\uf0fc]/u.test(marker?.textContent.trim() ?? "")));
  return { heading: heading ? Number(heading) : undefined, bullet, runs: [] };
}

function inlineStyleFor(tag, style, inherited) {
  const weight = style("font-weight")?.toLowerCase();
  const slant = style("font-style")?.toLowerCase();
  return {
    bold: weight && weight !== "inherit" ? ["bold", "bolder"].includes(weight) || Number(weight) >= 600 :
      tag === "b" || tag === "strong" || /^h[1-6]$/u.test(tag) || inherited.bold,
    italic: slant && slant !== "inherit" ? ["italic", "oblique"].includes(slant) :
      tag === "i" || tag === "em" || inherited.italic,
    pre: /^(?:pre|pre-wrap|break-spaces)$/iu.test(style("white-space")) || tag === "pre" || inherited.pre,
  };
}

export function readClipboardHtml(html) {
  // Template contents are inert. Only known text and formatting are read into the model.
  const template = document.createElement("template");
  template.innerHTML = html;
  const { rules, bullets } = wordRules(template.content);
  const paragraphs = [];
  let current;

  function endParagraph(allowEmpty = false) {
    if (!current) return;
    const last = current.runs.at(-1);
    if (last && !last.pre) last.text = last.text.replace(/ +$/u, "");
    if (last && !last.text) current.runs.pop();
    if (allowEmpty || current.runs.length) paragraphs.push(current);
    current = undefined;
  }

  function append(text, format) {
    if (!text) return;
    if (!format.pre) text = text.replace(/[\t\r\n\f ]+/gu, " ");
    const last = current?.runs.at(-1);
    if (!format.pre && (!last || /[ \n]$/u.test(last.text))) text = text.replace(/^ +/u, "");
    if (!text) return;
    current ??= { runs: [] };
    if (last && last.bold === format.bold && last.italic === format.italic && last.pre === format.pre) last.text += text;
    else current.runs.push({ ...format, text });
  }

  function walk(node, format, list = false) {
    if (node.nodeType === Node.TEXT_NODE) { append(node.data, format); return; }
    if (node.nodeType !== Node.ELEMENT_NODE || ignored.has(node.localName)) return;
    const tag = node.localName;
    const style = stylesFor(node, rules);
    if (/^ignore$/iu.test(style("mso-list")) || /^none$/iu.test(style("display"))) return;
    const inline = inlineStyleFor(tag, style, format);
    if (tag === "br") {
      append("\n", { ...inline, pre: true });
      return;
    }
    const paragraph = paragraphTags.test(tag);
    const group = containers.has(tag) || tag === "ul" || tag === "ol";
    if (paragraph || group) endParagraph();
    if (paragraph) current = paragraphStyleFor(node, style, list, bullets);
    const itemsAreBullets = tag === "ul" || (tag !== "ol" && list);
    for (const child of node.childNodes) walk(child, inline, itemsAreBullets);
    if (paragraph || group) endParagraph(paragraph);
  }

  for (const child of template.content.childNodes) walk(child, { bold: false, italic: false, pre: false });
  endParagraph();
  return paragraphs.some(({ runs }) => runs.some(({ text }) => text.trim())) ? paragraphs : [];
}

export function writeClipboardHtml(paragraphs) {
  const body = document.createElement("div");
  let list;
  for (const { heading, bullet, runs } of paragraphs) {
    const paragraph = document.createElement(bullet ? "li" : heading ? `h${Math.min(heading, 6)}` : "p");
    if (heading > 6) paragraph.setAttribute("style", `mso-outline-level:${heading}`);
    for (const { text, bold, italic } of runs) {
      const run = document.createElement("span");
      if (!bold) run.style.fontWeight = "normal";
      if (text.includes("\t") || /(?:^ | {2}| $)/u.test(text)) run.style.whiteSpace = "pre-wrap";
      const target = bold ? run.appendChild(document.createElement("b")) : run;
      const styled = italic ? target.appendChild(document.createElement("i")) : target;
      for (const [index, piece] of text.split("\n").entries()) {
        if (index) styled.append(document.createElement("br"));
        styled.append(piece);
      }
      paragraph.append(run);
    }
    if (bullet) {
      if (!list) list = body.appendChild(document.createElement("ul"));
      list.append(paragraph);
    } else {
      list = undefined;
      body.append(paragraph);
    }
  }
  return body.innerHTML;
}
