const segments = new Intl.Segmenter("ja", { granularity: "grapheme" });
const widthVariants = /[\u3000\uff00-\uffef]/u;
const wordCharacter = "[\\p{L}\\p{N}_]";
const quote = (value) => value.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");

function wildcardSource(pattern) {
  let source = "";
  for (let index = 0; index < pattern.length; index += 1) {
    const character = pattern[index];
    if (character === "\\") {
      if (++index >= pattern.length) throw new SyntaxError("Incomplete escape.");
      source += quote(pattern[index]);
    } else if (character === "[") {
      let group = "[";
      let closed = false;
      if (pattern[index + 1] === "!") { group += "^"; index += 1; }
      while (++index < pattern.length) {
        if (pattern[index] === "]") { closed = true; break; }
        if (pattern[index] === "\\") {
          if (++index >= pattern.length) break;
          group += `\\u${pattern.charCodeAt(index).toString(16).padStart(4, "0")}`;
        } else group += pattern[index] === "^" ? "\\^" : pattern[index];
      }
      if (!closed || group === "[" || group === "[^") throw new SyntaxError("Invalid character set.");
      source += group + "]";
    } else if (character === "{") {
      const repeat = /^\{\d+(?:,\d*)?\}/u.exec(pattern.slice(index))?.[0];
      if (!repeat) throw new SyntaxError("Invalid repetition.");
      source += repeat + "?";
      index += repeat.length - 1;
    } else if (character === "<") source += `(?<!${wordCharacter})(?=${wordCharacter})`;
    else if (character === ">") source += `(?<=${wordCharacter})(?!${wordCharacter})`;
    else if (character === "*") source += "[^\\r\\n]*?";
    else if (character === "?") source += "[^\\r\\n]";
    else if (character === "@") source += "+?";
    else if (character === "(" || character === ")") source += character;
    else source += quote(character);
  }
  return source;
}

function normalized(text, options) {
  if (!options.ignoreCase && !options.ignoreWidth) return { text, position: (offset) => offset, end: (offset) => offset };
  const starts = [];
  const ends = [];
  const pieces = [];
  for (const item of segments.segment(text)) {
    let piece = options.ignoreWidth && widthVariants.test(item.segment) ? item.segment.normalize("NFKC") : item.segment;
    if (options.ignoreCase) piece = piece.toLowerCase();
    pieces.push(piece);
    for (let index = 0; index < piece.length; index += 1) {
      starts.push(item.index);
      ends.push(item.index + item.segment.length);
    }
  }
  return { text: pieces.join(""), position: (index) => starts[index] ?? text.length, end: (index) => ends[index - 1] ?? 0 };
}

export function compileSearch(query, options = {}) {
  if (!query || /[\r\n]/u.test(query)) return;
  const needle = normalized(query, options).text;
  const pattern = options.wildcards ? new RegExp(wildcardSource(needle), "dgu") : undefined;
  return function* find(text) {
    const mapped = normalized(text, options);
    let lastEnd = -1;
    if (!pattern) {
      for (let at = mapped.text.indexOf(needle); at >= 0; at = mapped.text.indexOf(needle, at + needle.length)) {
        const start = mapped.position(at);
        const end = mapped.end(at + needle.length);
        if (start < lastEnd) continue;
        lastEnd = end;
        yield { start, end, original: text.slice(start, end) };
      }
      return;
    }
    for (const match of mapped.text.matchAll(pattern)) {
      if (!match[0]) continue;
      const start = mapped.position(match.index);
      const end = mapped.end(match.index + match[0].length);
      if (start < lastEnd) continue;
      lastEnd = end;
      const captures = match.indices.map((entry) => !entry || entry[0] === entry[1] ? "" : text.slice(mapped.position(entry[0]), mapped.end(entry[1])));
      const captureBounds = match.indices.map((entry) => entry && entry[0] !== entry[1] ?
        [mapped.position(entry[0]) - start, mapped.end(entry[1]) - start] : undefined);
      yield { start, end, original: captures[0], captures, captureBounds };
    }
  };
}

export function replacementText(value, match) {
  return replacementParts(value, match).map((part) => part.text).join("");
}

export function replacementParts(value, match) {
  if (!match.captures) return [{ text: value }];
  const parts = [];
  let start = 0;
  for (const token of value.matchAll(/\\([1-9]|\\)|\^&/gu)) {
    if (start < token.index) parts.push({ text: value.slice(start, token.index) });
    if (token[1] === "\\") parts.push({ text: "\\" });
    else {
      const index = token[0] === "^&" ? 0 : Number(token[1]);
      const text = match.captures[index];
      if (text) parts.push({ text, bounds: match.captureBounds[index] });
    }
    start = token.index + token[0].length;
  }
  if (start < value.length) parts.push({ text: value.slice(start) });
  return parts;
}
