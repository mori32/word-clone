import { replacementText } from "./search-pattern.js";

export function createSearchPanel({ find, reveal, replace, perform }) {
  const panel = document.querySelector("#search-panel");
  const openFind = document.querySelector("#open-find");
  const openReplace = document.querySelector("#open-replace");
  const queryInput = panel.querySelector("#search-query");
  const previousButton = panel.querySelector("#search-previous");
  const nextButton = panel.querySelector("#search-next");
  const replaceFields = panel.querySelector("#replace-fields");
  const replaceInput = panel.querySelector("#replace-value");
  const replaceButton = panel.querySelector("#replace-current");
  const replaceAllButton = panel.querySelector("#replace-all");
  const count = panel.querySelector("#search-count");
  const notice = panel.querySelector("#replace-count");
  const optionsPanel = panel.querySelector("#search-options");
  const ignoreCase = panel.querySelector("#search-ignore-case");
  const ignoreWidth = panel.querySelector("#search-ignore-width");
  const wildcards = panel.querySelector("#search-wildcards");
  let query = "";
  let matches = [];
  let current = 0;
  let enabled = false;
  let opener;
  let invalid = false;

  function options() { return { ignoreCase: ignoreCase.checked, ignoreWidth: ignoreWidth.checked, wildcards: wildcards.checked }; }

  function updateButtons() {
    openFind.disabled = openReplace.disabled = !enabled;
    previousButton.disabled = nextButton.disabled = !matches.length;
    const changes = (match) => match && replacementText(replaceInput.value, match) !== match.original;
    replaceButton.disabled = !enabled || !changes(matches[current]);
    replaceAllButton.disabled = !enabled || !matches.some(changes);
  }

  function display(scroll) {
    count.textContent = invalid ? "検索パターンを確認してください" : !query ? "" : matches.length ? `${current + 1} / ${matches.length} 件` : "0 件";
    reveal(matches[current], scroll);
    updateButtons();
  }

  function refresh({ reset = false, scroll = false, after, count: replaced } = {}) {
    if (panel.hidden) return;
    const previous = matches[current];
    invalid = false;
    try { matches = find(query, options()); }
    catch (error) {
      if (!(error instanceof SyntaxError)) throw error;
      matches = [];
      invalid = true;
    }
    if (after) {
      const index = matches.findIndex((match) => match.index > after.index ||
        (match.index === after.index && follows(match, after)));
      current = Math.max(index, 0);
    } else if (reset || !previous) {
      current = 0;
    } else {
      const index = matches.findIndex((match) => match.blockId === previous.blockId && match.start === previous.start &&
        match.table?.row === previous.table?.row && match.table?.column === previous.table?.column);
      current = index >= 0 ? index : Math.min(current, Math.max(0, matches.length - 1));
    }
    notice.textContent = replaced ? `${replaced}件を置換しました` : "";
    display(scroll || Boolean(after));
  }

  function follows(match, after) {
    if (!match.table || !after.table) return match.start >= after.start;
    if (match.table.row !== after.table.row) return match.table.row > after.table.row;
    if (match.table.column !== after.table.column) return match.table.column > after.table.column;
    return match.start >= after.start;
  }

  function readQuery() {
    if (queryInput.value === query) return;
    query = queryInput.value;
    refresh({ reset: true, scroll: true });
  }

  function step(direction) {
    if (!matches.length) return;
    current = (current + direction + matches.length) % matches.length;
    display(true);
  }

  function open(withReplacement) {
    if (!enabled) return;
    if (panel.hidden) opener = document.activeElement;
    panel.hidden = false;
    replaceFields.hidden = !withReplacement;
    queryInput.focus({ preventScroll: true });
    queryInput.select();
    refresh({ scroll: true });
  }

  function close(restoreFocus = true) {
    if (panel.hidden) return;
    panel.hidden = true;
    reveal(undefined, false);
    if (restoreFocus) (opener?.isConnected && opener !== document.body ? opener : openFind).focus({ preventScroll: true });
    opener = undefined;
  }

  function replaceMatch(all = false) {
    if ((all ? replaceAllButton : replaceButton).disabled) return;
    replace(query, replaceInput.value, all ? undefined : matches[current], options());
  }

  openFind.addEventListener("click", () => open(false));
  openReplace.addEventListener("click", () => open(true));
  panel.querySelector("#search-close").addEventListener("click", () => close());
  queryInput.addEventListener("input", (event) => { if (!event.isComposing) readQuery(); });
  queryInput.addEventListener("compositionend", readQuery);
  replaceInput.addEventListener("input", updateButtons);
  optionsPanel.addEventListener("change", () => refresh({ reset: true, scroll: true }));
  previousButton.addEventListener("click", () => step(-1));
  nextButton.addEventListener("click", () => step(1));
  replaceButton.addEventListener("click", () => replaceMatch());
  replaceAllButton.addEventListener("click", () => replaceMatch(true));

  document.addEventListener("keydown", (event) => {
    if (event.isComposing || event.keyCode === 229) return;
    const key = event.key.toLowerCase();
    const shortcut = (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey;
    if (enabled && shortcut && (key === "f" || key === "h")) {
      event.preventDefault();
      open(key === "h");
    } else if (!panel.hidden && key === "escape" && panel.contains(event.target)) {
      event.preventDefault();
      close();
    } else if (key === "enter" && event.target === queryInput) {
      event.preventDefault();
      step(event.shiftKey ? -1 : 1);
    } else if (key === "enter" && event.target === replaceInput) {
      event.preventDefault();
      replaceMatch();
    } else if (!panel.hidden && (panel.contains(event.target) || event.target === document.body) &&
        !event.target.matches("input") && (event.ctrlKey || event.metaKey) && !event.altKey && ["z", "y"].includes(key)) {
      event.preventDefault();
      perform(key === "y" || event.shiftKey ? "redo" : "undo");
    }
  });

  return {
    refresh,
    retainsFocus: () => !panel.hidden && (panel.contains(document.activeElement) || document.activeElement === document.body),
    enable(value) { enabled = value; updateButtons(); },
    reset() {
      close(false);
      query = queryInput.value = replaceInput.value = "";
      current = 0;
      matches = [];
      updateButtons();
    },
  };
}
