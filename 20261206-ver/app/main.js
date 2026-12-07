import { readDocx } from "./docx.js";
import { createDocument } from "./new-document.js";
import { pictureFromFile } from "./picture.js";
import { createPreview } from "./preview.js";
import { createRibbon } from "./ribbon.js";
import { downloadDocx, writeDocx } from "./save-docx.js";
import { createSearchPanel } from "./search.js";
import { createSettingsPanel } from "./settings-panel.js";

const workspace = document.querySelector("main");
const status = workspace.querySelector('[role="status"]');
const paper = workspace.querySelector(".paper");
const openButton = document.querySelector("#open-document");
const newButton = document.querySelector("#new-document");
const saveButton = document.querySelector("#save-document");
const fileInput = document.querySelector("#document-file");
const documentName = document.querySelector("#document-name");
const ribbonRoot = document.querySelector("#ribbon");
const ribbon = createRibbon(ribbonRoot);
const editButtons = ribbonRoot.querySelectorAll("[data-edit]");
const fileActions = [...ribbonRoot.querySelectorAll("[data-file-action]")].map((button) =>
  [button, document.getElementById(button.dataset.fileAction)]);
const tableButtons = ribbonRoot.querySelectorAll("[data-table-command]");
const styleSelect = document.querySelector("#paragraph-style");
const nameDialog = document.querySelector("#name-dialog");
const newName = document.querySelector("#new-name");
const unsavedDialog = document.querySelector("#unsaved-dialog");
const tableDialog = document.querySelector("#table-dialog");
const cellDialog = document.querySelector("#cell-dialog");
const insertPicture = document.querySelector("#insert-picture");
const sizePicture = document.querySelector("#size-picture");
const removePicture = document.querySelector("#remove-picture");
const pictureFile = document.querySelector("#picture-file");
const pictureDialog = document.querySelector("#picture-dialog");
const pictureWrap = document.querySelector("#picture-wrap");
const reviewButton = document.querySelector("#open-review");
const reviewPanel = document.querySelector("#review-panel");
const reviewAuthor = document.querySelector("#review-author");
const reviewTrack = document.querySelector("#review-track");
const addComment = document.querySelector("#add-comment");
const commentDialog = document.querySelector("#comment-dialog");
const authorSetting = "word-clone-review-author";
try { reviewAuthor.value = localStorage.getItem(authorSetting) ?? ""; } catch { /* Storage can be disabled. */ }
let editState = {};
let currentDocument;
let preview;
let loading = false;
let saving = false;
let switching = false;
let savedBlocks;
let unsaved = false;
const search = createSearchPanel({
  find: (query, options) => preview.find(query, options),
  reveal: (match, scroll) => preview.setSearchMatch(match, scroll),
  replace: (query, value, match, options) => preview.replaceMatches(query, value, match, options),
  perform: (command) => preview.perform(command),
});
const settingsPanel = createSettingsPanel({ choose, state: () => preview.settingsState(),
  apply: (command, value) => preview.settingsCommand(command, value) });

function updateControls() {
  const busy = loading || saving || switching;
  openButton.disabled = busy || !preview;
  newButton.disabled = busy || !preview;
  fileInput.disabled = busy;
  saveButton.disabled = busy || !currentDocument;
  for (const [button, action] of fileActions) button.disabled = action.disabled;
  const editable = editState.enabled && !busy;
  search.enable(editable);
  for (const button of editButtons) {
    const command = button.dataset.edit;
    const possible = command === "undo" ? editState.canUndo : command === "redo" ? editState.canRedo :
      ["bold", "italic"].includes(command) ? editState.hasText : editState.hasSelection;
    button.disabled = !(editable && possible);
  }
  styleSelect.disabled = !(editable && editState.hasSelection);
  if (editState.style && ![...styleSelect.options].some((option) => option.value === editState.style)) {
    const style = currentDocument?.styles.definitions.get(editState.style);
    if (style) styleSelect.add(new Option(style.name, editState.style));
  }
  styleSelect.value = editState.style ?? "";
  const table = editState.table;
  for (const button of tableButtons) {
    const command = button.dataset.tableCommand;
    let available = command === "insert" ? editState.hasSelection : Boolean(table);
    if (command === "cell") available = table?.editable;
    if (command === "row-remove") available = table?.rows > 1;
    if (command === "column-remove") available = table?.columns > 1;
    button.disabled = !(editable && available);
    if (command === "repeat" || command === "split") {
      button.setAttribute("aria-pressed", String(Boolean(command === "repeat" ? table?.repeat : table?.keepTogether)));
    }
  }
  insertPicture.disabled = !editable;
  for (const control of [sizePicture, removePicture, pictureWrap]) control.disabled = !editable || !editState.picture;
  if (editState.picture) pictureWrap.value = editState.picture.inline ? "inline" : editState.picture.wrap ?? "wrapNone";
  ribbon.context(editState.picture ? "picture" : table ? "table" : undefined);
  reviewButton.disabled = !editable;
  settingsPanel.enable(editable);
  reviewTrack.disabled = !editable || !reviewAuthor.value.trim();
  addComment.disabled = reviewTrack.disabled || !editState.hasText;
  for (const button of reviewPanel.querySelectorAll("#review-records button")) button.disabled = reviewTrack.disabled;
}

function warnBeforeUnload(event) {
  event.preventDefault();
  event.returnValue = "";
}

function updateUnsaved() {
  const blocks = currentDocument?.blocks;
  const changed = Boolean(blocks && (!savedBlocks || blocks.length !== savedBlocks.length ||
    blocks.some((block, index) => block !== savedBlocks[index])));
  if (changed === unsaved) return;
  unsaved = changed;
  workspace.dataset.unsaved = String(unsaved);
  if (unsaved) window.addEventListener("beforeunload", warnBeforeUnload);
  else window.removeEventListener("beforeunload", warnBeforeUnload);
}

function choose(dialog) {
  dialog.returnValue = "cancel";
  dialog.showModal();
  return new Promise((resolve) => dialog.addEventListener("close", () => resolve(dialog.returnValue), { once: true }));
}

function refreshReview() {
  if (reviewPanel.hidden) return;
  const state = preview.reviewState();
  const records = document.querySelector("#review-records");
  records.replaceChildren();
  if (!state) return;
  reviewTrack.checked = state.tracking;
  function record(label, info, reply = false) {
    const item = records.appendChild(document.createElement("li"));
    if (reply) item.dataset.reply = "true";
    item.append(label, ` ${info.author || "作成者不明"}　${info.text}`);
    return item;
  }
  function button(item, name, command, id) {
    const control = item.appendChild(document.createElement("button"));
    control.type = "button";
    control.textContent = name;
    control.disabled = reviewTrack.disabled;
    control.addEventListener("click", () => command === "reply" ? askComment(command, id) : preview.reviewCommand(command, { id }));
  }
  const replies = new Map();
  for (const comment of state.comments) {
    if (comment.parent === undefined) continue;
    const peers = replies.get(comment.parent) ?? [];
    peers.push(comment);
    replies.set(comment.parent, peers);
  }
  for (const comment of state.comments) {
    if (comment.parent !== undefined) continue;
    const item = record("コメント", comment);
    button(item, "返信", "reply", comment.id);
    for (const reply of replies.get(comment.id) ?? []) record("返信", reply, true);
  }
  for (const change of state.revisions) {
    const item = record(change.type === "ins" ? "挿入" : "削除", change);
    button(item, "承認", "accept", change.id);
    button(item, "却下", "reject", change.id);
  }
}

async function askComment(command, id) {
  const box = commentDialog.querySelector("#comment-text");
  box.value = "";
  commentDialog.querySelector("#comment-title").textContent = command === "reply" ? "コメントに返信" : "コメントを追加";
  if (await choose(commentDialog) !== "apply") return;
  preview.reviewCommand(command, command === "reply" ? { text: box.value, id } : box.value);
}

reviewButton.addEventListener("click", () => {
  reviewPanel.hidden = !reviewPanel.hidden;
  reviewButton.setAttribute("aria-expanded", String(!reviewPanel.hidden));
  refreshReview();
});
reviewAuthor.addEventListener("input", () => {
  const name = reviewAuthor.value.trim();
  try { localStorage.setItem(authorSetting, name); } catch { /* Storage can be disabled. */ }
  preview.reviewCommand("author", name);
  if (!name) { reviewTrack.checked = false; preview.reviewCommand("track", false); }
  updateControls();
});
reviewTrack.addEventListener("change", () => preview.reviewCommand("track", reviewTrack.checked));
addComment.addEventListener("pointerdown", (event) => { if (event.button === 0) event.preventDefault(); });
addComment.addEventListener("click", () => askComment("add"));

function loadStyles(model) {
  styleSelect.replaceChildren(new Option("既定", ""));
  for (const [id, style] of model.styles.definitions) {
    if (style.type === "paragraph") styleSelect.add(new Option(style.name, id));
  }
}

for (const [button, action] of fileActions) button.addEventListener("click", () => action.click());
ribbonRoot.addEventListener("click", (event) => {
  const button = event.target.closest("button[data-edit]");
  if (button && !button.disabled) preview.perform(button.dataset.edit);
});
styleSelect.addEventListener("change", () => preview.perform("style", styleSelect.value));

ribbonRoot.addEventListener("click", async (event) => {
  const button = event.target.closest("button[data-table-command]");
  if (!button || button.disabled) return;
  const command = button.dataset.tableCommand;
  if (command === "insert") {
    if (await choose(tableDialog) === "insert") preview.tableCommand(command, {
      rows: tableDialog.querySelector("#table-rows").valueAsNumber,
      columns: tableDialog.querySelector("#table-columns").valueAsNumber,
    });
  } else if (command === "cell") {
    const field = cellDialog.querySelector("#cell-text");
    field.value = editState.table.text;
    if (await choose(cellDialog) === "apply") preview.tableCommand(command, field.value);
  } else preview.tableCommand(command);
});

insertPicture.addEventListener("click", () => pictureFile.click());
removePicture.addEventListener("click", () => preview.pictureCommand("remove"));
pictureFile.addEventListener("change", async () => {
  const file = pictureFile.files[0];
  pictureFile.value = "";
  const document = currentDocument;
  if (!file || !document || switching || saving) return;
  try {
    const picture = await pictureFromFile(document, file);
    if (document === currentDocument && !switching && !saving) preview.pictureCommand("insert", picture);
  } catch (error) {
    status.textContent = "画像を読み込めませんでした。ファイルを確認してください。";
    status.hidden = false;
    console.error(error);
  }
});
sizePicture.addEventListener("click", async () => {
  const width = pictureDialog.querySelector("#picture-width");
  const height = pictureDialog.querySelector("#picture-height");
  width.value = editState.picture.width;
  height.value = editState.picture.height;
  if (await choose(pictureDialog) === "apply") preview.pictureCommand("size", { width: width.valueAsNumber, height: height.valueAsNumber });
});
pictureWrap.addEventListener("change", () => preview.pictureCommand("wrap", {
  inline: pictureWrap.value === "inline", wrap: pictureWrap.value === "inline" ? undefined : pictureWrap.value,
}));

openButton.addEventListener("click", () => fileInput.click());
fileInput.addEventListener("change", () => {
  const file = fileInput.files[0];
  fileInput.value = "";
  if (file) switchDocument(() => readDocx(file));
});
newName.addEventListener("input", () => {
  const valid = newName.value.trim() && !/[<>:"/\\|?*]/u.test(newName.value);
  newName.setCustomValidity(valid ? "" : "文書名を入力してください。ファイル名に使えない文字は削除してください。");
});
newButton.addEventListener("click", async () => {
  if (loading || saving || switching || nameDialog.open) return;
  newName.value = "無題";
  newName.setCustomValidity("");
  const pending = choose(nameDialog);
  newName.focus();
  newName.select();
  if (await pending === "create") switchDocument(() => createDocument(newName.value.trim()), true);
});

async function switchDocument(load, isNew = false) {
  if (loading || saving || switching) return;
  switching = true;
  updateControls();
  let locked = false;
  let selection;
  try {
    if (unsaved) {
      document.querySelector("#unsaved-message").textContent = `「${currentDocument.name}」の変更をどうしますか？`;
      const choice = await choose(unsavedDialog);
      if (choice === "cancel" || (choice === "save" && !await saveCurrent())) return;
    }
    loading = true;
    if (currentDocument) { selection = preview.lockEditing(); locked = true; }
    status.textContent = isNew ? "文書を作成中…" : "文書を読み込み中…";
    status.hidden = false;
    currentDocument = await load();
    savedBlocks = isNew ? undefined : currentDocument.blocks.slice();
    updateUnsaved();
    documentName.textContent = currentDocument.name;
    documentName.title = currentDocument.name;
    documentName.hidden = false;
    status.hidden = true;
    loadStyles(currentDocument);
    search.reset();
    preview.open(currentDocument);
    preview.reviewCommand("author", reviewAuthor.value.trim());
    refreshReview();
    locked = false;
    workspace.dataset.saveState = "idle";
  } catch (error) {
    status.textContent = isNew ? "文書を作成できませんでした。もう一度お試しください。" :
      "DOCXを読み込めませんでした。ファイルを確認してください。";
    console.error(error);
  } finally {
    if (locked) preview.unlockEditing(selection);
    loading = false;
    switching = false;
    updateControls();
  }
}

saveButton.addEventListener("click", () => { if (!switching) saveCurrent(); });

async function saveCurrent() {
  if (!currentDocument || saving || loading) return false;
  saving = true;
  let selection;
  try {
    selection = preview.lockEditing();
    updateControls();
    workspace.dataset.saveState = "saving";
    status.textContent = "保存中…";
    status.hidden = false;
    const archive = await writeDocx(currentDocument);
    downloadDocx(archive, currentDocument.name);
    savedBlocks = currentDocument.blocks.slice();
    updateUnsaved();
    workspace.dataset.saveState = "complete";
    status.textContent = "ダウンロードを開始しました。";
    return true;
  } catch (error) {
    workspace.dataset.saveState = "error";
    status.textContent = "DOCXを保存できませんでした。もう一度保存してください。";
    status.hidden = false;
    console.error(error);
    return false;
  } finally {
    preview.unlockEditing(selection);
    saving = false;
    updateControls();
  }
}

function startLayoutWorker() {
  return new Promise((resolve, reject) => {
    const worker = new Worker(new URL("./worker.js", import.meta.url), { type: "module" });
    const listeners = new AbortController();
    const options = { signal: listeners.signal };
    const timeout = setTimeout(() => fail("Layout Worker timed out."), 15_000);

    function fail(message) {
      clearTimeout(timeout);
      listeners.abort();
      worker.terminate();
      reject(new Error(message));
    }

    worker.addEventListener("error", (event) => fail(event.message || "Layout Worker failed."), options);
    worker.addEventListener("messageerror", () => fail("Invalid layout Worker message."), options);
    worker.addEventListener("message", ({ data }) => {
      if (data?.type === "error") {
        fail(data.message);
      } else if (data?.type === "ready" && data.version === 6) {
        clearTimeout(timeout);
        listeners.abort();
        resolve(worker);
      } else {
        fail("Unsupported layout interface.");
      }
    }, options);
    worker.postMessage({ type: "initialize" });
  });
}

try {
  const worker = await startLayoutWorker();
  preview = createPreview(worker, workspace.querySelector("#pages"), workspace.querySelector("#layout-status"), {
    onControls(state) {
      editState = state;
      updateControls();
    },
    onDocumentChange(change) {
      search.refresh(change);
      updateUnsaved();
      refreshReview();
    },
    keepSearchFocus: search.retainsFocus,
  });
  workspace.dataset.state = "ready";
  paper.hidden = false;
  updateControls();
  status.hidden = true;
  console.info("文書エディターを起動しました");
  if ("serviceWorker" in navigator) {
    navigator.serviceWorker.register("./service-worker.js").catch((error) => console.warn(error));
  }
} catch (error) {
  workspace.dataset.state = "error";
  status.textContent = "文書エディターを起動できませんでした。ページを再読み込みしてください。";
  console.error(error);
}
