const dimensions = ["width", "height", "top", "right", "bottom", "left"];
const defaults = { width: 595.3, height: 841.9, top: 72, right: 72, bottom: 72, left: 72 };
const paragraphOptions = ["pageBreakBefore", "keepWithNext", "keepLines", "widowControl"];

export function createSettingsPanel({ choose, state, apply }) {
  const triggers = document.querySelectorAll("#ribbon [data-settings]");
  const dialog = document.querySelector("#settings-dialog");
  const sections = dialog.querySelector("#settings-section");
  const styles = dialog.querySelector("#settings-style");
  const notes = dialog.querySelector("#settings-note");
  const fontSize = dialog.querySelector("#settings-font-size");
  const body = dialog.querySelector("#settings-note-text");
  const groups = [...dialog.querySelectorAll("[data-settings-group]")];
  const title = dialog.querySelector("#settings-title");
  let settings;

  function fields() {
    const section = settings.sections[Number(sections.value)];
    for (const dimension of dimensions) {
      const input = dialog.querySelector(`[data-section="${dimension}"]`);
      input.value = section[dimension] == null ? defaults[dimension] : Number(section[dimension]) / 20;
    }
    for (const name of ["header", "footer"]) dialog.querySelector(`#settings-${name}`).value = section[`${name}Text`];
  }

  sections.addEventListener("change", fields);
  styles.addEventListener("change", () => { fontSize.value = settings.styles.find(({ id }) => id === styles.value)?.points ?? 12; });
  notes.addEventListener("change", () => { body.value = settings.footnotes.find(({ id }) => id === notes.value)?.text ?? ""; });
  async function open(event) {
    const group = event.currentTarget.dataset.settings;
    for (const fieldset of groups) fieldset.hidden = group !== "all" && !fieldset.dataset.settingsGroup.split(" ").includes(group);
    title.textContent = group === "all" ? "文書設定" : groups.find((fieldset) => !fieldset.hidden).querySelector("legend").textContent;
    settings = state();
    sections.replaceChildren(...settings.sections.map((_, index) => new Option(`セクション ${index + 1}`, String(index))));
    sections.value = String(settings.section);
    fields();
    styles.replaceChildren(...settings.styles.map(({ id, name }) => new Option(name, id)));
    if (settings.style) styles.value = settings.style;
    styles.dispatchEvent(new Event("change"));
    notes.replaceChildren(new Option("新しい脚注", ""), ...settings.footnotes.map(({ id, label }) => new Option(`脚注 ${label}`, id)));
    body.value = "";
    for (const name of paragraphOptions) dialog.querySelector(`[data-paragraph="${name}"]`).checked = Boolean(settings.paragraph[name]);
    const action = await choose(dialog);
    const index = Number(sections.value);
    if (action === "style" && fontSize.checkValidity()) apply(action, { id: styles.value, points: fontSize.valueAsNumber });
    if (action === "section") {
      const inputs = dimensions.map((name) => dialog.querySelector(`[data-section="${name}"]`));
      if (inputs.every((input) => input.checkValidity())) {
        apply(action, { index, ...Object.fromEntries(inputs.map((input) => [input.dataset.section, input.valueAsNumber])) });
      }
    }
    if (action === "paragraph") apply(action, Object.fromEntries(paragraphOptions.map((name) =>
      [name, dialog.querySelector(`[data-paragraph="${name}"]`).checked])));
    if (action === "header" || action === "footer") apply(action, { index, text: dialog.querySelector(`#settings-${action}`).value });
    if (action === "note" && body.value.trim()) apply(notes.value ? "note-edit" : "note-add", { id: notes.value, text: body.value });
  }
  for (const trigger of triggers) trigger.addEventListener("click", open);
  return { enable(value) { for (const trigger of triggers) trigger.disabled = !value; } };
}
