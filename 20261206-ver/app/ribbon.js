export function createRibbon(element) {
  const tablist = element.querySelector('[role="tablist"]');
  const tabs = [...tablist.querySelectorAll('[role="tab"]')];
  const panels = new Map(tabs.map((tab) => [tab, element.querySelector(`#${tab.getAttribute("aria-controls")}`)]));
  const content = element.querySelector("#ribbon-panels");
  const toggle = element.querySelector("#ribbon-toggle");
  let active = tabs.find((tab) => tab.getAttribute("aria-selected") === "true");
  let standard = active;

  function setTabStop(target) {
    for (const tab of tabs) tab.tabIndex = tab === target ? 0 : -1;
  }

  function select(target) {
    active.setAttribute("aria-selected", "false");
    panels.get(active).hidden = true;
    active = target;
    if (!active.dataset.context) standard = active;
    active.setAttribute("aria-selected", "true");
    panels.get(active).hidden = false;
    setTabStop(active);
  }

  function expand(value) {
    const label = value ? "リボンを折りたたむ" : "リボンを展開する";
    content.hidden = !value;
    toggle.setAttribute("aria-expanded", String(value));
    toggle.setAttribute("aria-label", label);
    toggle.title = label;
  }

  // Mouse commands must leave the document caret and any active IME session in place.
  element.addEventListener("pointerdown", (event) => {
    if (event.button === 0 && event.target.closest("button")) event.preventDefault();
  });
  tablist.addEventListener("click", (event) => {
    const tab = event.target.closest('[role="tab"]');
    if (!tab || tab.hidden) return;
    select(tab);
    expand(true);
  });
  tablist.addEventListener("keydown", (event) => {
    if (!tabs.includes(event.target)) return;
    const visible = tabs.filter((tab) => !tab.hidden);
    const index = visible.indexOf(event.target);
    const step = { ArrowLeft: -1, ArrowRight: 1 }[event.key];
    const next = step ? visible[(index + step + visible.length) % visible.length] :
      event.key === "Home" ? visible[0] : event.key === "End" ? visible.at(-1) : undefined;
    if (!next) return;
    event.preventDefault();
    setTabStop(next);
    next.focus();
  });
  tablist.addEventListener("focusout", (event) => {
    if (!tablist.contains(event.relatedTarget)) setTabStop(active);
  });
  toggle.addEventListener("click", () => expand(content.hidden));

  return {
    context(type) {
      for (const tab of tabs) {
        if (!tab.dataset.context) continue;
        const hidden = tab.dataset.context !== type;
        if (tab.hidden === hidden) continue;
        const focus = document.activeElement;
        const restoreFocus = focus === tab || panels.get(tab).contains(focus);
        if (hidden && active === tab) select(standard);
        tab.hidden = hidden;
        if (hidden && restoreFocus) active.focus();
      }
    },
  };
}
