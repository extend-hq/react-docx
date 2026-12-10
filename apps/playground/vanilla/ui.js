import {
  ArrowHorizontalIcon,
  CodeIcon,
  Download01Icon,
  File01Icon,
  FileEmpty02Icon,
  FitToScreenIcon,
  FolderOpenIcon,
  LeftToRightListBulletIcon,
  LeftToRightListNumberIcon,
  Link01Icon,
  Loading03Icon,
  MinusSignIcon,
  Moon02Icon,
  PlusSignIcon,
  RedoIcon,
  SearchAddIcon,
  SearchMinusIcon,
  SparklesIcon,
  SquareLock01Icon,
  Sun03Icon,
  TextAlignCenterIcon,
  TextAlignJustifyCenterIcon,
  TextAlignLeftIcon,
  TextAlignRightIcon,
  TextBoldIcon,
  TextItalicIcon,
  TextStrikethroughIcon,
  TextSubscriptIcon,
  TextSuperscriptIcon,
  TextUnderlineIcon,
  UndoIcon,
  UnfoldMoreIcon,
  Upload01Icon,
} from "@hugeicons/core-free-icons";

const icons = {
  "align-center": TextAlignCenterIcon,
  "align-end": TextAlignRightIcon,
  "align-justify": TextAlignJustifyCenterIcon,
  "align-start": TextAlignLeftIcon,
  bold: TextBoldIcon,
  "chevrons-up-down": UnfoldMoreIcon,
  code: CodeIcon,
  download: Download01Icon,
  "file-text": File01Icon,
  "folder-open": FolderOpenIcon,
  italic: TextItalicIcon,
  link: Link01Icon,
  list: LeftToRightListBulletIcon,
  "list-ordered": LeftToRightListNumberIcon,
  loading: Loading03Icon,
  lock: SquareLock01Icon,
  minus: MinusSignIcon,
  moon: Moon02Icon,
  "move-horizontal": ArrowHorizontalIcon,
  plus: PlusSignIcon,
  "rectangle-vertical": FileEmpty02Icon,
  redo: RedoIcon,
  scaling: FitToScreenIcon,
  sparkles: SparklesIcon,
  strikethrough: TextStrikethroughIcon,
  subscript: TextSubscriptIcon,
  sun: Sun03Icon,
  superscript: TextSuperscriptIcon,
  underline: TextUnderlineIcon,
  undo: UndoIcon,
  upload: Upload01Icon,
  "zoom-in": SearchAddIcon,
  "zoom-out": SearchMinusIcon,
};

const svgNamespace = "http://www.w3.org/2000/svg";

export function icon(name, className = "") {
  const svg = document.createElementNS(svgNamespace, "svg");
  svg.setAttribute("class", className ? `icon ${className}` : "icon");
  svg.setAttribute("viewBox", "0 0 24 24");
  svg.setAttribute("fill", "none");
  svg.setAttribute("aria-hidden", "true");
  for (const [tag, attributes] of icons[name] ?? []) {
    const shape = document.createElementNS(svgNamespace, tag);
    for (const [key, value] of Object.entries(attributes)) {
      if (key === "key") continue;
      shape.setAttribute(key.replace(/[A-Z]/g, letter => `-${letter.toLowerCase()}`), String(value));
    }
    svg.append(shape);
  }
  return svg;
}

/** Replaces every `<i data-icon="name">` placeholder with its SVG. */
export function hydrateIcons(root = document) {
  for (const placeholder of root.querySelectorAll("i[data-icon]")) {
    placeholder.replaceWith(icon(placeholder.dataset.icon, placeholder.className));
  }
}

/** Shares the React playground's theme choice (next-themes stores it under "theme"). */
export function setupTheme(button, onChange) {
  const root = document.documentElement;
  const render = () => {
    const isDark = root.classList.contains("dark");
    button.replaceChildren(icon(isDark ? "sun" : "moon"));
    button.setAttribute("aria-label", isDark ? "Switch to light mode" : "Switch to dark mode");
    button.dataset.tooltip = isDark ? "Light mode" : "Dark mode";
    onChange?.(isDark);
  };
  button.addEventListener("click", () => {
    const next = root.classList.contains("dark") ? "light" : "dark";
    root.classList.toggle("dark", next === "dark");
    try { localStorage.setItem("theme", next); } catch {}
    render();
  });
  render();
}

/** Tooltips for any element with `data-tooltip` (and optional `data-shortcut`). */
export function setupTooltips() {
  const tip = document.createElement("div");
  tip.className = "tooltip";
  tip.setAttribute("role", "tooltip");
  document.body.append(tip);
  let timer = 0;
  let current = null;
  const hide = () => {
    clearTimeout(timer);
    current = null;
    delete tip.dataset.open;
  };
  document.addEventListener("pointerover", (event) => {
    const target = event.target instanceof Element ? event.target.closest("[data-tooltip]") : null;
    if (target === current) return;
    hide();
    if (!target) return;
    current = target;
    timer = window.setTimeout(() => {
      if (current !== target || !target.isConnected) return;
      const shortcut = target.dataset.shortcut ? `<kbd>${target.dataset.shortcut}</kbd>` : "";
      tip.innerHTML = `${target.dataset.tooltip}${shortcut}`;
      const rect = target.getBoundingClientRect();
      const above = target.dataset.tooltipSide === "top";
      const width = tip.offsetWidth;
      const left = Math.min(Math.max(8, rect.left + rect.width / 2 - width / 2), window.innerWidth - width - 8);
      tip.style.left = `${left}px`;
      tip.style.top = above ? `${rect.top - tip.offsetHeight - 6}px` : `${rect.bottom + 6}px`;
      tip.dataset.open = "";
    }, 400);
  });
  document.addEventListener("pointerdown", hide, true);
  window.addEventListener("blur", hide);
}

/** Ribbon tabs: `[role=tab][data-tab]` buttons switch `[role=tabpanel][data-panel]` panels. */
export function setupTabs(root = document) {
  const tabs = [...root.querySelectorAll('[role="tab"][data-tab]')];
  const panels = [...root.querySelectorAll('[role="tabpanel"][data-panel]')];
  const select = (name) => {
    for (const tab of tabs) tab.setAttribute("aria-selected", String(tab.dataset.tab === name));
    for (const panel of panels) panel.hidden = panel.dataset.panel !== name;
  };
  for (const tab of tabs) tab.addEventListener("click", () => select(tab.dataset.tab));
  select(tabs[0]?.dataset.tab);
}

/** Keeps the editor's text selection when a ribbon control is pressed. */
export function keepSelection(element) {
  element.addEventListener("mousedown", (event) => event.preventDefault());
  element.addEventListener("pointerdown", (event) => event.preventDefault());
}

export function createToast() {
  const toast = document.createElement("div");
  toast.className = "toast";
  toast.setAttribute("role", "status");
  toast.setAttribute("aria-live", "polite");
  document.body.append(toast);
  let timer = 0;
  return (text, isError = false) => {
    clearTimeout(timer);
    toast.textContent = text;
    toast.dataset.error = String(isError);
    toast.dataset.open = "";
    timer = window.setTimeout(() => delete toast.dataset.open, isError ? 6000 : 3000);
  };
}

export function updateSlider(slider, value) {
  slider.value = String(value);
  const min = Number(slider.min);
  const max = Number(slider.max);
  const pct = ((Math.min(max, Math.max(min, value)) - min) / (max - min)) * 100;
  slider.style.setProperty("--pct", `${pct}%`);
}

/** Calls `onFile` for files dropped anywhere on `target`, showing the drop overlay meanwhile. */
export function setupFileDrop(target, overlay, onFile) {
  let depth = 0;
  const isFileDrag = (event) => event.dataTransfer?.types.includes("Files");
  target.addEventListener("dragenter", (event) => {
    if (!isFileDrag(event)) return;
    event.preventDefault();
    depth += 1;
    overlay.hidden = false;
  });
  target.addEventListener("dragleave", (event) => {
    if (!isFileDrag(event)) return;
    event.preventDefault();
    depth = Math.max(0, depth - 1);
    if (depth === 0) overlay.hidden = true;
  });
  target.addEventListener("dragover", (event) => {
    if (!isFileDrag(event)) return;
    event.preventDefault();
    event.dataTransfer.dropEffect = "copy";
  });
  target.addEventListener("drop", (event) => {
    const file = event.dataTransfer?.files[0];
    depth = 0;
    overlay.hidden = true;
    if (!file) return;
    event.preventDefault();
    onFile(file);
  });
}

/**
 * A small dropdown menu. `items` is a list of `{ label, hint?, onSelect, disabled?() }` or "separator".
 * Returns a refresh function that re-evaluates `disabled` while the menu is open.
 */
export function setupMenu(trigger, items, { align = "start" } = {}) {
  const menu = document.createElement("div");
  menu.className = "menu";
  menu.setAttribute("role", "menu");
  menu.hidden = true;
  document.body.append(menu);
  const buttons = [];
  for (const item of items) {
    if (item === "separator") {
      const separator = document.createElement("div");
      separator.className = "menu-separator";
      separator.setAttribute("role", "separator");
      menu.append(separator);
      continue;
    }
    const button = document.createElement("button");
    button.type = "button";
    button.className = "menu-item";
    button.setAttribute("role", "menuitem");
    button.innerHTML = `<span>${item.label}</span>${item.hint ? `<span class="menu-hint">${item.hint}</span>` : ""}`;
    keepSelection(button);
    button.addEventListener("click", () => {
      close();
      item.onSelect();
    });
    buttons.push([button, item]);
    menu.append(button);
  }
  const refresh = () => {
    for (const [button, item] of buttons) button.disabled = Boolean(item.disabled?.());
  };
  const close = () => {
    menu.hidden = true;
    trigger.setAttribute("aria-expanded", "false");
  };
  const open = () => {
    refresh();
    menu.hidden = false;
    trigger.setAttribute("aria-expanded", "true");
    const rect = trigger.getBoundingClientRect();
    const left = align === "end" ? rect.right - menu.offsetWidth : rect.left;
    menu.style.left = `${Math.max(8, Math.min(left, window.innerWidth - menu.offsetWidth - 8))}px`;
    menu.style.top = `${rect.bottom + 4}px`;
  };
  trigger.setAttribute("aria-haspopup", "menu");
  trigger.setAttribute("aria-expanded", "false");
  keepSelection(trigger);
  trigger.addEventListener("click", () => (menu.hidden ? open() : close()));
  document.addEventListener("pointerdown", (event) => {
    if (!menu.hidden && !menu.contains(event.target) && !trigger.contains(event.target)) close();
  }, true);
  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && !menu.hidden) close();
  });
  window.addEventListener("resize", close);
  return refresh;
}
