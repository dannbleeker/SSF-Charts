import { isImeKey, isModified } from "./ime-key";
import { clampDim } from "../core/chart";
import { $ } from "./dom";
import { readBreaks, showBreaks, wireBreakBox } from "./line-breaks";
import { state } from "./pane-state";
import { renderPreview } from "./preview";

/** The pane's own chrome: the tab strip, the "more actions" menu, and the chart title and size inputs, which write straight into `state`. */

/** Top-level mode tabs: Chart / Elements / Agenda / Automation. */
export function wireTabs() {
  const tabs = Array.from(document.querySelectorAll<HTMLButtonElement>(".tabs .tab"));
  const panels = Array.from(document.querySelectorAll<HTMLElement>(".tab-panel"));
  const bar = document.querySelector<HTMLElement>(".action-bar");
  // The action bar belongs to the Chart tab alone: every one of its actions reads the CHART's state (Insert inserts `currentConfig()`),
  // so on Elements it would be a prominent button that inserts a stacked column chart beside the small Insert for the element in
  // view. Elements and Agenda carry their own insert buttons.
  const showBarFor = (name?: string) => bar?.toggleAttribute("hidden", name !== "chart");
  // Select a tab and mirror it into the ARIA tab pattern: one tab is aria-selected and in the tab order (tabindex 0), the rest are
  // reachable only via the arrow keys. `focus` is false for the initial paint, so boot does not steal focus.
  const select = (tab: HTMLButtonElement, focus: boolean) => {
    const name = tab.dataset.tab;
    tabs.forEach((t) => {
      const on = t === tab;
      t.classList.toggle("active", on);
      t.setAttribute("aria-selected", String(on));
      t.tabIndex = on ? 0 : -1;
    });
    panels.forEach((p) => p.classList.toggle("active", p.dataset.panel === name));
    showBarFor(name);
    if (focus) tab.focus();
  };
  tabs.forEach((tab, i) => {
    tab.addEventListener("click", () => select(tab, false));
    tab.addEventListener("keydown", (e) => {
      if (isModified(e)) return;
      // Left/Right move between tabs (wrapping); Home/End jump to the ends (the WAI-ARIA tabs model).
      const delta = e.key === "ArrowRight" ? 1 : e.key === "ArrowLeft" ? -1 : 0;
      let next = -1;
      if (delta) next = (i + delta + tabs.length) % tabs.length;
      else if (e.key === "Home") next = 0;
      else if (e.key === "End") next = tabs.length - 1;
      if (next >= 0) {
        e.preventDefault();
        select(tabs[next], true);
      }
    });
  });
  // Seed the ARIA state to match the markup's default active tab, without moving focus. A ?tab= deep link CLICKS its tab afterwards.
  const initial = tabs.find((t) => t.classList.contains("active")) ?? tabs[0];
  if (initial) select(initial, false);
}

/** The footer "⋯" overflow menu holding the secondary actions. Opens upward; closes on item click, outside click, or Escape. */
export function wireActionsMenu() {
  const btn = document.getElementById("more-actions");
  const menu = document.getElementById("actions-menu");
  if (!btn || !menu) return;
  // The ARIA menu role, so a screen reader announces a menu and its items, reachable with the arrow keys.
  btn.setAttribute("aria-haspopup", "menu");
  menu.setAttribute("role", "menu");
  const items = Array.from(menu.querySelectorAll<HTMLButtonElement>("button"));
  items.forEach((it) => {
    it.setAttribute("role", "menuitem");
    it.tabIndex = -1;
  });
  // An item a browser will actually give focus to: drawn, and not disabled, since `focus()` on anything else is a silent no-op.
  // "Insert as new" is the FIRST item and is `display: none` until a chart is open for editing; host-only items are disabled in a
  // browser tab, and `guard()` disables the clicked one while it runs.
  const canFocus = (it: HTMLButtonElement) => !it.disabled && !it.hidden && it.style.display !== "none";
  /** Focus the first usable item from `from`, walking `step` (+1 or -1) round the list; false when none is. */
  const focusItem = (from: number, step = 1): boolean => {
    for (let n = 0; n < items.length; n++) {
      const it = items[(((from + n * step) % items.length) + items.length) % items.length];
      if (canFocus(it)) {
        it.focus();
        return true;
      }
    }
    return false;
  };
  const setOpen = (open: boolean, restoreFocus = false, from = 0, step = 1) => {
    menu.hidden = !open;
    btn.setAttribute("aria-expanded", String(open));
    if (open)
      focusItem(from, step); // move into the menu so the keyboard lands there
    else if (restoreFocus) btn.focus(); // Escape/close returns focus to the trigger
  };
  btn.addEventListener("click", (e) => {
    e.stopPropagation();
    setOpen(menu.hidden);
  });
  // The menu-button pattern: ArrowDown opens it onto the first item and ArrowUp onto the last. The arrow handler below is on the
  // menu, which never sees a key typed on the button.
  btn.addEventListener("keydown", (e) => {
    if (isModified(e) || (e.key !== "ArrowDown" && e.key !== "ArrowUp")) return;
    e.preventDefault();
    if (e.key === "ArrowDown") setOpen(true, false, 0, 1);
    else setOpen(true, false, items.length - 1, -1);
  });
  menu.addEventListener("click", () => setOpen(false, true));
  menu.addEventListener("keydown", (e) => {
    if (isModified(e)) return;
    const i = items.indexOf(document.activeElement as HTMLButtonElement);
    if (e.key === "ArrowDown") {
      e.preventDefault();
      focusItem(i + 1, 1);
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      focusItem(i - 1, -1);
    } else if (e.key === "Home") {
      e.preventDefault();
      focusItem(0, 1);
    } else if (e.key === "End") {
      e.preventDefault();
      focusItem(items.length - 1, -1);
    } else if (e.key === "Tab") {
      // WAI-ARIA menu button: Tab closes the menu. The key is NOT cancelled and focus is NOT sent back to the button, so the
      // browser takes it where it would have gone. This does not wait for a focusout with a target: from the last stop in the pane
      // Tab leaves the page, and that focusout has none.
      setOpen(false);
    }
  });
  document.addEventListener("click", (e) => {
    if (!menu.hidden && e.target !== btn && !menu.contains(e.target as Node)) setOpen(false);
  });
  // FOCUS LEAVING THE MENU CLOSES IT (WAI-ARIA menu button). The items are `tabindex=-1`, so Tab walks on to the next control in the
  // page. Closed only when focus goes to ANOTHER control (`relatedTarget` outside the menu and its button); focus falling to nothing
  // (an item just disabled, the window losing focus) is no move. Focus is NOT sent back to the button: the person chose where it went.
  const onFocusOut = (e: FocusEvent) => {
    const to = e.relatedTarget;
    if (menu.hidden || !(to instanceof Node) || menu.contains(to) || to === btn) return;
    setOpen(false);
  };
  menu.addEventListener("focusout", onFocusOut);
  btn.addEventListener("focusout", onFocusOut);
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !menu.hidden && !isImeKey(e)) setOpen(false, true);
  });
}

/** The chart title box: seeded from state, and writing it on every keystroke. */
export function wireTitleInput(): void {
  const titleInput = $("chart-title") as HTMLInputElement;
  titleInput.value = showBreaks(state.title);
  wireBreakBox(titleInput);
  titleInput.addEventListener("input", () => {
    state.title = readBreaks(titleInput.value);
    renderPreview();
  });
}

/**
 * The width and height boxes: seeded from state, then WRITING state on edit. A sub-usable value is ignored so the preview holds its
 * last good size instead of snapping to the default; leaving the box puts the size in use back.
 */
export function wireSizeInputs(): void {
  const chartWInput = $("chart-w") as HTMLInputElement | null;
  const chartHInput = $("chart-h") as HTMLInputElement | null;
  if (chartWInput) chartWInput.value = String(state.width);
  if (chartHInput) chartHInput.value = String(state.height);
  const syncSizeFromInputs = () => {
    const w = Number(chartWInput?.value);
    const h = Number(chartHInput?.value);
    // Held to the engine's own maximum (`clampDim`), so the export, shape tag and templates agree with the chart as built. The box
    // shows what was kept.
    if (Number.isFinite(w) && w >= 80) {
      state.width = clampDim(w, state.width);
      if (chartWInput && state.width < w) chartWInput.value = String(state.width);
    }
    if (Number.isFinite(h) && h >= 60) {
      state.height = clampDim(h, state.height);
      if (chartHInput && state.height < h) chartHInput.value = String(state.height);
    }
    renderPreview();
  };
  chartWInput?.addEventListener("input", syncSizeFromInputs);
  chartHInput?.addEventListener("input", syncSizeFromInputs);
  // On leaving the box (never on `input`: "5", "50" must stay typable on the way to "500") show the size in use, so an ignored or
  // emptied value does not sit in the box while the chart keeps the old size.
  chartWInput?.addEventListener("change", () => (chartWInput.value = String(state.width)));
  chartHInput?.addEventListener("change", () => (chartHInput.value = String(state.height)));
}
