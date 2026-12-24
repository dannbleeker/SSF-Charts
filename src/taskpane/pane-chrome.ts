import { isImeKey } from "./ime-key";
import { clampDim } from "../core/chart";
import { $ } from "./dom";
import { readBreaks, showBreaks, wireBreakBox } from "./line-breaks";
import { state } from "./pane-state";
import { renderPreview } from "./preview";

/**
 * The pane's own chrome: the tab strip, the "more actions" menu, and the chart
 * title and size inputs — plain form controls that write straight into `state`.
 */

/** Top-level mode tabs: Chart / Elements / Agenda / Automation. */
export function wireTabs() {
  const tabs = Array.from(document.querySelectorAll<HTMLButtonElement>(".tabs .tab"));
  const panels = Array.from(document.querySelectorAll<HTMLElement>(".tab-panel"));
  const bar = document.querySelector<HTMLElement>(".action-bar");
  /**
   * The action bar belongs to the Chart tab alone.
   *
   * Every one of its actions reads the CHART's state — "Insert into slide"
   * inserts currentConfig(), and the ⋯ menu edits, rescales or downloads
   * charts. On Elements it therefore offered a big primary button that inserts
   * a stacked column chart, sitting directly under the small "Insert" that
   * inserts the Harvey ball you are actually looking at: the prominent button
   * was the wrong one. Elements and Agenda already carry their own insert
   * buttons, so hiding it there removes a trap rather than a feature.
   */
  const showBarFor = (name?: string) => bar?.toggleAttribute("hidden", name !== "chart");
  // Select a tab and mirror it into the ARIA tab pattern: one tab is
  // aria-selected and in the tab order (tabindex 0), the rest are out of it
  // (tabindex -1) and reachable only via the arrow keys. Without this a screen
  // reader can't tell which mode is active and keyboard users tab through every
  // one. `focus` is false for the initial paint (don't steal focus on boot).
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
      // Left/Right move between tabs (wrapping); Home/End jump to the ends —
      // the WAI-ARIA tabs keyboard model.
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
  // Seed the ARIA state to match the markup's default active tab, without
  // moving focus. A ?tab= deep link CLICKS its tab afterwards, re-running select.
  const initial = tabs.find((t) => t.classList.contains("active")) ?? tabs[0];
  if (initial) select(initial, false);
}

/** The footer "⋯" overflow menu holding the secondary actions (edit selected,
 *  same scale, download). Opens upward; closes on item click, outside click,
 *  or Escape. */
export function wireActionsMenu() {
  const btn = document.getElementById("more-actions");
  const menu = document.getElementById("actions-menu");
  if (!btn || !menu) return;
  // Give the popup the ARIA menu role so a screen reader announces it as a menu
  // and its entries as menu items, reachable with the arrow keys.
  btn.setAttribute("aria-haspopup", "menu");
  menu.setAttribute("role", "menu");
  const items = Array.from(menu.querySelectorAll<HTMLButtonElement>("button"));
  items.forEach((it) => {
    it.setAttribute("role", "menuitem");
    it.tabIndex = -1;
  });
  /**
   * An item a browser will actually give focus to: drawn, and not disabled.
   *
   * `focus()` on anything else is a silent no-op, and the menu used to call it
   * blind. "Insert as new" is the FIRST item and is `display: none` until a chart
   * is open for editing — the pane's usual state — so opening the menu from the
   * keyboard left focus on the ⋯ button, the arrow keys (bound to the menu, not
   * the button) never arrived, Tab skips every item (`tabIndex = -1`), and Edit
   * selected chart, Same scale, Download and Copy link could only be reached with
   * a mouse. The first item that IS focusable was still wrong in a browser tab,
   * where the host-only items are disabled, and while `guard()` has a clicked one
   * disabled: an arrow key walked onto the dead one and stopped.
   */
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
  // The menu-button pattern: ArrowDown opens it onto the first item and ArrowUp
  // onto the last. The arrow handler below is on the menu, which never sees a key
  // typed on the button beside it.
  btn.addEventListener("keydown", (e) => {
    if (e.key !== "ArrowDown" && e.key !== "ArrowUp") return;
    e.preventDefault();
    if (e.key === "ArrowDown") setOpen(true, false, 0, 1);
    else setOpen(true, false, items.length - 1, -1);
  });
  menu.addEventListener("click", () => setOpen(false, true));
  menu.addEventListener("keydown", (e) => {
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
      // WAI-ARIA menu button: Tab closes the menu. The key is NOT cancelled and focus is NOT sent back to the button,
      // so the browser takes it where it would have gone. This does not wait for a focusout with a target: from the
      // last stop in the pane Tab leaves the page, and that focusout has none.
      setOpen(false);
    }
  });
  document.addEventListener("click", (e) => {
    if (!menu.hidden && e.target !== btn && !menu.contains(e.target as Node)) setOpen(false);
  });
  /**
   * FOCUS LEAVING THE MENU CLOSES IT (WAI-ARIA menu button: Tab closes). The items are `tabindex=-1`, so Tab from the
   * one that holds focus walks on to the next control in the page and the menu stayed open over it. Closed only
   * when focus goes to ANOTHER control (`relatedTarget` outside the menu and its button): moving between the items
   * and the button keeps it open, and focus falling to nothing (an item the pane just disabled, the window losing
   * focus) is no move at all. Focus is NOT sent back to the button: the person chose where it went.
   */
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
 * The width and height boxes.
 *
 * Seed the inputs from state, then let them WRITE state on edit (state is the
 * source of truth currentConfig reads). A sub-usable value is ignored so the
 * preview holds its last good size instead of snapping to the default; leaving
 * the box puts the size in use back.
 */
export function wireSizeInputs(): void {
  const chartWInput = $("chart-w") as HTMLInputElement | null;
  const chartHInput = $("chart-h") as HTMLInputElement | null;
  if (chartWInput) chartWInput.value = String(state.width);
  if (chartHInput) chartHInput.value = String(state.height);
  const syncSizeFromInputs = () => {
    const w = Number(chartWInput?.value);
    const h = Number(chartHInput?.value);
    // Held to the engine's own maximum (`clampDim`): a size above it was stored raw and went into the export, the
    // shape tag and templates while the chart was built smaller. The box shows what was kept.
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
  // On leaving the box (never on `input`: "5","50" must stay typable on the way to "500") show the size in use, so
  // an ignored or emptied value does not sit in the box while the chart keeps the old size.
  chartWInput?.addEventListener("change", () => (chartWInput.value = String(state.width)));
  chartHInput?.addEventListener("change", () => (chartHInput.value = String(state.height)));
}
