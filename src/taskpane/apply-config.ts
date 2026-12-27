import { showBreaks } from "./line-breaks";
import { clampDim, DEFAULT_SIZE } from "../core/chart";
import { withSafeStyle } from "./config-check";
import { buildPaneScene } from "./guarded-build";
import { CHART_KINDS, sampleConfig } from "../core/samples";
import type { ChartConfig, ChartKind } from "../core/types";
import type { EditTarget } from "../render/powerpoint";
import { sceneToSvg } from "../render/svg";
import { cancelAutoUpdate } from "./auto-update";
import { gallery, setLiveDisplay } from "./dom";
import { isImeKey } from "./ime-key";
import { recordChartSwap, resetHistory, type HeldChart } from "./history";
import { localizeTree } from "./i18n";
import { forgetParkedNudges, heldNudges, restoreHeldNudges } from "./index-shift";
import { renderOptions } from "./options-panel";
import { currentConfig, newChartPicturePref, state, stateFromConfig } from "./pane-state";
import { cancelPendingRender, drawPreview, renderActionState, renderPreview } from "./preview";
import { dropChartLoadedNote, note } from "./status";
import { chartClipNote } from "./sheet-budget";
import { matchesTypeSearch } from "./type-search";
import { onRestoreChart, setSheet } from "./sheet-history";

/**
 * Making a config the chart the pane holds, and the type gallery that does it.
 *
 * They are one module because they call each other: a gallery thumbnail applies
 * a sample config, and applying any config redraws the gallery (the active
 * thumbnail moves) along with the options and the preview.
 */

/**
 * Make `cfg` the chart the pane holds.
 *
 * `fresh` says it is a NEW chart — a gallery pick, a starter or saved template,
 * the `?kind=` link — as against one LOADED from a slide, a JSON box or a share
 * link. A new chart starts from the remembered "Insert as picture" default; a
 * loaded one keeps its own `render`, because that is a fact about that chart.
 * `stateFromConfig` sets `renderImage` from the config alone, so a config that
 * says nothing about it (every sample and every starter) unticked the box the
 * moment a chart type was picked, while storage still said "1": the next insert
 * drew shapes and the next reload ticked the box again. A config that does say
 * ("shapes" or "image") is a statement, and wins.
 *
 * `history` says what the swap does to the undo timeline:
 * - `"swap"` (the default): it is ONE undo step. A type pick, a template, Edit selected chart and a
 *   loaded JSON all replace the data the user typed, and used to start a fresh timeline, so Ctrl+Z
 *   had nothing to go back to: the sheet was gone for good. Ctrl+Z now puts the previous chart back
 *   whole (kind, data and options) and Ctrl+Y the new one.
 * - `"baseline"`: start a fresh timeline. For a chart that arrives with nothing before it worth
 *   returning to — the boot's link, or the exploded chart, which REPLACED the slide chart the
 *   pane held (its target is gone, so putting it back would edit shapes that no longer exist).
 * - `"restoring"`: this call IS an undo or redo, and leaves the timeline alone.
 *
 * Returns true when the pane SAID something about the size in the host note: the caller's own "loaded" note would
 * replace it, so it skips that one. The config held more than a chart does (256 series, 4096 categories), and is
 * cut to that here, for every way in (JSON box, share link, a deck's tag, a template); or it held more than the
 * grid mounts (`MAX_SHEET_CELLS`), and the sheet shows a window of it while the chart keeps all of it.
 */
export function applyConfig(
  config: ChartConfig,
  editTarget: EditTarget | null,
  fresh = false,
  history: "swap" | "baseline" | "restoring" = "swap",
): boolean {
  const from = history === "swap" ? holdChart() : null;
  const cfg = withSafeStyle(config, editTarget !== null);
  const clipped = chartClipNote(cfg.data);
  Object.assign(state, stateFromConfig(cfg), { editTarget });
  // Another chart: no cell of the last one is waiting for its point (an undo of a swap puts them back below).
  forgetParkedNudges();
  if (fresh && cfg.render == null) state.renderImage = newChartPicturePref();
  // A chart the pane holds no target for is not one "edits will update in place".
  if (!editTarget) dropChartLoadedNote();
  setSheet(state.sheet);
  // The chart is no longer the one a template picker names (a template pick selects its entry again afterwards).
  const picker = document.getElementById("template-list") as HTMLSelectElement | null;
  if (picker) picker.value = "";
  const titleField = document.getElementById("chart-title") as HTMLInputElement | null;
  if (titleField) titleField.value = showBreaks(state.title);
  // currentConfig() reads the size straight off these fields, so leaving them
  // stale silently resized every loaded chart to the previous one's dimensions.
  const sizeField = (id: string, value: number) => {
    const el = document.getElementById(id) as HTMLInputElement | null;
    if (el) el.value = String(value);
  };
  sizeField("chart-w", clampDim(cfg.width, DEFAULT_SIZE.width));
  sizeField("chart-h", clampDim(cfg.height, DEFAULT_SIZE.height));
  const renderBox = document.getElementById("render-image") as HTMLInputElement | null;
  if (renderBox) renderBox.checked = state.renderImage;
  const to = from && holdChart();
  if (history === "restoring") {
    // an undo or redo: the timeline is already where it should be
  } else if (from && to) recordChartSwap(from, to);
  else resetHistory();
  renderGallery();
  renderOptions();
  if (editTarget) {
    // A chart handed over WITH its target was just read off the slide, so the pane
    // is learning what the slide already shows — the same case as `adoptKeptSize`,
    // and pushing it back is what that one declines to do. `renderPreview` arms
    // Auto-update, which wrote the pane's reconstruction of the chart over it a
    // second later with nothing edited: the browser or deck style file is merged
    // into the config the pane builds, so a chart stored without a style came back
    // recoloured (fills #2a78d6 -> #112233 in the measured case), and every update
    // runs the host's delete-and-redraw. Nothing the pane had pending applies any
    // more either: it is a different chart, or the same one re-read.
    cancelPendingRender();
    cancelAutoUpdate();
    drawPreview();
  } else renderPreview();
  renderActionState();
  if (clipped) note(clipped[0], "none", clipped[1]);
  return clipped !== null;
}

/** The chart the pane holds right now, as a copy; null if the pane cannot describe it (the swap is then a fresh timeline). */
function holdChart(): HeldChart | null {
  try {
    return {
      json: JSON.stringify(currentConfig()),
      target: state.editTarget,
      cells: JSON.stringify(state.sheet.cells),
      nudges: heldNudges(),
      meta: JSON.stringify(state.seriesMeta),
      underDatamarks: state.axisUnderDatamarks,
      tablePin: state.tablePin,
    };
  } catch {
    return null;
  }
}

onRestoreChart((chart) => {
  applyConfig(JSON.parse(chart.json) as ChartConfig, chart.target, false, "restoring");
  // The config carries the evaluated numbers; the typed grid (formulas, text) is put back over them.
  if (chart.cells) {
    state.sheet = { cells: JSON.parse(chart.cells) as string[][] };
    setSheet(state.sheet);
    renderPreview();
  }
  // What the config cannot say: the series fields a Transpose parked (`carry`, `opening`) and the rest of `seriesMeta` as it stood.
  if (chart.meta) state.seriesMeta = JSON.parse(chart.meta) as typeof state.seriesMeta;
  if (chart.underDatamarks !== undefined) state.axisUnderDatamarks = chart.underDatamarks;
  state.tablePin = chart.tablePin;
  restoreHeldNudges(chart.nudges);
}, holdChart);

/** Miniature preview of a chart kind for the gallery (think-cell's Elements menu). */
function thumbnailSvg(kind: ChartKind): string {
  const cfg: ChartConfig = {
    ...sampleConfig(kind),
    width: 96,
    height: 58,
    title: undefined,
    decorations: {
      segmentLabels: false,
      seriesLabels: false,
      totals: false,
      categoryAxis: false,
      valueAxis: false,
      gridlines: false,
    },
    style: { fontSize: 4 },
  };
  try {
    return sceneToSvg(buildPaneScene(cfg));
  } catch {
    return "";
  }
}

const thumbnails = new Map<ChartKind, string>();

/** Chart kinds grouped by family, so the picker is scannable (think-cell's
 *  Elements menu). Any CHART_KINDS entry not listed here still renders under a
 *  trailing "Other" group, so a new kind can never silently disappear. */
const CHART_GROUPS: { label: string; kinds: ChartKind[] }[] = [
  {
    label: "Columns & bars",
    kinds: ["stacked", "clustered", "stacked100", "waterfall", "mekko", "butterfly", "cascade", "funnel"],
  },
  { label: "Line & area", kinds: ["line", "area", "combo"] },
  { label: "Parts of a whole", kinds: ["pie", "doughnut", "treemap", "sunburst", "waffle"] },
  { label: "Distribution", kinds: ["boxplot", "violin", "candlestick"] },
  { label: "Correlation", kinds: ["scatter", "bubble"] },
  { label: "Matrix & spatial", kinds: ["heatmap", "tilemap", "radar", "gantt"] },
];

function thumbButton(kind: ChartKind, label: string): HTMLButtonElement {
  const b = document.createElement("button");
  const chosen = kind === state.kind;
  b.className = "thumb" + (chosen ? " active" : "");
  /**
   * WHICH ONE IS CHOSEN, said out loud. The selected chart type was carried by
   * a CSS class alone, so a screen-reader user tabbing the gallery heard
   * "Waterfall, button" twenty-five times with nothing to say which was the
   * current chart. Sighted users were fine — `.thumb.active` changes border and
   * background (not weight: the caption sets its own), and in Windows high contrast
   * those are forced away, so taskpane.css's forced-colors rule carries it there —
   * which is exactly why it went unnoticed.
   *
   * `aria-pressed` rather than a radiogroup: these are buttons that apply a
   * config, and `role="radio"` would promise arrow-key navigation between them
   * that this gallery does not implement.
   */
  b.setAttribute("aria-pressed", String(chosen));
  b.dataset.kind = kind;
  b.dataset.label = label;
  if (!thumbnails.has(kind)) thumbnails.set(kind, thumbnailSvg(kind));
  const pic = document.createElement("span");
  pic.className = "thumb-pic";
  // The picture has a title of its own ("stacked column chart. 3 data series: ..."): the tile is named by its caption alone.
  pic.setAttribute("aria-hidden", "true");
  pic.innerHTML = thumbnails.get(kind)!;
  const cap = document.createElement("span");
  cap.className = "thumb-cap";
  cap.textContent = label;
  b.append(pic, cap);
  b.addEventListener("click", () => {
    // The pick rebuilds the whole gallery, and this tile with it.
    const wasFocused = document.activeElement === b;
    applyConfig(sampleConfig(kind), null, true);
    // Auto-collapse the (tall) type grid once a kind is chosen — the summary
    // then shows the current kind, click to re-expand.
    const acc = document.getElementById("type-acc") as HTMLDetailsElement | null;
    if (acc) acc.open = false;
    // Keyboard focus was on the tile that is now gone, inside a section that has
    // just closed: it fell to the page, and the next Tab started from the top.
    // The summary is the one thing left of this section, and it names the pick.
    if (wasFocused) acc?.querySelector("summary")?.focus();
  });
  return b;
}

export function renderGallery() {
  // Undo (Ctrl+Z) from a tile rebuilds the tiles: focus goes back to the same kind, not to the top of the page.
  const focused = gallery.contains(document.activeElement)
    ? (document.activeElement as HTMLElement).dataset.kind
    : undefined;
  gallery.innerHTML = "";
  const labelOf = new Map(CHART_KINDS.map((k) => [k.kind, k.label] as const));
  const grouped = new Set<ChartKind>();
  const groups = CHART_GROUPS.map((g) => ({ label: g.label, kinds: g.kinds.filter((k) => labelOf.has(k)) }));
  groups.forEach((g) => g.kinds.forEach((k) => grouped.add(k)));
  const leftover = CHART_KINDS.filter((k) => !grouped.has(k.kind)).map((k) => k.kind);
  if (leftover.length) groups.push({ label: "Other", kinds: leftover });

  for (const g of groups) {
    if (!g.kinds.length) continue;
    const sec = document.createElement("div");
    sec.className = "type-group";
    /**
     * A REAL HEADING, because this is how a screen-reader user moves around.
     * The six chart families — "Columns & bars", "Line & area" and the rest —
     * were `<div class="group-label">`: they looked like headings, read like
     * headings, and were navigable as none, so the gallery was one flat run of
     * twenty-five buttons with no way to jump between families.
     *
     * `h3` is the level this pane already uses for a sub-heading inside a
     * section (`.run-label` in taskpane.html), and `.group-label` sets font-size,
     * weight and margin explicitly, so nothing moves on screen.
     */
    const heading = document.createElement("h3");
    heading.className = "group-label";
    heading.textContent = g.label;
    const grid = document.createElement("div");
    grid.className = "gallery";
    for (const kind of g.kinds) grid.appendChild(thumbButton(kind, labelOf.get(kind)!));
    sec.append(heading, grid);
    gallery.appendChild(sec);
  }
  localizeTree(gallery);
  // The caption is cut in a narrow pane: the tile carries its full (translated) name as its title.
  for (const b of gallery.querySelectorAll<HTMLElement>(".thumb"))
    b.title = b.querySelector(".thumb-cap")?.textContent ?? "";
  updateTypeSummary();
  applyTypeFilter();
  if (focused) gallery.querySelector<HTMLElement>(`.thumb[data-kind="${focused}"]`)?.focus({ preventScroll: true });
}

/** Filter the grouped picker by the search box; hide families with no match. */
export function applyTypeFilter() {
  const input = document.getElementById("type-search-input") as HTMLInputElement | null;
  const q = input?.value ?? "";
  let anyVisible = false;
  for (const sec of gallery.querySelectorAll<HTMLElement>(".type-group")) {
    let shown = 0;
    for (const btn of sec.querySelectorAll<HTMLButtonElement>(".thumb")) {
      const match = matchesTypeSearch(btn.dataset.kind as ChartKind, btn.dataset.label ?? "", q);
      btn.style.display = match ? "" : "none";
      if (match) shown++;
    }
    sec.style.display = shown ? "" : "none";
    if (shown) anyVisible = true;
  }
  const noRes = document.getElementById("type-noresult");
  // A live region: written only when it changes, so typing more of a search that still matches nothing does
  // not make the message announce itself again.
  const noResDisplay = anyVisible ? "none" : "";
  if (noRes && noRes.style.display !== noResDisplay) setLiveDisplay(noRes, noResDisplay);
}

/**
 * Wire the chart-type search box: typing filters the picker, and Escape in a box that holds text clears it and shows every
 * type again. Escape in an empty box is left alone for whatever else answers it (a menu, the host). A key that belongs to an
 * input method (Escape cancels a composition) is not ours either.
 */
export function wireTypeSearch(): void {
  const input = document.getElementById("type-search-input") as HTMLInputElement | null;
  if (!input) return;
  input.addEventListener("input", applyTypeFilter);
  input.addEventListener("keydown", (e) => {
    if (e.key !== "Escape" || isImeKey(e) || !input.value) return;
    input.value = "";
    applyTypeFilter();
    e.preventDefault();
  });
}

/** Reflect the selected chart kind in the collapsed "1 · Chart type" summary. */
function updateTypeSummary() {
  const sub = document.getElementById("type-sub");
  if (sub) sub.textContent = CHART_KINDS.find((k) => k.kind === state.kind)?.label ?? state.kind;
}
