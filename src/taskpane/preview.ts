import { buildPaneScene } from "./guarded-build";
import { PALETTES } from "../core/style";
import type { ChartConfig } from "../core/types";
import { SCENE_TOO_LARGE, SceneTooLargeError } from "../render/scene-limit";
import { sceneToSvg } from "../render/svg";
import { autoUpdateArmed, maybeAutoUpdate } from "./auto-update";
import { editMade } from "./status";
import { $, preview, optionsHost } from "./dom";
import { endColourPick, recordColourPick } from "./history";
import { localizeTree, t } from "./i18n";
import { currentConfig, mergedStyle, state } from "./pane-state";
import { seriesNamesOf } from "./datasheet";
import { displayHex } from "./colour-display";

/**
 * The live preview and what hangs off it: the debounced redraw, the Update /
 * Insert button's label, and the per-series colour swatches (which are redrawn
 * with every preview because the sheet decides how many series there are).
 *
 * `renderTimer` is module state and a single instance — the one debounce every
 * edit in the pane coalesces onto.
 */

/**
 * One series' colour picker. Its index is its position for good: the list is
 * kept to the sheet's series by `syncSeriesSwatches`, so swatch `i` is series
 * `i` however many rows come and go around it.
 */
function seriesSwatch(i: number): HTMLLabelElement {
  const wrap = document.createElement("label");
  const input = document.createElement("input");
  input.type = "color";
  input.addEventListener("input", () => {
    state.seriesColors[i] = input.value;
    recordColourPick(i);
    renderPreview();
  });
  input.addEventListener("change", endColourPick);
  // The caption is the text node `syncSeriesSwatches` rewrites.
  wrap.append(input, "");
  return wrap;
}

/**
 * Series names from the sheet, excluding special rows.
 *
 * `Series ${n}` for a row with no name, and the placeholder lives HERE rather
 * than in `sheetToData` because here it is only ever a caption — the colour
 * swatches this labels. `sheetToData`'s answer is written into the config, the
 * shape tag and saved templates, so an invented name there printed itself onto
 * charts whose author never gave the series one.
 */
function currentSeriesNames(): string[] {
  return seriesNamesOf(state.sheet).map((name, i) => name || `Series ${i + 1}`);
}

/** The colour a series' swatch shows: its own pick, else the palette's colour for its position. */
function swatchColour(i: number, palette: string[]): string {
  return state.seriesColors[i] ?? palette[i % palette.length];
}

/**
 * KEEP THE COLOUR PICKERS ON THE SHEET'S SERIES — their count, their captions and
 * the colours they show.
 *
 * They were built once, in `renderOptions`, and nothing after that touched them
 * but a chart load. So "+ Row" under the first series of the default sheet left
 * the captions at Enterprise, SMB, Consumer over a sheet of Enterprise, Series 2,
 * SMB, Consumer, and the swatch captioned SMB wrote `seriesColors[1]` — which is
 * the NEW series: it was painted and SMB was not, and the new series had no
 * picker at all. "− Row" left a dead picker for a series that was gone and a
 * caption on the wrong one; typing over a series name left the old name; and a
 * Palette pick left the swatches on the old palette while the chart drew the new
 * one. Each of those is a picker writing a colour to a series other than the one
 * its caption names.
 *
 * Reconciled in place, by position, rather than rebuilt: swatch `i` keeps its
 * element (and its focus, and a picker that is open) and only its caption, its
 * colour and the length of the list change. The colour shown is the one the chart
 * draws: the series' own pick, else the palette's colour for its position —
 * resolved through `mergedStyle` so a loaded chart's custom palette counts.
 */
export function syncSeriesSwatches(): void {
  const host = optionsHost.querySelector<HTMLElement>(".series-colors");
  if (!host) return;
  const names = currentSeriesNames();
  const palette = mergedStyle()?.palette ?? PALETTES.Default;
  names.forEach((name, i) => {
    let wrap = host.children[i] as HTMLLabelElement | undefined;
    if (!wrap) host.appendChild((wrap = seriesSwatch(i)));
    const input = wrap.firstElementChild as HTMLInputElement;
    // Shown as #rrggbb, which is all a colour picker takes ("#abc" or "red" would
    // read as black). Display only: `state.seriesColors` keeps the spelling it was
    // given, and a colour that cannot be read leaves the picker as it was.
    const colour = displayHex(swatchColour(i, palette));
    // Not written when it already shows it: a picker being dragged is the one
    // input that gets read back here, and it has just said what it holds.
    if (colour && input.value !== colour) input.value = colour;
    const caption = wrap.lastChild as Text;
    if (caption.data !== name) caption.data = name;
  });
  while (host.children.length > names.length) host.lastElementChild?.remove();
}

/**
 * The canvas colour an SVG is painted on. Forcing white here put a dark-theme
 * config's light text on a white rect (1.13:1 contrast) in the preview AND in
 * both downloads, while insertSceneIntoSlide drops the same shapes onto the real
 * (dark) slide with no background rect at all — canvas != export. Default charts
 * are byte-identical: style.background already defaults to #ffffff.
 */
export const canvasColor = (cfg: ChartConfig) => cfg.style?.background ?? "#ffffff";

/**
 * Draw the preview from the pane's state — and nothing else. `renderPreviewNow`
 * is this plus the auto-update arm; the split is for a caller that has just
 * learned the state from the slide and must not push it straight back.
 */
export function drawPreview() {
  try {
    // Whatever moved the palette or the sheet reaches here, so the pickers are
    // brought level in the one place every such change passes through.
    syncSeriesSwatches();
    const cfg = currentConfig();
    const scene = buildPaneScene(cfg);
    preview.innerHTML = sceneToSvg(scene, { background: canvasColor(cfg) });
  } catch (err) {
    // textContent, not innerHTML: the error message can carry config-derived
    // strings, and an innerHTML sink here would be a second injection path.
    preview.replaceChildren();
    const p = document.createElement("p");
    p.className = "hint";
    p.textContent =
      err instanceof SceneTooLargeError
        ? t(SCENE_TOO_LARGE)
        : t("Could not render: {error}", { error: err instanceof Error ? err.message : String(err) });
    preview.appendChild(p);
  }
}

function renderPreviewNow() {
  drawPreview();
  maybeAutoUpdate();
}

/**
 * Coalesce preview renders onto a trailing timer. Every control and every
 * datasheet keystroke calls renderPreview(); each render is a full
 * buildChart()+sceneToSvg()+innerHTML reparse, so firing one per keystroke was
 * measurable jank on a large sheet. A short trailing debounce collapses a burst
 * of edits into a single render of the final state. (snapshot() stays
 * synchronous — undo granularity depends on it.)
 */
let renderTimer: ReturnType<typeof setTimeout> | undefined;

export function renderPreview() {
  editMade();
  clearTimeout(renderTimer);
  // Undefined again once it has fired, so a pending render can be asked about:
  // see `autoUpdateOnItsWay`.
  renderTimer = setTimeout(() => {
    renderTimer = undefined;
    renderPreviewNow();
  }, 80);
}

export function renderActionState() {
  const insertBtn = $("insert") as HTMLButtonElement;
  insertBtn.textContent = state.editTarget ? "Update chart" : "Insert into slide";
  ($("insert-new") as HTMLButtonElement).style.display = state.editTarget ? "" : "none";
  // This label is rewritten every time the edit target changes — long after
  // localizePane translated the pane — so it has to be re-translated or it
  // reverts to English. localizeTree only looks at descendants, hence the
  // parent.
  if (insertBtn.parentElement) localizeTree(insertBtn.parentElement);
}

/**
 * Whether Auto-update is going to push the pane's edit without the person doing
 * anything more: the box is ticked and either the push is armed, or the edit's
 * render is still waiting out its debounce and arms it when it runs
 * (`renderPreviewNow`). Ticking the box on its own arms nothing, so an edit typed
 * with the box clear is not on its way however the box reads now.
 */
export function autoUpdateOnItsWay(): boolean {
  if (!($("auto-update") as HTMLInputElement | null)?.checked) return false;
  return autoUpdateArmed() || renderTimer !== undefined;
}

/** Drop the debounced redraw: the caller is about to draw the preview itself. */
export function cancelPendingRender(): void {
  clearTimeout(renderTimer);
  renderTimer = undefined;
}
