import { buildPaneScene } from "./guarded-build";
import { carriedRowRoles, pinnedOnTable } from "../core/chart";
import { BAND_ROW } from "../core/layout/line-draw";
import { clipDeckText } from "../core/deck-text";
import { calendarRepeated } from "../core/layout/heatmap";
import { tilemapRepeated, tilemapUnmatched } from "../core/layout/tilemap-layouts";
import { PALETTES } from "../core/style";
import type { ChartConfig } from "../core/types";
import { SCENE_TOO_LARGE, SceneTooLargeError } from "../render/scene-limit";
import { sceneToSvg } from "../render/svg";
import { drawsNoMarks } from "../core/scene";
import { NO_MARKS_NOTES_OF_THE_PANE } from "./no-marks";
import { autoUpdateArmed, maybeAutoUpdate } from "./auto-update";
import { dropNote, editMade, note } from "./status";
import { $, preview, optionsHost } from "./dom";
import { endColourPick, recordColourPick } from "./history";
import { localizeTree, t, tn } from "./i18n";
import { namesList } from "./same-scale-failures";
import { currentConfig, mergedStyle, state } from "./pane-state";
import { colourItems } from "./colour-items";
import { displayHex } from "./colour-display";
import { seriesNamesOf } from "./sheet-model";

/**
 * The live preview and what hangs off it: the debounced redraw, the Update /
 * Insert button's label, and the per-series colour swatches (which are redrawn
 * with every preview because the sheet decides how many series there are).
 *
 * `renderTimer` is module state and a single instance — the one debounce every
 * edit in the pane coalesces onto.
 */

/**
 * One colour picker. Its index is its position for good: the list is kept to
 * `colourItems()` (the series, boxes, violins or groups the kind colours) by
 * `syncSeriesSwatches`, so swatch `i` is item `i` however many rows come and go.
 */
function seriesSwatch(i: number): HTMLLabelElement {
  const wrap = document.createElement("label");
  const input = document.createElement("input");
  input.type = "color";
  input.addEventListener("input", () => {
    colourItems()[i]?.set(input.value);
    recordColourPick(i);
    renderPreview();
  });
  input.addEventListener("change", endColourPick);
  // The caption is the text node `syncSeriesSwatches` rewrites.
  wrap.append(input, "");
  return wrap;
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
  const items = colourItems();
  const palette = mergedStyle()?.palette ?? PALETTES.Default;
  // Held in an array: a violin lists one swatch per category (4096 at the cap), and indexing the live `children`
  // collection is a walk of the list in some DOMs, which made this loop quadratic.
  const swatches = Array.from(host.children) as HTMLLabelElement[];
  // New ones go in together at the end, where they all belong: one insertion, not one per swatch.
  const added = document.createDocumentFragment();
  items.forEach((item, i) => {
    const name = item.caption;
    let wrap = swatches[i] as HTMLLabelElement | undefined;
    if (!wrap) added.appendChild((wrap = swatches[i] = seriesSwatch(i)));
    const input = wrap.firstElementChild as HTMLInputElement;
    // Shown as #rrggbb, which is all a colour picker takes ("#abc" or "red" would
    // read as black). Display only: `state.seriesColors` keeps the spelling it was
    // given, and a colour that cannot be read leaves the picker as it was.
    const colour = displayHex(item.shown(palette));
    // Not written when it already shows it: a picker being dragged is the one
    // input that gets read back here, and it has just said what it holds.
    if (colour && input.value !== colour) input.value = colour;
    const caption = wrap.lastChild as Text;
    if (caption.data !== name) caption.data = name;
  });
  host.appendChild(added);
  while (swatches.length > items.length) swatches.pop()?.remove();
}

/**
 * SAY WHEN A ROW OF THE SHEET IS NOT DRAWN AS A SERIES. A series called "Error" or "Target" (a stack of OK / Warning /
 * Error counts) is the engine's error bars or target marks and vanished from the chart without a word. The line sits
 * under the preview, quiet, and is rewritten with every redraw: no live region, and the text is touched only when it
 * changes, so it is read out once and goes with the row. Which rows are taken out is the engine's own decision.
 */
export function syncCarriedRowHint(): void {
  const el = document.getElementById("carried-row-hint");
  if (!el) return;
  const names = seriesNamesOf(state.sheet);
  const roles = carriedRowRoles(state.kind, names);
  // Only a line chart shades the band, and only from both rows: an area chart (or a lone row) takes them out and draws nothing.
  const bounds = names.map((n) => BAND_ROW.exec(n.trim())?.[1]?.toLowerCase());
  const bandDrawn = state.kind === "line" && bounds.includes("low") && bounds.includes("high");
  const text = names
    .flatMap((name, i) => {
      if (roles[i] === "error")
        return [
          t('The row "{name}" is drawn as error bars, not as a series. Rename it to draw it as a series.', {
            name: name.trim(),
          }),
        ];
      if (roles[i] === "target")
        return [
          t('The row "{name}" is drawn as target marks, not as a series. Rename it to draw it as a series.', {
            name: name.trim(),
          }),
        ];
      if (roles[i] === "band" && !bandDrawn)
        return [
          t(
            'The row "{name}" is not drawn: a line chart shades a band from a "Band low" and a "Band high" row. Rename it to draw it as a series.',
            { name: name.trim() },
          ),
        ];
      if (roles[i] === "band" && bounds.indexOf(bounds[i]) < i)
        return [
          t(
            'The row "{name}" is not drawn: the band takes the first row of that name. Rename it to draw it as a series.',
            {
              name: name.trim(),
            },
          ),
        ];
      return [];
    })
    .join(" ");
  if (el.textContent !== text) el.textContent = text;
  el.hidden = !text;
}

/**
 * SAY WHEN A TILE MAP LEAVES CATEGORIES OUT. A category that names no tile (a typo, a country by its name) is not drawn, and
 * the map looked complete without it. Quiet under the preview, like `syncCarriedRowHint`: rewritten with every redraw, the
 * text touched only when it changes. Names come from the sheet, so they are cut short and few. No `cfg` (a preview that could not be
 * drawn, or is paused) clears the line: it would otherwise stay under a preview it does not describe.
 */
export function syncUnmatchedRegionsHint(cfg?: ChartConfig): void {
  const el = document.getElementById("unmatched-regions-hint");
  if (!el) return;
  const names = cfg ? tilemapUnmatched(cfg) : [];
  const twice = cfg ? [...tilemapRepeated(cfg), ...calendarRepeated(cfg)].map((n) => clipDeckText(n, 24)) : [];
  const unmatched = names.length
    ? tn(
        names.length,
        "1 category matches no tile of the map and is not drawn: {which}.",
        "{n} categories match no tile of the map and are not drawn: {which}.",
        {
          n: names.length,
          which: namesList(
            names.map((n) => clipDeckText(n, 24)),
            3,
          ),
        },
      )
    : "";
  const repeated = twice.length
    ? t("Listed more than once: {which}. The last value of each is drawn.", { which: namesList(twice, 3) })
    : "";
  const text = [unmatched, repeated].filter(Boolean).join(" ");
  if (el.textContent !== text) el.textContent = text;
  el.hidden = !text;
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
 * A pinned sparkline that became a table of them (a row was added) is not drawn on that scale: the pane lets go of it, as it
 * does on opening one. The row may be gone again a moment later (undone, or a target row half typed): then the pin is back,
 * unless the user has set a scale since.
 */
function dropTablePin(): void {
  const held = state.tablePin;
  if (state.scaleMin !== "" || state.scaleMax !== "") state.tablePin = undefined;
  else if (held) Object.assign(state, held);
  if (state.scaleAutoMax === undefined) return;
  const { scaleMin, scaleMax, scaleAutoMin, scaleAutoMax } = state;
  const table = pinnedOnTable(currentConfig());
  state.tablePin = table ? { scaleMin, scaleMax, scaleAutoMin, scaleAutoMax } : undefined;
  if (table) Object.assign(state, { scaleMin: "", scaleMax: "", scaleAutoMin: undefined, scaleAutoMax: undefined });
  if (table === !!held) return;
  for (const key of ["scaleMin", "scaleMax"] as const) {
    const box = optionsHost.querySelector<HTMLInputElement>(`input[data-number-key="${key}"]`);
    if (box) box.value = state[key];
  }
}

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
    syncCarriedRowHint();
    dropTablePin();
    const cfg = currentConfig();
    const scene = buildPaneScene(cfg);
    syncUnmatchedRegionsHint(cfg);
    preview.innerHTML = sceneToSvg(scene, { background: canvasColor(cfg) });
    // The preview is current again, so a note that it was paused no longer holds.
    dropNote(PREVIEW_PAUSED_NOTE);
    // A refusal that the chart had nothing to draw is no longer true once the pane draws something, push or no push.
    if (!drawsNoMarks(scene)) for (const refusal of NO_MARKS_NOTES_OF_THE_PANE) dropNote(refusal);
  } catch (err) {
    // textContent, not innerHTML: the error message can carry config-derived
    // strings, and an innerHTML sink here would be a second injection path.
    preview.replaceChildren();
    syncUnmatchedRegionsHint();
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

/**
 * Cells past which an edit no longer redraws the preview by itself. Drawing re-derives the whole chart from the
 * sheet (`sheetToData`: a million cell parses at 256 series x 4096 categories), and that ran after every keystroke, so
 * the next one waited behind it. Update still writes the whole, exact chart: it reads the sheet itself.
 */
export const PREVIEW_PAUSE_CELLS = 100_000;
/** Worded for both buttons: the pane says "Insert into slide" until a chart is being edited, then "Update chart". */
export const PREVIEW_PAUSED_NOTE = "Preview paused for a chart this large; Insert or Update draws it.";

/** Whether the sheet is too large to redraw on every edit. Counts the header row's width: cheap, and rows are rectangular. */
function previewPaused(): boolean {
  const cells = state.sheet.cells;
  return cells.length * (cells[0]?.length ?? 0) > PREVIEW_PAUSE_CELLS;
}

/**
 * A datasheet edit asks for a redraw. Past `PREVIEW_PAUSE_CELLS` it gets none, and no auto-update push either (both
 * would re-derive the whole chart): what is on screen stays the chart as it was, and a note says so. Opening a
 * chart and every other control still go through `renderPreview`, which always draws.
 */
export function renderPreviewForEdit() {
  if (!previewPaused()) return renderPreview();
  editMade();
  clearTimeout(renderTimer);
  renderTimer = undefined;
  note(PREVIEW_PAUSED_NOTE);
  // The preview stays as it was, but what the sheet says about its rows is current.
  syncCarriedRowHint();
  syncUnmatchedRegionsHint();
}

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
