import { cellCount, PREVIEW_PAUSE_CELLS } from "./sheet-data-memo";
import { buildPaneScene } from "./guarded-build";
import { carriedRowRoles, scaleUnused, pinnedOnTable } from "../core/chart";
import { BAND_ROW } from "../core/layout/line-draw";
import { drawsBump, drawsSlope, drawsSparkline } from "../core/layout/line";
import { clipDeckText } from "../core/deck-text";
import { calendarRepeated } from "../core/layout/heatmap";
import { tilemapRepeated } from "../core/layout/tilemap";
import { tilemapUnmatched } from "../core/layout/tilemap-layouts";
import { PALETTES } from "../core/style";
import type { ChartConfig } from "../core/types";
import { SCENE_TOO_LARGE, SceneTooLargeError } from "../render/scene-limit";
import { sceneToSvg } from "../render/svg";
import { drawsNothing } from "../core/named-rows";
import { NO_MARKS_NOTES_OF_THE_PANE } from "./no-marks";
import { autoUpdateArmed, maybeAutoUpdate } from "./auto-update";
import { dropNote, editMade, note } from "./status";
import { $, preview, optionsHost } from "./dom";
import { endColourPick, recordColourPick } from "./history";
import { localizeTree, t, tn } from "./i18n";
import { refreshNumberBoxes } from "./number-box-values";
import { renderSelectionBanner } from "./selection-banner";
import { namesList } from "./same-scale-failures";
import { currentConfig, mergedStyle, state } from "./pane-state";
import { colourItems } from "./colour-items";
import { displayHex } from "./colour-display";
import { categoriesOf, seriesNamesOf } from "./sheet-model";

/**
 * The live preview and what hangs off it: the debounced redraw, the Update / Insert button's label, and the per-series colour
 * swatches. `renderTimer` is the one debounce every edit in the pane coalesces onto.
 */

/** One colour picker. Its index is its position for good: `syncSeriesSwatches` keeps the list to `colourItems()`, so swatch `i` is item `i`. */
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
 * Keep the colour pickers on the sheet's series: their count, captions and shown colours, redone with every preview because the sheet
 * decides how many series there are. Reconciled in place by position, so swatch `i` keeps its element (focus, an open picker) and only
 * its caption, colour and the list's length change. The colour shown is the one the chart draws: the series' own pick, else the
 * palette's colour for its position, via `mergedStyle` so a loaded chart's custom palette counts.
 */
export function syncSeriesSwatches(): void {
  const host = optionsHost.querySelector<HTMLElement>(".series-colors");
  if (!host) return;
  const items = colourItems();
  const palette = mergedStyle()?.palette ?? PALETTES.Default;
  // Held in an array: indexing the live `children` collection walks the list in some DOMs, which made this loop quadratic (a violin
  // has one swatch per category).
  const swatches = Array.from(host.children) as HTMLLabelElement[];
  // New ones go in together at the end, where they all belong: one insertion, not one per swatch.
  const added = document.createDocumentFragment();
  items.forEach((item, i) => {
    const name = item.caption;
    let wrap = swatches[i] as HTMLLabelElement | undefined;
    if (!wrap) added.appendChild((wrap = swatches[i] = seriesSwatch(i)));
    const input = wrap.firstElementChild as HTMLInputElement;
    // Shown as #rrggbb, which is all a colour picker takes ("#abc" or "red" would read as black). Display only: `state.seriesColors`
    // keeps the spelling it was given, and a colour that cannot be read leaves the picker as it was.
    const colour = displayHex(item.shown(palette));
    // Not written when it already shows it: a picker being dragged is read back here, and has just said what it holds.
    if (colour && input.value !== colour) input.value = colour;
    const caption = wrap.lastChild as Text;
    if (caption.data !== name) caption.data = name;
  });
  host.appendChild(added);
  while (swatches.length > items.length) swatches.pop()?.remove();
}

/**
 * Say when a row of the sheet is not drawn as a series: one called "Error" or "Target" is the engine's error bars or target marks and
 * would vanish without a word. The line sits quiet under the preview, rewritten with every redraw and touched only when the text
 * changes. It is no live region: a screen reader meets it on the way through the pane, and is not told of each change. Which rows are taken out is the engine's own decision.
 */
function syncCarriedRowHint(): void {
  const el = document.getElementById("carried-row-hint");
  if (!el) return;
  const names = seriesNamesOf(state.sheet);
  const roles = carriedRowRoles(state.kind, names);
  // Only a plain line chart shades the band, and only from both rows: an area, slope or bump chart, a sparkline and a lone
  // row take them out and draw nothing.
  const bounds = names.map((n) => BAND_ROW.exec(n.trim())?.[1]?.toLowerCase());
  // Not `currentConfig()`: this runs on every edit of a sheet too large to read whole.
  const cfg = {
    kind: state.kind,
    decorations: state.decorations,
    data: { categories: categoriesOf(state.sheet), series: [] },
    width: 0,
    height: 0,
  };
  const shaded = cfg.kind === "line" && !drawsSparkline(cfg) && !drawsSlope(cfg) && !drawsBump(cfg);
  const bandDrawn = shaded && bounds.includes("low") && bounds.includes("high");
  // A bump chart draws ranks: it takes these rows out and draws nothing for them.
  const ranked = !drawsSparkline(cfg) && !drawsSlope(cfg) && drawsBump(cfg);
  const text = names
    .flatMap((name, i) => {
      if (ranked && (roles[i] === "error" || roles[i] === "target"))
        return [
          t(
            'The row "{name}" is not drawn: a bump chart draws ranks, which have no error bars or target marks. Rename it to draw it as a series.',
            { name: name.trim() },
          ),
        ];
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
            'The row "{name}" is not drawn: a plain line chart (no slope, bump or sparkline) shades a band from a "Band low" and a "Band high" row. Rename it to draw it as a series.',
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
 * Say when a tile map leaves categories out: one that names no tile (a typo, a country by its name) is not drawn. The same for a set
 * end of the axis the chart is drawn without. Quiet under the
 * preview like `syncCarriedRowHint`. Names come from the sheet, so they are cut short and few. No `cfg` (a preview that could not be
 * drawn, or is paused) clears the line, which would otherwise stay under a preview it does not describe.
 */
function syncUnmatchedRegionsHint(cfg?: ChartConfig): void {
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
  const unused =
    cfg && scaleUnused(cfg) ? t("The axis scale you set is not used: this chart cannot be drawn on it.") : "";
  const text = [unmatched, repeated, unused].filter(Boolean).join(" ");
  if (el.textContent !== text) el.textContent = text;
  el.hidden = !text;
}

/**
 * The canvas colour an SVG is painted on: the config's own background, so a dark-theme config's light text is not put on a white
 * rect in the preview and the downloads (the slide insert paints no background rect at all).
 */
export const canvasColor = (cfg: ChartConfig) => cfg.style?.background ?? "#ffffff";

/**
 * A pinned sparkline that became a table of them (a row was added) is not drawn on that scale: the pane lets go of it, as it
 * does on opening one. The row may be gone again a moment later (undone, or a target row half typed): then the pin is back,
 * unless the user has set a scale since.
 */
function dropTablePin(): void {
  const held = state.tablePin;
  const was = { scaleMin: state.scaleMin, scaleMax: state.scaleMax };
  if (state.scaleMin !== "" || state.scaleMax !== "") state.tablePin = undefined;
  else if (held) Object.assign(state, held);
  if (state.scaleAutoMax === undefined) return;
  const { scaleMin, scaleMax, scaleAutoMin, scaleAutoMax } = state;
  const table = pinnedOnTable(currentConfig());
  state.tablePin = table ? { scaleMin, scaleMax, scaleAutoMin, scaleAutoMax } : undefined;
  if (table) Object.assign(state, { scaleMin: "", scaleMax: "", scaleAutoMin: undefined, scaleAutoMax: undefined });
  if (table === !!held) return;
  refreshNumberBoxes(was);
}

/** The previews beside the chart's own that are drawn in the pane's style (the elements, the agenda), and the style they were last drawn in. */
const styledPreviews: (() => void)[] = [];
let styleDrawn: string | undefined;

/** `paint` draws a preview in the pane's style: draw it now, and again whenever that style has changed. */
export function paintInPaneStyle(paint: () => void): void {
  styledPreviews.push(paint);
  paint();
}

/** Whatever changes the pane's style draws the chart's preview, so this is asked there and not of each thing that changes it. */
function repaintStyledPreviews(): void {
  const style = JSON.stringify(mergedStyle());
  if (style === styleDrawn) return;
  styleDrawn = style;
  for (const paint of styledPreviews) paint();
}

/**
 * Draw the preview from the pane's state and nothing else. `renderPreviewNow` adds the auto-update arm; the split is for a caller
 * that has just learned the state from the slide and must not push it straight back.
 */
export function drawPreview() {
  try {
    // Whatever moved the palette or the sheet reaches here, so the pickers are brought level in this one place.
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
    if (!drawsNothing(scene, cfg)) for (const refusal of NO_MARKS_NOTES_OF_THE_PANE) dropNote(refusal);
  } catch (err) {
    // textContent, not innerHTML: the error message can carry config-derived strings.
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
  repaintStyledPreviews();
}

function renderPreviewNow() {
  drawPreview();
  maybeAutoUpdate();
}

/**
 * Coalesce preview renders onto a trailing timer: every control and datasheet keystroke calls renderPreview(), and each render is a
 * full build + sceneToSvg + innerHTML reparse. `snapshot()` stays synchronous, because undo granularity depends on it.
 */
let renderTimer: ReturnType<typeof setTimeout> | undefined;

/** Worded for both buttons: the pane says "Insert into slide" until a chart is being edited, then "Update chart". */
const PREVIEW_PAUSED_NOTE = "Preview paused for a chart this large; Insert or Update draws it.";

/** Whether the sheet is too large to redraw on every edit. Counts the header row's width: cheap, and rows are rectangular. */
function previewPaused(): boolean {
  return cellCount(state.sheet) > PREVIEW_PAUSE_CELLS;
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
  // Undefined again once it has fired, so a pending render can be asked about: see `autoUpdateOnItsWay`.
  renderTimer = setTimeout(() => {
    renderTimer = undefined;
    renderPreviewNow();
  }, 80);
}

/** What the pane offers to do with the chart it holds; for whoever changes `state.editTarget`. */
export function renderActionState() {
  const insertBtn = $("insert") as HTMLButtonElement;
  insertBtn.textContent = state.editTarget ? "Update chart" : "Insert into slide";
  ($("insert-new") as HTMLButtonElement).style.display = state.editTarget ? "" : "none";
  // Rewritten after `localizePane` ran, so it must be re-translated; `localizeTree` only looks at descendants, hence the parent.
  if (insertBtn.parentElement) localizeTree(insertBtn.parentElement);
  renderSelectionBanner();
}

/**
 * Whether Auto-update is going to push the pane's edit without the person doing anything more: the box is ticked and either the push
 * is armed, or the edit's render is still waiting out its debounce and arms it when it runs. Ticking the box arms nothing, so an edit
 * typed with the box clear is not on its way.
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
