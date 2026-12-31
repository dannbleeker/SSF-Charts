import { DEFAULT_DECOR, PALETTES } from "../core/style";
import type { Decorations } from "../core/types";
import { loadThemePalette } from "../render/powerpoint";
import { localeTag } from "../core/format";
import { SCALE_KINDS, drawsStackedPareto } from "../core/chart";
import { drawsBump } from "../core/layout/line";
import { drawsLogAxis } from "../core/layout/frame";
import { isPareto } from "../core/authored-number";
import { CHART_KINDS } from "../core/samples";
import { optionsHost } from "./dom";
import { syncHostOnlyButtons } from "./host-buttons";
import { localizeTree, t } from "./i18n";
import { spellNumber } from "./cell-number";
import { dropLogFoot, numberPair, ownLabel, respellNumberBoxes } from "./number-boxes";
import { readBreaks, showBreaks, wireBreakBox } from "./line-breaks";
import { cellCount, PREVIEW_PAUSE_CELLS } from "./sheet-data-memo";
import { categoriesOf, seriesNamesOf } from "./sheet-model";
import { currentConfig, OWN_PALETTE, state, styleSources, valueLinesOf, type AppState } from "./pane-state";
import { renderPreview, syncSeriesSwatches } from "./preview";
import { listedNudges, placeListedNudges } from "./index-shift";
import { layOutValueLines, valueListHint, valueSeparator } from "./value-lines";

/**
 * The options panel: the five collapsible groups (Labels, Axes & scale,
 * Analysis, Layout, Colours & style) and the controls inside them. Each control
 * writes straight into `state` and asks for a preview; none talks to PowerPoint.
 */

/** One collapsible Format group (Labels / Axes / Analysis / Layout / Colours). */
interface OptGroup {
  details: HTMLDetailsElement;
  togs: HTMLDivElement;
  body: HTMLDivElement;
}

const FGROUP_ICON: Record<string, string> = {
  labels: '<path d="M3 4h10M8 4v9" stroke-linecap="round"/>',
  axes: '<path d="M4 3v10h9M4 10l3-3 2 2 4-4" stroke-linecap="round" stroke-linejoin="round"/>',
  analysis: '<path d="M3 12l4-4 2 2 5-6M11 4h3v3" stroke-linecap="round" stroke-linejoin="round"/>',
  layout: '<rect x="3" y="3" width="10" height="10" rx="1.5"/><path d="M3 8h10M8 3v10" stroke-width="1.1"/>',
  colours: '<circle cx="8" cy="8" r="5"/><path d="M8 3a5 5 0 010 10z" fill="currentColor" stroke="none"/>',
};

function optGroup(name: string, iconKey: string): OptGroup {
  const details = document.createElement("details");
  details.className = "fgroup";
  // What `renderOptions` keys the open state on across a rebuild.
  details.dataset.group = iconKey;
  const summary = document.createElement("summary");
  summary.innerHTML =
    `<svg class="fgroup-ico" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true">${FGROUP_ICON[iconKey]}</svg>` +
    `<span class="fgroup-head"><span class="fgroup-name">${name}</span><span class="fgroup-count"></span></span><span class="fgroup-chev"></span>`;
  const body = document.createElement("div");
  body.className = "fgroup-body";
  const togs = document.createElement("div");
  togs.className = "togs";
  body.appendChild(togs);
  details.append(summary, body);
  return { details, togs, body };
}

/** Reflect each group's enabled-checkbox count in its "N on" pill. */
export function updateGroupCounts() {
  for (const g of optionsHost.querySelectorAll<HTMLDetailsElement>(".fgroup")) {
    const on = g.querySelectorAll<HTMLInputElement>('input[type="checkbox"]:checked').length;
    const pill = g.querySelector(".fgroup-count");
    if (pill) {
      pill.textContent = on ? `${on} on` : "";
      pill.classList.toggle("zero", on === 0);
    }
  }
}

/** The label locales the pane offers by name. */
const LABEL_LOCALES = ["en-US", "de-DE", "fr-FR", "da-DK"];

/**
 * Fill the label-locale `<select>` so that it names the locale that is IN FORCE, including one outside the four
 * offered (`de_DE`, `en-GB`).
 *
 * The match is on the engine's own reading: `localeTag`, then Intl's canonical form (which settles case). A tag the
 * list does not carry gets an option of its own, kept until the next rebuild. A tag Intl rejects (or an empty one) is
 * en-US to the engine, so the control says en-US. It names the TAG, not always the printed locale: Intl accepts a
 * well-formed tag with no data (`xx-YY`) and the engine then prints in the host's default.
 *
 * Only the CONTROL is respelled: `state.locale` keeps what was loaded and is what `currentConfig` writes.
 */
function fillLocaleSelect(sel: HTMLSelectElement, locale: string): void {
  let tag = "en-US";
  try {
    tag = Intl.getCanonicalLocales(localeTag(locale))[0] ?? tag;
  } catch {
    /* a tag Intl rejects is en-US to the engine too */
  }
  for (const v of LABEL_LOCALES.includes(tag) ? LABEL_LOCALES : [...LABEL_LOCALES, tag]) {
    const opt = document.createElement("option");
    opt.value = v;
    opt.textContent = v;
    sel.appendChild(opt);
  }
  sel.value = tag;
}

/**
 * Tick or untick "Datamark axis (ticks only)", which shares `valueAxis` with the "Value axis" box: the field is false,
 * true or "datamarks", and the datamark style REPLACES a plain axis. The axis the chart had is remembered when the
 * style takes it and given back when it is dropped.
 */
function setDatamarkAxis(d: Partial<Decorations>, on: boolean): void {
  if (on) state.axisUnderDatamarks = d.valueAxis === true;
  d.valueAxis = on ? "datamarks" : state.axisUnderDatamarks;
}

type Decor = typeof state.decorations;

/**
 * Whether a decoration is DRAWN, which is what its checkbox has to show: the engine default when the config is
 * silent, except the waterfall's total bars, which follow `totals` where it is set and `segmentLabels` otherwise.
 */
function shownDecoration(kind: string, d: Partial<Decorations>, key: keyof Decorations): boolean {
  if (key === "totals" && kind === "waterfall") {
    return !!(d.totals ?? d.segmentLabels ?? DEFAULT_DECOR.segmentLabels);
  }
  return !!(d[key] ?? DEFAULT_DECOR[key]);
}
type Groups = Record<"labels" | "axes" | "analysis" | "layout" | "colours", OptGroup>;

const EVERY_KIND: readonly string[] = CHART_KINDS.map((k) => k.kind);
const allExcept = (...skip: string[]): readonly string[] => EVERY_KIND.filter((k) => !skip.includes(k));

/** The kinds with a value scale. */
const VALUE_AXIS_KINDS: readonly string[] = [
  "stacked",
  "clustered",
  "stacked100",
  "waterfall",
  "mekko",
  "line",
  "area",
  "butterfly",
  "combo",
  "boxplot",
  "violin",
  "candlestick",
];
/** The kinds with real category anchors on an upright value scale: arrows and the axis title work there. */
const UPRIGHT_KINDS: readonly string[] = VALUE_AXIS_KINDS.filter((k) => k !== "butterfly");

/** The kinds that draw that scale; a Marimekko prints none. */
const AXIS_TOGGLE_KINDS: readonly string[] = VALUE_AXIS_KINDS.filter((k) => k !== "mekko");

/** The controls the panel offers only where the engine reads them. See `CONTROL_KINDS`. */
export type PaneControl =
  | "segmentLabels"
  | "seriesLabels"
  | "totals"
  | "grandTotal"
  | "categoryAxis"
  | "valueAxis"
  | "datamarkAxis"
  | "gridlines"
  | "connectors"
  | "hundredPercentNote"
  | "horizontal"
  | "grouping"
  | "decimals"
  | "suffix"
  | "cagr"
  | "difference"
  | "differenceSeries"
  | "valueLines"
  | "segmentOrder"
  | "scale"
  | "axisBreak"
  | "axisTitle"
  | "logScale"
  | "palette";

/**
 * CONTROL -> THE KINDS WHOSE ENGINE READS IT. A control a kind never reads is not built for that kind (a box that does
 * nothing looks broken).
 *
 * Where a control works only on some data of a kind the kind is LISTED: the number-format controls on the violin and
 * the candlestick (numbers print only with the value axis on), the radar's thousands separator, a flat sunburst's
 * number format (a grouped one prints no values), a grouped box plot's, a glyph tile map's and a stacked waterfall's
 * series labels, and a combo's log scale (only a clustered combo base reads it). The data variants are in
 * test/options-panel-no-dead-controls.test.ts.
 *
 * Hiding a control changes nothing about a chart that already carries the field: it is kept and exported as it was.
 */
export const CONTROL_KINDS: Record<PaneControl, readonly string[]> = {
  segmentLabels: allExcept("area", "radar", "waffle", "violin", "candlestick"),
  seriesLabels: [
    "stacked",
    "clustered",
    "stacked100",
    "mekko",
    "line",
    "area",
    "butterfly",
    "combo",
    "radar",
    "waffle",
    "boxplot",
    "tilemap",
    "waterfall",
  ],
  totals: ["stacked", "clustered", "waterfall", "combo"],
  grandTotal: ["stacked", "clustered", "combo"],
  categoryAxis: allExcept("scatter", "bubble", "gantt", "pie", "doughnut", "tilemap", "waffle", "treemap", "sunburst"),
  valueAxis: AXIS_TOGGLE_KINDS,
  datamarkAxis: AXIS_TOGGLE_KINDS,
  gridlines: AXIS_TOGGLE_KINDS,
  connectors: ["stacked", "stacked100", "combo"],
  hundredPercentNote: ["stacked100", "pie", "doughnut"],
  horizontal: ["stacked", "clustered", "stacked100", "waterfall", "mekko", "line", "area", "combo", "boxplot"],
  grouping: allExcept("waffle"),
  decimals: allExcept("waffle"),
  suffix: allExcept("waffle"),
  cagr: UPRIGHT_KINDS,
  difference: UPRIGHT_KINDS,
  differenceSeries: ["stacked", "clustered", "stacked100", "mekko", "line", "area", "combo"],
  valueLines: ["stacked", "clustered", "waterfall", "line", "area", "combo", "boxplot", "violin", "candlestick"],
  segmentOrder: ["stacked", "clustered", "stacked100", "combo", "mekko", "area"],
  scale: SCALE_KINDS,
  axisBreak: ["stacked", "clustered", "waterfall", "combo"],
  axisTitle: UPRIGHT_KINDS,
  logScale: ["clustered", "line", "combo"],
  // The candlestick's up is a fixed green and its down the style's negative colour; it reads no palette colour.
  palette: allExcept("candlestick"),
};

/**
 * WHY THE NUMBER-FORMAT CONTROLS WOULD CHANGE NOTHING, or undefined when they would. A sunburst whose categories name
 * a parent ("EMEA | Nordics") draws names and no values, so its decimals, suffix and thousands separator do nothing.
 * They are disabled with this reason, and keep the value typed.
 */
export function numberFormatDeadReason(kind: string, categories: () => readonly string[]): string | undefined {
  if (kind === "sunburst" && categories().some((c) => c.includes("|")))
    return "Not used here: a sunburst with parent names (A | B) prints no values.";
  return undefined;
}

/**
 * WHY THESE CONTROLS WOULD CHANGE NOTHING ON A SIDEWAYS CHART, or undefined when they would. The engine skips its
 * decoration stage when Horizontal is on (chart.ts `skipDecor`), so the Grand total, the CAGR and Difference arrows and
 * the Value lines are not drawn, and the value axis is never broken or logarithmic. The controls are disabled with
 * this reason and keep what was set. A kind that cannot rotate ignores Horizontal, so nothing is greyed for it.
 */
function sidewaysDeadReason(kind: string, horizontal: boolean): string | undefined {
  return horizontal && CONTROL_KINDS.horizontal.includes(kind)
    ? "Greyed-out controls are not used on a sideways chart. Switch Horizontal off to use them; what is set is kept."
    : undefined;
}

/** A logarithmic axis is never broken, so the break boxes say so while Log scale is ticked on a chart that draws one. */
function logDeadReason(): string | undefined {
  const columns = state.kind === "clustered" || (state.kind === "combo" && state.extras.combo?.columns === "clustered");
  if (!state.logScale || state.horizontal || !columns || paretoDeadReason()) return undefined;
  // The engine's own answer: a chart with nothing over zero keeps an ordinary axis, which can be broken. A sheet too large
  // to preview is not read whole on each key for it.
  return cellCount(state.sheet) > PREVIEW_PAUSE_CELLS || drawsLogAxis(currentConfig())
    ? "A logarithmic axis is never broken."
    : undefined;
}

/** A Pareto's bars stack under its line, so the engine draws it no log axis. */
function paretoDeadReason(): string | undefined {
  const asked = isPareto({ kind: state.kind, pareto: state.extras.pareto });
  if (!asked || state.extras.combo?.columns === "clustered") return undefined;
  // A sheet too large to preview is not read whole on each key to ask whether it is split into panels.
  const large = !state.extras.multiples && cellCount(state.sheet) > PREVIEW_PAUSE_CELLS;
  return large || drawsStackedPareto(currentConfig()) ? "A Pareto chart's axis is not logarithmic." : undefined;
}

/** Mark a control, or the row round several, as one a sideways chart ignores (see `syncSidewaysControls`). */
function sidewaysDead<T extends HTMLElement>(el: T): T {
  el.dataset.sidewaysDead = "";
  return el;
}

/**
 * Disable or re-enable the controls a sideways chart ignores, and say why: on each, and in one visible line under its group.
 * Axis break also goes dead on a logarithmic axis, with the reason on its hover title.
 */
function syncSidewaysControls(): void {
  const reason = sidewaysDeadReason(state.kind, state.horizontal);
  for (const el of optionsHost.querySelectorAll<HTMLElement>("[data-sideways-dead]")) {
    const dead =
      reason ??
      (el.dataset.logDead !== undefined ? logDeadReason() : undefined) ??
      (el.dataset.paretoDead !== undefined ? paretoDeadReason() : undefined);
    const inner = el.matches("input, select")
      ? [el]
      : Array.from(el.querySelectorAll<HTMLInputElement>("input, select"));
    for (const box of inner) (box as HTMLInputElement).disabled = !!dead;
    el.title = dead ? t(dead) : "";
  }
  for (const note of optionsHost.querySelectorAll<HTMLElement>(".sideways-reason")) {
    note.textContent = reason ? t(reason) : "";
    note.hidden = !reason;
  }
}

/** Disable or re-enable the number-format controls for the data now in the sheet, and say why. Called when the panel is built and when the sheet changes. */
export function syncDataGatedControls(): void {
  syncSidewaysControls();
  for (const el of optionsHost.querySelectorAll<HTMLInputElement>("input[data-bound]")) setBound(el);
  const reason = numberFormatDeadReason(state.kind, () => categoriesOf(state.sheet));
  for (const el of optionsHost.querySelectorAll<HTMLInputElement | HTMLSelectElement>("[data-nf-control]")) {
    el.disabled = !!reason;
    el.title = reason ? t(reason) : "";
  }
  const hint = optionsHost.querySelector<HTMLElement>(".dead-reason:not(.sideways-reason)");
  if (hint) {
    hint.textContent = reason ? t(reason) : "";
    hint.hidden = !reason;
  }
}

/** Whether the panel offers `control` for `kind`. A kind this table does not know gets every control. */
function offersControl(kind: string, control: PaneControl): boolean {
  // A combo's columns decide what its column controls can do: a 100% or area base has no totals to print.
  const columns = kind === "combo" && COLUMN_CONTROLS.includes(control) ? state.extras.combo?.columns : undefined;
  if (columns && !CONTROL_KINDS[control].includes(columns)) return false;
  return !EVERY_KIND.includes(kind) || CONTROL_KINDS[control].includes(kind);
}

/** The controls a combo's columns read, rather than the overlay. */
const COLUMN_CONTROLS: readonly PaneControl[] = [
  "totals",
  "grandTotal",
  "connectors",
  "valueLines",
  "segmentOrder",
  "axisBreak",
];

/** The checkboxes: one per decoration, plus the datamark-axis, horizontal and thousands-separator boxes, each appended to its own group. */
function addToggles(G: Groups, d: Decor): void {
  const toggles: { key: keyof Decorations & PaneControl; label: string; group: OptGroup }[] = [
    { key: "segmentLabels", label: "Segment labels", group: G.labels },
    { key: "seriesLabels", label: "Series labels", group: G.labels },
    { key: "totals", label: "Column totals", group: G.labels },
    { key: "grandTotal", label: "Grand total", group: G.labels },
    { key: "categoryAxis", label: "Category labels", group: G.labels },
    { key: "valueAxis", label: "Value axis", group: G.axes },
    { key: "gridlines", label: "Gridlines", group: G.axes },
    { key: "connectors", label: "Connector lines", group: G.layout },
    { key: "hundredPercentNote", label: "100% = note", group: G.labels },
  ];
  // Made ahead of the toggles, appended after them: "Value axis" and "Datamark axis" are two boxes over ONE field, so
  // the first has to keep the second in step (see `setDatamarkAxis`).
  const dmCb = document.createElement("input");
  const toggleBoxes = new Map<keyof Decorations, HTMLInputElement>();
  for (const t of toggles) {
    if (!offersControl(state.kind, t.key)) continue;
    const label = document.createElement("label");
    const cb = document.createElement("input");
    cb.type = "checkbox";
    toggleBoxes.set(t.key, cb);
    // The engine's default when the config is silent, not `false`: `buildChart` draws with `{ ...DEFAULT_DECOR,
    // ...cfg.decorations }` and segment, series and category labels default ON. Read-side only: the change handler
    // writes an explicit boolean, so an untouched chart exports unchanged.
    cb.checked = shownDecoration(state.kind, d, t.key);
    cb.addEventListener("change", () => {
      (d as Record<string, unknown>)[t.key] = cb.checked;
      // The waterfall's total bars follow Segment labels while `totals` is silent,
      // so the totals box moves with it instead of describing a chart that is gone.
      if (t.key === "segmentLabels" && state.kind === "waterfall") {
        const tb = toggleBoxes.get("totals");
        if (tb) tb.checked = shownDecoration(state.kind, d, "totals");
      }
      // Unticking "Value axis" over a datamark axis writes `false`, so the datamark box follows.
      dmCb.checked = d.valueAxis === "datamarks";
      renderPreview();
    });
    label.append(cb, t.label);
    if (t.key === "grandTotal") sidewaysDead(label);
    t.group.togs.appendChild(label);
  }

  // Tufte-style datamark axis: tick dashes + labels, no axis line.
  const dm = document.createElement("label");
  dmCb.type = "checkbox";
  dmCb.checked = d.valueAxis === "datamarks";
  dmCb.addEventListener("change", () => {
    setDatamarkAxis(d, dmCb.checked);
    // The "Value axis" box reads the same field and is set here. The panel is NOT rebuilt: that would destroy the box
    // just ticked (focus falls to the page) and shut the Axes group.
    const axisBox = toggleBoxes.get("valueAxis");
    if (axisBox) axisBox.checked = !!(d.valueAxis ?? DEFAULT_DECOR.valueAxis);
    renderPreview();
  });
  dm.append(dmCb, "Datamark axis (ticks only)");
  if (offersControl(state.kind, "datamarkAxis")) G.axes.togs.appendChild(dm);

  // think-cell's rotation handle, as a toggle: column ⇄ bar.
  const rot = document.createElement("label");
  const rotCb = document.createElement("input");
  rotCb.type = "checkbox";
  rotCb.checked = state.horizontal;
  rotCb.addEventListener("change", () => {
    state.horizontal = rotCb.checked;
    dropLogFoot();
    syncSidewaysControls();
    renderPreview();
  });
  rot.append(rotCb, "Horizontal (bar)");
  if (offersControl(state.kind, "horizontal")) G.layout.togs.appendChild(rot);

  // `numberFormat.grouping`: untick it for numbers that are not quantities (a scatter whose X values are years would
  // print "2,015"). Ticked is the default and is spelled by omission (`currentConfig`).
  const grp = document.createElement("label");
  const grpCb = document.createElement("input");
  grpCb.type = "checkbox";
  grpCb.checked = state.grouping;
  grpCb.addEventListener("change", () => {
    state.grouping = grpCb.checked;
    renderPreview();
  });
  grpCb.dataset.nfControl = "grouping";
  grp.append(grpCb, "Thousands separator");
  if (offersControl(state.kind, "grouping")) G.labels.togs.appendChild(grp);
}

/** Analysis: CAGR arrow, difference arrow, and the value lines they can anchor to. */
function addAnalysis(G: Groups, d: Decor, nCats: () => number): void {
  // pairControl only knows from/to, but decorations.cagr also carries the series the arrow is anchored to: carry it, or
  // touching a spinner would switch the arrow to the column totals.
  const cagrSeries = d.cagr?.series;
  if (offersControl(state.kind, "cagr")) {
    G.analysis.body.appendChild(
      sidewaysDead(
        pairControl("CAGR arrow", d.cagr, nCats(), (pair) => {
          d.cagr = pair ? { ...pair, series: cagrSeries } : undefined;
          renderPreview();
        }),
      ),
    );
  }

  // Difference arrow: totals by default, or a level arrow at a series.
  const diff = document.createElement("div");
  diff.className = "wide tickrow";
  const diffCb = document.createElement("input");
  diffCb.type = "checkbox";
  diffCb.checked = !!d.difference;
  const dFrom = numInput((d.difference?.from ?? 0) + 1, 1, nCats(), "categories");
  const dTo = numInput((d.difference?.to ?? Math.max(0, nCats() - 1)) + 1, 1, nCats(), "categories");
  const dSeries = numInput((d.difference?.series ?? -1) + 1, 0, seriesNow(), "series");
  dSeries.title = "0 = column totals, 1+ = that series (its level in a stack; its own values on 100% and Marimekko)";
  // The two fields of the arrow that no control here sets (`percent`, and the value-line anchor: see `layOutValueLines`)
  // are carried over; `percent` defaults to ON in `core/decor.ts`.
  const loadedDiff = d.difference;
  const carried = () => ({ percent: loadedDiff?.percent, fromValueLine: valueLineLayout().anchor });
  const emitDiff = () => {
    const s = seriesIn(dSeries);
    d.difference = diffCb.checked
      ? { from: categoryIn(dFrom), to: categoryIn(dTo), series: s >= 0 ? s : undefined, ...carried() }
      : undefined;
    renderPreview();
  };
  [dFrom, dTo].forEach(putBack);
  dSeries.addEventListener("change", () => (dSeries.value = String(seriesIn(dSeries) + 1)));
  [diffCb, dFrom, dTo, dSeries].forEach((el) => el.addEventListener(el === diffCb ? "change" : "input", emitDiff));
  diffCb.setAttribute("aria-label", "Difference arrow");
  dFrom.setAttribute("aria-label", "Difference arrow from category");
  dTo.setAttribute("aria-label", "Difference arrow to category");
  dSeries.setAttribute("aria-label", "Difference arrow series");
  diff.append(ownLabel(diffCb, "Difference arrow"), " ", ownLabel("from ", dFrom), " ", ownLabel("to ", dTo));
  // The series box is read only where a series has a level or numbers of its own to measure from.
  if (offersControl(state.kind, "differenceSeries")) diff.append(" ", ownLabel("series ", dSeries));
  if (offersControl(state.kind, "difference")) G.analysis.body.appendChild(sidewaysDead(diff));

  // Value lines: mean and/or comma-separated fixed values.
  const vl = document.createElement("div");
  vl.className = "wide tickrow";
  const vlMean = document.createElement("input");
  vlMean.type = "checkbox";
  // Through `valueLinesOf`, not the raw field: a malformed one would throw here and empty the panel.
  const existing = valueLinesOf(d);
  vlMean.checked = existing.some((v) => v.mode === "mean");
  const vlValues = document.createElement("input");
  vlValues.type = "text";
  vlValues.placeholder = valueListHint(state.locale);
  vlValues.dataset.valueList = "";
  fitPlaceholder(vlValues);
  vlValues.value = existing
    .filter((v): v is { mode: "value"; value: number } => v.mode === "value")
    .map((v) => spellNumber(v.value, state.locale))
    .join(valueSeparator(state.locale));
  const valueLineLayout = () =>
    layOutValueLines(existing, vlMean.checked, vlValues.value, loadedDiff?.fromValueLine, state.locale);
  const nudged = listedNudges(state, "value-line-label-");
  const emitVl = () => {
    const { lines, anchor, places } = valueLineLayout();
    d.valueLines = lines.length ? lines : undefined;
    d.valueLine = undefined;
    // The arrow's anchor is an INDEX into the list just rebuilt.
    if (d.difference) d.difference = { ...d.difference, fromValueLine: anchor };
    if (nudged.size) placeListedNudges(state, "value-line-label-", nudged, (place) => places[place] ?? -1);
    renderPreview();
  };
  vlMean.addEventListener("change", emitVl);
  vlValues.addEventListener("input", emitVl);
  vlMean.setAttribute("aria-label", "Value line: mean");
  vlValues.setAttribute("aria-label", "Value line at fixed values");
  vl.append(ownLabel(vlMean, "Value line: mean Ø"), " ", ownLabel("+ values ", vlValues));
  if (offersControl(state.kind, "valueLines")) G.analysis.body.appendChild(sidewaysDead(vl));
}

/** Segment order (think-cell's mini-toolbar menu), for the kinds that stack in an order. */
function addSegmentOrder(G: Groups): void {
  if (!offersControl(state.kind, "segmentOrder")) return;
  const so = document.createElement("label");
  so.className = "wide";
  const soSel = document.createElement("select");
  const soOptions = [
    ["sheet", "Sheet order"],
    ["reverse", "Reversed"],
    ["ascending", "Ascending"],
    ["descending", "Descending"],
  ];
  // A stored value that is not one of the four (a hand-edited "Reverse") gets an option of its own, as decimals and
  // locale do: with none the select goes blank.
  const soNow = String(state.segmentOrder);
  if (!soOptions.some(([v]) => v === soNow)) soOptions.push([soNow, soNow]);
  for (const [value, label] of soOptions) {
    const opt = document.createElement("option");
    opt.value = value;
    opt.textContent = label;
    soSel.appendChild(opt);
  }
  soSel.value = state.segmentOrder;
  soSel.addEventListener("change", () => {
    state.segmentOrder = soSel.value as AppState["segmentOrder"];
    renderPreview();
  });
  so.append("Segment order ", soSel);
  G.layout.body.appendChild(so);
}

/**
 * A bump chart ranks its lines, and a combo over 100% or Mekko columns has no value axis: nothing would read an Axis
 * scale there. (A radar's per-spoke scales are the other such case: each spoke has its own.)
 */
function scaleHasNoAxis(): boolean {
  if (state.kind === "line") {
    // Asked of the engine's own rule: a slope or a sparkline wins over a bump, and draws a scale.
    const data = { categories: categoriesOf(state.sheet), series: [] };
    return drawsBump({ kind: state.kind, decorations: state.decorations, data, width: 0, height: 0 });
  }
  const columns = state.kind === "combo" ? state.extras.combo?.columns : undefined;
  return columns === "stacked100" || columns === "mekko";
}

/** Axis scale and break, axis title and log scale, segment order, and pie explode. */
function addScaleAndLayout(G: Groups): void {
  addSegmentOrder(G);

  // Manual axis scale (think-cell's axis-handle dragging).
  const { bars, stacked, perSpoke } = (state.kind === "radar" && state.extras.radar) || {};
  if (offersControl(state.kind, "scale") && (bars || stacked || !perSpoke) && !scaleHasNoAxis()) {
    const [sc, scMin, scMax] = numberPair(["Axis scale min ", " max "], "auto", ["scaleMin", "scaleMax"]);
    scMin.setAttribute("aria-label", "Axis scale minimum");
    scMax.setAttribute("aria-label", "Axis scale maximum");
    if (bars) {
      scMin.disabled = true;
      scMin.title = t("Radial bars start at zero.");
    }
    G.axes.body.appendChild(sc);
  }

  // Axis break (compresses the given value range).
  if (offersControl(state.kind, "axisBreak")) {
    const [ab, abFrom, abTo] = numberPair(["Axis break from ", " to "], "none", ["breakFrom", "breakTo"]);
    abFrom.setAttribute("aria-label", "Axis break from value");
    abTo.setAttribute("aria-label", "Axis break to value");
    ab.dataset.logDead = "";
    G.axes.body.appendChild(sidewaysDead(ab));
  }

  // Exploding slices (pie/doughnut only). A semi-circle gauge has none to explode.
  if (state.kind === "pie" || (state.kind === "doughnut" && !state.extras.pie?.semi)) {
    const ex = document.createElement("label");
    ex.className = "wide";
    const exInput = document.createElement("input");
    exInput.type = "text";
    exInput.placeholder = "e.g. 1, 3";
    fitPlaceholder(exInput);
    exInput.value = state.pieExplode;
    exInput.addEventListener("input", () => {
      state.pieExplode = exInput.value;
      renderPreview();
    });
    ex.append("Explode slices ", exInput);
    G.layout.body.appendChild(ex);
  }

  addAxisTitle(G);
}

function fitPlaceholder(box: HTMLInputElement): void {
  // In the pane's own font size, so the placeholder is not clipped at any zoom; a narrow pane shrinks the box.
  box.style.width = `calc(${box.placeholder.length + 1}ch + 14px)`;
  box.style.maxWidth = "100%";
}

/** Axis title, with the log-scale box beside it where the kind reads it. */
function addAxisTitle(G: Groups): void {
  if (!offersControl(state.kind, "axisTitle")) return;
  const ax = document.createElement("div");
  ax.className = "wide";
  const axTitle = document.createElement("input");
  axTitle.type = "text";
  axTitle.placeholder = "e.g. €m";
  fitPlaceholder(axTitle);
  axTitle.value = showBreaks(state.axisTitle);
  wireBreakBox(axTitle);
  axTitle.addEventListener("input", () => {
    state.axisTitle = readBreaks(axTitle.value);
    renderPreview();
  });
  const axLog = document.createElement("input");
  axLog.type = "checkbox";
  axLog.checked = state.logScale;
  axLog.addEventListener("change", () => {
    state.logScale = axLog.checked;
    dropLogFoot();
    syncSidewaysControls();
    renderPreview();
  });
  sidewaysDead(axLog).dataset.paretoDead = "";
  axTitle.setAttribute("aria-label", "Axis title");
  ax.append(ownLabel("Axis title ", axTitle));
  const logBox = document.createElement("label");
  logBox.style.whiteSpace = "nowrap"; // the box and its words stay on one line
  logBox.append(axLog, " log scale");
  if (offersControl(state.kind, "logScale")) ax.append(" ", logBox);
  G.axes.body.appendChild(ax);
}

/** The kinds that read `decorations.labelContent` (types.ts, "READ BY"): the others print no per-cell value label to rewrite. */
const LABEL_CONTENT_KINDS: readonly string[] = [
  "stacked",
  "clustered",
  "stacked100",
  "line",
  "combo",
  "mekko",
  "pie",
  "doughnut",
  "scatter",
  "bubble",
  "waterfall",
  "butterfly",
  "funnel",
];

/** Label content (think-cell's label dropdown), for the kinds that read it. */
function addLabelContent(G: Groups, d: Decor): void {
  if (!LABEL_CONTENT_KINDS.includes(state.kind)) return;
  const lc = document.createElement("label");
  lc.className = "wide";
  const lcSel = document.createElement("select");
  const lcOptions = [
    ["", "Default"],
    ["value", "Value"],
    ["percent", "%"],
    ["value,percent", "Value + %"],
    ["series,value", "Series + value"],
    ["category,percent", "Category + %"],
  ];
  // Any other stored list ("category", "series,category,value") is named as itself.
  if (!lcOptions.some(([v]) => v === state.labelContent)) lcOptions.push([state.labelContent, state.labelContent]);
  for (const [value, label] of lcOptions) {
    const opt = document.createElement("option");
    opt.value = value;
    opt.textContent = label;
    lcSel.appendChild(opt);
  }
  lcSel.value = state.labelContent;
  lcSel.addEventListener("change", () => {
    state.labelContent = lcSel.value;
    // A pick replaces what the chart arrived with, including an empty list that would otherwise come back on "Default".
    delete d.labelContent;
    renderPreview();
  });
  lc.append("Label content ", lcSel);
  G.labels.body.appendChild(lc);
}

/**
 * Label number format and content, the footnote, the palette (with the deck
 * theme button) and the per-series swatch row.
 */
function addLabelsAndColours(G: Groups, d: Decor): void {
  // Number format.
  const nf = document.createElement("div");
  nf.className = "wide";
  const nfDec = document.createElement("select");
  const decOptions = ["auto", "0", "1", "2"];
  // An imported chart may carry decimals outside the four presets (3, say): without an option of its own the select
  // falls to "", and `emitNf` (which writes BOTH controls) would rewrite decimals when the suffix is touched.
  if (!decOptions.includes(state.decimals)) decOptions.push(state.decimals);
  for (const v of decOptions) {
    const opt = document.createElement("option");
    opt.value = v;
    opt.textContent = v === "auto" ? "auto" : `${v} dp`;
    nfDec.appendChild(opt);
  }
  nfDec.value = state.decimals;
  const nfSuffix = document.createElement("input");
  nfSuffix.type = "text";
  nfSuffix.placeholder = "e.g. €m";
  fitPlaceholder(nfSuffix);
  nfSuffix.value = showBreaks(state.suffix);
  const emitNf = () => {
    state.decimals = nfDec.value;
    state.suffix = readBreaks(nfSuffix.value);
    renderPreview();
  };
  nfDec.addEventListener("change", emitNf);
  nfSuffix.addEventListener("input", emitNf);
  const nfLoc = document.createElement("select");
  fillLocaleSelect(nfLoc, state.locale);
  nfLoc.addEventListener("change", () => {
    const was = state.locale;
    state.locale = nfLoc.value;
    respellNumberBoxes(was);
    renderPreview();
  });
  // Each control its own name, the words beside it being short.
  nfDec.dataset.nfControl = "decimals";
  nfSuffix.dataset.nfControl = "suffix";
  nfDec.setAttribute("aria-label", "Labels: decimals");
  nfSuffix.setAttribute("aria-label", "Label suffix");
  nfLoc.setAttribute("aria-label", "Label locale");
  // The waffle prints a share, not a number: only the locale of its "%" is read.
  nf.append("Labels:");
  if (offersControl(state.kind, "decimals")) nf.append(" ", ownLabel("decimals ", nfDec));
  if (offersControl(state.kind, "suffix")) nf.append(" ", ownLabel("suffix ", nfSuffix));
  nf.append(" ", ownLabel("locale ", nfLoc));
  G.labels.body.appendChild(nf);
  // Why a number-format control is greyed out: written by `syncDataGatedControls`.
  const dead = document.createElement("p");
  dead.className = "hint dead-reason";
  dead.hidden = true;
  G.labels.body.appendChild(dead);

  addLabelContent(G, d);

  // Footnote / source line — good charts always cite their source.
  const fn = document.createElement("label");
  fn.className = "wide";
  const fnInput = document.createElement("input");
  fnInput.type = "text";
  fnInput.placeholder = "e.g. Source: Statistics Denmark, 2024";
  fitPlaceholder(fnInput);
  fnInput.value = showBreaks(state.footnote);
  wireBreakBox(nfSuffix, fnInput);
  fnInput.addEventListener("input", () => {
    state.footnote = readBreaks(fnInput.value);
    renderPreview();
  });
  fn.append("Footnote / source ", fnInput);
  G.colours.body.appendChild(fn);

  addPalette(G);

  // The per-series swatches are filled by `syncSeriesSwatches` wherever the sheet or the palette changes.
  const colors = document.createElement("div");
  colors.className = "wide series-colors";
  G.colours.body.appendChild(colors);
}

/** The palette preset, and the button that reads the deck's own colours as one. */
function addPalette(G: Groups): void {
  const pal = document.createElement("label");
  pal.className = "wide";
  const palSel = document.createElement("select");
  // The chart's own colours are an entry of their own while it has them, or picking "Default" would be no change to the box.
  const own = state.paletteName === OWN_PALETTE ? [OWN_PALETTE] : [];
  const palNames = [...own, ...Object.keys(PALETTES), ...(styleSources.theme ? ["Theme"] : [])];
  for (const name of palNames) {
    const opt = document.createElement("option");
    opt.value = name;
    opt.textContent = name;
    palSel.appendChild(opt);
  }
  palSel.value = state.paletteName;
  const pick = (name: string) => {
    state.paletteName = palSel.value = name;
    // An explicit pick ("Default" included) replaces a custom palette the loaded chart brought, and its entry goes with it.
    if (name !== OWN_PALETTE) {
      delete state.style?.palette;
      [...palSel.options].find((o) => o.value === OWN_PALETTE)?.remove();
    }
    renderPreview();
  };
  palSel.addEventListener("change", () => pick(palSel.value));
  // Read the deck's theme accent colors (PowerPointApi 1.10) as a palette.
  const themeBtn = document.createElement("button");
  themeBtn.type = "button";
  // Greyed out and titled by `syncHostOnlyButtons`, which `renderOptions` calls after every rebuild.
  themeBtn.id = "style-deck-theme";
  themeBtn.textContent = "Use deck theme";
  themeBtn.addEventListener("click", async () => {
    const loaded = await loadThemePalette();
    if (!loaded) {
      themeBtn.textContent = t("Theme unavailable");
      return;
    }
    styleSources.theme = loaded;
    // The panel was built anew while PowerPoint answered (another chart, another type): "Theme" is offered there, and not picked for it.
    if (!themeBtn.isConnected) {
      renderOptions();
      return;
    }
    if (![...palSel.options].some((o) => o.value === "Theme")) {
      const opt = document.createElement("option");
      opt.value = "Theme";
      opt.textContent = "Theme";
      palSel.appendChild(opt);
    }
    // The panel is NOT rebuilt (it would shut the Colours group and destroy the pressed button with its focus), so a
    // "Theme unavailable" from an earlier try is reset by hand.
    themeBtn.textContent = t("Use deck theme");
    pick("Theme");
  });
  palSel.setAttribute("aria-label", "Palette");
  pal.append("Palette ", palSel, " ", themeBtn);
  if (offersControl(state.kind, "palette")) G.colours.body.appendChild(pal);
}

const CONTROLS = "input, select, textarea, button";

/** What identifies a control across a rebuild: its kind, its data key or aria name, or else its label's opening words. */
function controlSignature(el: Element): string {
  const input = el as HTMLInputElement;
  // A label around a choice holds its options too, and those change with the chart: it is asked only where nothing else names the control.
  const name = el.id || el.getAttribute("aria-label") || (el.closest("label")?.textContent ?? "").trim().slice(0, 30);
  return [el.tagName, input.type, el.getAttribute("data-number-key"), name].join("|");
}

/**
 * The control that has focus inside the panel, as something that survives the panel being emptied (Ctrl+Z can rebuild
 * it, and focus would fall to <body>). Returns a function that puts focus on the same control in the new panel.
 */
function keepFocus(): () => void {
  const active = document.activeElement;
  const was = Array.from(optionsHost.querySelectorAll(CONTROLS));
  const at = active ? was.indexOf(active) : -1;
  if (at < 0) return () => {};
  const signature = controlSignature(active as Element);
  return () => {
    const now = Array.from(optionsHost.querySelectorAll<HTMLElement>(CONTROLS));
    const same =
      now[at] && controlSignature(now[at]) === signature ? now[at] : now.find((c) => controlSignature(c) === signature);
    same?.focus({ preventScroll: true });
  };
}

export function renderOptions() {
  const restoreFocus = keepFocus();
  // Read before the panel is emptied: which groups the person has open.
  const openGroups = new Map(
    Array.from(optionsHost.querySelectorAll<HTMLDetailsElement>(".fgroup"), (g) => [g.dataset.group ?? "", g.open]),
  );
  optionsHost.innerHTML = "";
  const d = state.decorations;
  const nCats = () => Math.max(0, state.sheet.cells[0].length - 1);
  const G = {
    labels: optGroup("Labels", "labels"),
    axes: optGroup("Axes & scale", "axes"),
    analysis: optGroup("Analysis", "analysis"),
    layout: optGroup("Layout", "layout"),
    colours: optGroup("Colours & style", "colours"),
  };
  G.labels.details.open = true;
  addToggles(G, d);
  addAnalysis(G, d, nCats);
  addScaleAndLayout(G);
  addLabelsAndColours(G, d);

  for (const g of [G.labels, G.axes, G.analysis, G.layout, G.colours]) {
    // A group none of whose controls this kind reads is not shown empty.
    if (!g.togs.children.length && g.body.children.length === 1) continue;
    // The groups the person had open stay open across a rebuild (a chart type pick, a load).
    const was = openGroups.get(g.details.dataset.group ?? "");
    if (was !== undefined) g.details.open = was;
    // One line for the group, not one per greyed control: written by `syncSidewaysControls`.
    if (g.details.querySelector("[data-sideways-dead]")) {
      const note = document.createElement("p");
      note.className = "hint dead-reason sideways-reason";
      note.hidden = true;
      g.body.appendChild(note);
    }
    optionsHost.appendChild(g.details);
  }
  syncDataGatedControls();
  localizeTree(optionsHost);
  updateGroupCounts();
  syncSeriesSwatches();
  syncHostOnlyButtons();
  restoreFocus();
}

/** The series the sheet holds now. */
const seriesNow = (): number => seriesNamesOf(state.sheet).length;
const categoriesNow = (): number => Math.max(0, (state.sheet.cells[0]?.length ?? 0) - 1);

/** A box's maximum from the sheet as it is now. */
const setBound = (el: HTMLInputElement): void => {
  const bound = el.dataset.bound === "series" ? seriesNow() : categoriesNow();
  el.max = String(Math.max(Number(el.min), bound));
};

/** `bound` names what the maximum counts; `syncDataGatedControls` re-reads it as the sheet changes, so a box built before a row was added is not stuck at the old count. */
function numInput(value: number, min = 1, max?: number, bound?: "categories" | "series"): HTMLInputElement {
  const el = document.createElement("input");
  el.type = "number";
  el.min = String(min);
  if (max !== undefined) el.max = String(Math.max(min, max));
  if (bound) el.dataset.bound = bound;
  el.value = String(value);
  return el;
}

/** The zero-based category a from/to box names. An emptied box is the first one, where the engine clamps it too; `putBack` shows that when the box is left. */
const categoryIn = (box: HTMLInputElement): number => {
  const n = Math.max(1, Math.trunc(Number(box.value)) || 1);
  // Not past the box's own maximum (the categories now). Only the value read out is clamped; the engine clamps a stored one as it draws.
  return (box.max === "" ? n : Math.min(n, Math.max(1, Number(box.max)))) - 1;
};

/** The zero-based series of the Difference arrow's series box: -1 for 0 or empty (column totals), whole numbers, at most the series there are. */
const seriesIn = (box: HTMLInputElement): number => {
  const n = Math.max(0, Math.trunc(Number(box.value)) || 0);
  return (box.max === "" ? n : Math.min(n, Math.max(0, Number(box.max)))) - 1;
};
const putBack = (box: HTMLInputElement): void =>
  box.addEventListener("change", () => (box.value = String(categoryIn(box) + 1)));

function pairControl(
  label: string,
  current: { from: number; to: number } | undefined,
  nCats: number,
  onChange: (pair: { from: number; to: number } | undefined) => void,
): HTMLElement {
  const wrap = document.createElement("div");
  wrap.className = "wide tickrow";
  const cb = document.createElement("input");
  cb.type = "checkbox";
  cb.checked = !!current;
  // Bounded by the sheet as it is NOW: `renderOptions` runs again after a category is added or removed or a transpose.
  const from = numInput((current?.from ?? 0) + 1, 1, nCats, "categories");
  const to = numInput((current?.to ?? Math.max(0, nCats - 1)) + 1, 1, nCats, "categories");
  const emit = () => onChange(cb.checked ? { from: categoryIn(from), to: categoryIn(to) } : undefined);
  [from, to].forEach(putBack);
  cb.addEventListener("change", emit);
  from.addEventListener("input", emit);
  to.addEventListener("input", emit);
  cb.setAttribute("aria-label", label);
  from.setAttribute("aria-label", `${label} from category`);
  to.setAttribute("aria-label", `${label} to category`);
  wrap.append(ownLabel(cb, label), " ", ownLabel("from ", from), " ", ownLabel("to ", to));
  return wrap;
}
