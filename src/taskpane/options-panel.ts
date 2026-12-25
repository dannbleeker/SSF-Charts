import { DEFAULT_DECOR, PALETTES } from "../core/style";
import type { Decorations } from "../core/types";
import { isPowerPointHost, loadThemePalette } from "../render/powerpoint";
import { localeTag } from "../core/format";
import { CHART_KINDS } from "../core/samples";
import { optionsHost } from "./dom";
import { localizeTree, t } from "./i18n";
import { spellNumber } from "./cell-number";
import { numberPair, respellNumberBoxes } from "./number-boxes";
import { readBreaks, showBreaks, wireBreakBox } from "./line-breaks";
import { sheetData } from "./sheet-data-memo";
import { state, styleSources, valueLinesOf, type AppState } from "./pane-state";
import { renderPreview, syncSeriesSwatches } from "./preview";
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
    `<span class="fgroup-name">${name}</span><span class="fgroup-count"></span><span class="fgroup-chev"></span>`;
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
 * Fill the label-locale `<select>` so that it names the locale that is IN FORCE.
 *
 * It offered the four locales above and nothing else, so a chart that said any
 * other left the select on no option at all: `de_DE` (the POSIX spelling `$LANG`,
 * Java and Python write, which the engine reads as de-DE — `localeTag`), `en-GB`,
 * `sv-SE`. `state.locale` kept the value and the chart printed in that locale, and
 * the control said nothing about a setting that was in force. The m2 run met it
 * and left it (docs/BACKLOG.md, "Closed afterwards").
 *
 * The match is on the engine's own reading: `localeTag`, then the canonical form
 * Intl uses, which also settles case (`da-dk` is da-DK). A tag the list does not
 * carry gets an option of its own, labelled with that tag and selected. The
 * option list is rebuilt only when the options are (a chart loaded, a rescale), so
 * picking another locale leaves the extra option listed and selectable until the
 * next load drops it. A tag Intl rejects is not in force at all — the engine
 * prints en-US for it (`numberFormatter`'s catch), and an empty one is such a tag —
 * so the control says en-US, which is what the chart shows.
 *
 * NAMES THE TAG, NOT ALWAYS THE PRINTED LOCALE. Intl accepts a tag that is
 * well-formed and has no data (`xx-YY`, a hand-typed `dk-DK`), and a locale that is
 * not a string at all; the engine's `Intl.NumberFormat` then resolves the HOST's
 * default locale, which this control cannot know. Rare, cosmetic, and nothing is
 * lost: `state.locale` and the export are untouched.
 *
 * Only the CONTROL is spelled this way. `state.locale` keeps what was loaded and
 * `currentConfig` writes that, so a chart that said `de_DE` exports `de_DE` unless
 * the person changes the control.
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
 * Tick or untick "Datamark axis (ticks only)", which shares `valueAxis` with the
 * "Value axis" box: the field is false, true or "datamarks", and the datamark
 * style REPLACES a plain axis rather than adding to it.
 *
 * Unticking wrote `false` whatever the field had been, so a chart that arrived
 * with a value axis (the built-in Line and Area samples both do) lost it to a
 * tick and an untick, and the "Value axis" box read unticked afterwards. The axis
 * the chart had is remembered when the datamark style takes it and given back
 * when the style is dropped.
 */
function setDatamarkAxis(d: Partial<Decorations>, on: boolean): void {
  if (on) state.axisUnderDatamarks = d.valueAxis === true;
  d.valueAxis = on ? "datamarks" : state.axisUnderDatamarks;
}

type Decor = typeof state.decorations;

/**
 * Whether a decoration is DRAWN, which is what its checkbox has to show. The engine
 * default when the config is silent, except the waterfall's total bars: they follow
 * `totals` where it is set and `segmentLabels` otherwise (layout/waterfall.ts), so a
 * fresh waterfall draws its totals while `DEFAULT_DECOR.totals` says false. Read that
 * way the box was unticked over drawn totals and the first click wrote `true`, which
 * changed nothing.
 */
export function shownDecoration(kind: string, d: Partial<Decorations>, key: keyof Decorations): boolean {
  if (key === "totals" && kind === "waterfall") {
    return !!(d.totals ?? d.segmentLabels ?? DEFAULT_DECOR.segmentLabels);
  }
  return !!(d[key] ?? DEFAULT_DECOR[key]);
}
type Groups = Record<"labels" | "axes" | "analysis" | "layout" | "colours", OptGroup>;

const EVERY_KIND: readonly string[] = CHART_KINDS.map((k) => k.kind);
const allExcept = (...skip: string[]): readonly string[] => EVERY_KIND.filter((k) => !skip.includes(k));

/** The kinds with a value axis the Axes toggles act on. */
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
 * CONTROL -> THE KINDS WHOSE ENGINE READS IT. A control a kind never reads is not built
 * for that kind: it used to be, 425 kind x control pairs of boxes that did nothing, and
 * a person who ticks a box and sees no change cannot tell a broken box from a chart that
 * has nothing to say. (Label content and Explode slices were already offered per kind.)
 *
 * Derived by reading what each layout does with the field, not by what one sample
 * showed. Where a control works only on some data the kind is LISTED, because the
 * control works for that chart: the number-format controls on the violin and the
 * candlestick (they print numbers only with the value axis on), the radar's thousands
 * separator (its sample pins the scale to 0-5), a flat sunburst's number format (a
 * grouped one prints no values), a grouped box plot's and a glyph tile map's series
 * labels, and a combo's log scale (only a clustered combo base reads it). The
 * documented data variants are in test/options-panel-no-dead-controls.test.ts.
 *
 * Not offered, and why: Column totals print on the stacked, clustered, combo and
 * waterfall (its total bars) only, and the Grand total on the column kinds and combo;
 * Axis scale is never read by scatter and bubble; Axis break by the column and
 * waterfall kinds only (a 100% column has no value scale to break); Segment order by
 * the column kinds, combo, Mekko and area.
 *
 * Hiding a control changes nothing about a chart that already carries the field: it is
 * kept in the config and exported as it was.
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
  ],
  totals: ["stacked", "clustered", "waterfall", "combo"],
  grandTotal: ["stacked", "clustered", "combo"],
  categoryAxis: allExcept("scatter", "bubble", "gantt", "pie", "doughnut", "tilemap", "waffle", "treemap", "sunburst"),
  valueAxis: VALUE_AXIS_KINDS,
  datamarkAxis: VALUE_AXIS_KINDS,
  gridlines: VALUE_AXIS_KINDS.filter((k) => k !== "mekko"),
  connectors: ["stacked", "stacked100", "combo"],
  hundredPercentNote: ["stacked100", "pie", "doughnut"],
  horizontal: ["stacked", "clustered", "stacked100", "waterfall", "mekko", "line", "area", "combo", "boxplot"],
  grouping: allExcept("waffle"),
  decimals: allExcept("waffle"),
  suffix: allExcept("waffle"),
  cagr: UPRIGHT_KINDS,
  difference: UPRIGHT_KINDS,
  differenceSeries: ["stacked", "clustered", "area", "combo"],
  valueLines: ["stacked", "clustered", "waterfall", "line", "area", "combo", "boxplot", "violin", "candlestick"],
  segmentOrder: ["stacked", "clustered", "stacked100", "combo", "mekko", "area"],
  scale: ["stacked", "clustered", "waterfall", "line", "area", "combo", "boxplot", "radar", "violin", "candlestick"],
  axisBreak: ["stacked", "clustered", "waterfall", "combo"],
  axisTitle: UPRIGHT_KINDS,
  logScale: ["clustered", "line", "combo"],
  // The candlestick's up and down are the style's positive and negative colours.
  palette: allExcept("candlestick"),
};

/**
 * WHY THE NUMBER-FORMAT CONTROLS WOULD CHANGE NOTHING, or undefined when they would.
 *
 * Some controls are offered for a kind because they work on one SHAPE of its data and not on another (see the kind x control
 * table in test/options-panel-no-dead-controls.test.ts). A sunburst whose categories name a parent ("EMEA | Nordics") draws
 * a ring of names and no values, so its decimals, suffix and thousands separator do nothing; a flat one prints values and they
 * work. They are disabled with this reason instead of left looking live: the value is kept in the state, so a flat chart
 * after it, or the same chart under another kind, still has what was typed.
 */
export function numberFormatDeadReason(kind: string, categories: () => readonly string[]): string | undefined {
  if (kind === "sunburst" && categories().some((c) => c.includes("|")))
    return "Not used here: a sunburst with parent names (A | B) prints no values.";
  return undefined;
}

/**
 * WHY THESE CONTROLS WOULD CHANGE NOTHING ON A SIDEWAYS CHART, or undefined when they would. The engine skips its decoration stage
 * when Horizontal is on (chart.ts `skipDecor`), so the Grand total, the CAGR and Difference arrows and the Value lines are not
 * drawn, and the value axis is never broken or logarithmic. Found by building every rotatable kind upright and sideways with and
 * without each option. Callouts and the IBCS variance tier (JSON only, no control here) are skipped the same way. The controls are
 * disabled with this reason and keep what was set, so turning Horizontal off brings them back. A kind that cannot rotate ignores
 * Horizontal, so nothing is greyed for it.
 */
export function sidewaysDeadReason(kind: string, horizontal: boolean): string | undefined {
  return horizontal && CONTROL_KINDS.horizontal.includes(kind)
    ? "Greyed-out controls are not used on a sideways chart. Switch Horizontal off to use them; what is set is kept."
    : undefined;
}

/** Mark a control, or the label round several, as one a sideways chart ignores (see `syncSidewaysControls`). */
function sidewaysDead<T extends HTMLElement>(el: T): T {
  el.dataset.sidewaysDead = "";
  return el;
}

/** Disable or re-enable the controls a sideways chart ignores, and say why: on each, and in one visible line under its group. */
function syncSidewaysControls(): void {
  const reason = sidewaysDeadReason(state.kind, state.horizontal);
  for (const el of optionsHost.querySelectorAll<HTMLElement>("[data-sideways-dead]")) {
    const inner = el.matches("input, select")
      ? [el]
      : Array.from(el.querySelectorAll<HTMLInputElement>("input, select"));
    for (const box of inner) (box as HTMLInputElement).disabled = !!reason;
    el.title = reason ? t(reason) : "";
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
  const reason = numberFormatDeadReason(state.kind, () => sheetData(state.sheet, false).data.categories);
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
export function offersControl(kind: string, control: PaneControl): boolean {
  return !EVERY_KIND.includes(kind) || CONTROL_KINDS[control].includes(kind);
}

/**
 * The checkboxes: one per decoration, plus the datamark-axis, horizontal and
 * thousands-separator boxes that sit beside them. Each is appended to its own
 * group, in the order the panel has always listed them.
 */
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
  // Made ahead of the toggles, appended after them: "Value axis" and "Datamark
  // axis" are two boxes over ONE field, so the first has to be able to keep the
  // second honest (see `setDatamarkAxis`).
  const dmCb = document.createElement("input");
  const toggleBoxes = new Map<keyof Decorations, HTMLInputElement>();
  for (const t of toggles) {
    if (!offersControl(state.kind, t.key)) continue;
    const label = document.createElement("label");
    const cb = document.createElement("input");
    cb.type = "checkbox";
    toggleBoxes.set(t.key, cb);
    // THE ENGINE'S DEFAULT WHEN THE CONFIG IS SILENT, not `false`.
    //
    // `buildChart` draws with `{ ...DEFAULT_DECOR, ...cfg.decorations }`, and
    // three of those defaults are ON: segment labels, series labels and category
    // labels. A config that simply omits `decorations` — 97 of the 123 charts in
    // the committed showcase omit `segmentLabels` alone, and so does every
    // config an agent writes without thinking about decoration — therefore drew
    // all three while these boxes read UNCHECKED. The box was not describing the
    // chart in front of the user, and turning one of them OFF took two clicks:
    // one to set the flag it already had, one to clear it.
    //
    // Read-side only. The change handler below still writes an explicit boolean,
    // so an untouched chart exports byte-identically and the key appears only
    // once the user has actually said something about it.
    cb.checked = shownDecoration(state.kind, d, t.key);
    cb.addEventListener("change", () => {
      (d as Record<string, unknown>)[t.key] = cb.checked;
      // The waterfall's total bars follow Segment labels while `totals` is silent,
      // so the totals box moves with it instead of describing a chart that is gone.
      if (t.key === "segmentLabels" && state.kind === "waterfall") {
        const tb = toggleBoxes.get("totals");
        if (tb) tb.checked = shownDecoration(state.kind, d, "totals");
      }
      // Unticking "Value axis" over a datamark axis writes `false`, and the
      // datamark box next to it used to stay ticked over a chart with no axis.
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
    // The "Value axis" box next to it reads the same field, so it is set here and
    // the panel is NOT rebuilt: the rebuild destroyed the box the person had just
    // ticked (keyboard focus fell to the page) and shut the Axes group they were
    // working in — the sibling toggles above already update in place.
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
    syncSidewaysControls();
    renderPreview();
  });
  rot.append(rotCb, "Horizontal (bar)");
  if (offersControl(state.kind, "horizontal")) G.layout.togs.appendChild(rot);

  // `numberFormat.grouping`: untick it for numbers that are not quantities. A scatter
  // whose X values are years prints "2,015" on its axis and beside its points, and
  // nothing in the data says otherwise. Ticked is the default and is spelled by
  // omission (`currentConfig`), so no existing chart changes.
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
  // pairControl only knows from/to, but decorations.cagr also carries the series
  // the arrow is anchored to — and core/decor.ts reads it. Emitting the bare pair
  // dropped that anchor the moment the spinner was touched, so the arrow silently
  // switched to the column totals and printed a different growth rate.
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
  const diff = document.createElement("label");
  diff.className = "wide";
  const diffCb = document.createElement("input");
  diffCb.type = "checkbox";
  diffCb.checked = !!d.difference;
  const dFrom = numInput((d.difference?.from ?? 0) + 1, 1, nCats(), "categories");
  const dTo = numInput((d.difference?.to ?? Math.max(0, nCats() - 1)) + 1, 1, nCats(), "categories");
  const dSeries = numInput((d.difference?.series ?? -1) + 1, 0, seriesNow(), "series");
  dSeries.title = "0 = column totals, 1+ = level of that series";
  // The two fields of the arrow that no control here sets — see `layOutValueLines`
  // for the anchor. Rebuilding the arrow from the three spinners alone dropped
  // them on the first touch, and `percent` defaults to ON in `core/decor.ts`: a
  // chart that said `percent: false` drew a percentage the moment a spinner was
  // pressed, and an arrow anchored on a value line stopped being drawn.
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
  diff.append(diffCb, "Difference arrow from ", dFrom, " to ", dTo);
  // The series box is read only where a series has a level to measure from.
  if (offersControl(state.kind, "differenceSeries")) diff.append(" series ", dSeries);
  if (offersControl(state.kind, "difference")) G.analysis.body.appendChild(sidewaysDead(diff));

  // Value lines: mean and/or comma-separated fixed values.
  const vl = document.createElement("label");
  vl.className = "wide";
  const vlMean = document.createElement("input");
  vlMean.type = "checkbox";
  // Through `valueLinesOf`, and not the raw field: `stateFromConfig` repairs it,
  // but this is the line that threw when it did not, and it empties the panel.
  const existing = valueLinesOf(d);
  vlMean.checked = existing.some((v) => v.mode === "mean");
  const vlValues = document.createElement("input");
  vlValues.type = "text";
  vlValues.placeholder = valueListHint(state.locale);
  vlValues.dataset.valueList = "";
  vlValues.style.width = "80px";
  vlValues.value = existing
    .filter((v): v is { mode: "value"; value: number } => v.mode === "value")
    .map((v) => spellNumber(v.value, state.locale))
    .join(valueSeparator(state.locale));
  const valueLineLayout = () =>
    layOutValueLines(existing, vlMean.checked, vlValues.value, loadedDiff?.fromValueLine, state.locale);
  const emitVl = () => {
    const { lines, anchor } = valueLineLayout();
    d.valueLines = lines.length ? lines : undefined;
    d.valueLine = undefined;
    // The arrow's anchor is an INDEX into the list just rebuilt.
    if (d.difference) d.difference = { ...d.difference, fromValueLine: anchor };
    renderPreview();
  };
  vlMean.addEventListener("change", emitVl);
  vlValues.addEventListener("input", emitVl);
  vlMean.setAttribute("aria-label", "Value line: mean");
  vlValues.setAttribute("aria-label", "Value line at fixed values");
  vl.append(vlMean, "Value line: mean Ø", " + values ", vlValues);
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
  // A stored value that is not one of the four (a hand-edited "Reverse") gets an
  // option of its own, as decimals and locale do: with none the select goes blank
  // and shows an order other than the one in force.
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

/** Axis scale and break, axis title and log scale, segment order, and pie explode. */
function addScaleAndLayout(G: Groups): void {
  addSegmentOrder(G);

  // Manual axis scale (think-cell's axis-handle dragging).
  if (offersControl(state.kind, "scale")) {
    const [sc, scMin, scMax] = numberPair(["Axis scale min ", " max "], "auto", ["scaleMin", "scaleMax"]);
    scMin.setAttribute("aria-label", "Axis scale minimum");
    scMax.setAttribute("aria-label", "Axis scale maximum");
    G.axes.body.appendChild(sc);
  }

  // Axis break (compresses the given value range).
  if (offersControl(state.kind, "axisBreak")) {
    const [ab, abFrom, abTo] = numberPair(["Axis break from ", " to "], "none", ["breakFrom", "breakTo"]);
    abFrom.setAttribute("aria-label", "Axis break from value");
    abTo.setAttribute("aria-label", "Axis break to value");
    G.axes.body.appendChild(sidewaysDead(ab));
  }

  // Exploding slices (pie/doughnut only).
  if (state.kind === "pie" || state.kind === "doughnut") {
    const ex = document.createElement("label");
    ex.className = "wide";
    const exInput = document.createElement("input");
    exInput.type = "text";
    exInput.placeholder = "e.g. 1, 3";
    // By the pane's own font size (ten of its digits, and the box's padding), so the placeholder "e.g. 1, 3" is not clipped at any zoom.
    exInput.style.width = "calc(10ch + 14px)";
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

/** Axis title, with the log-scale box beside it where the kind reads it. */
function addAxisTitle(G: Groups): void {
  if (!offersControl(state.kind, "axisTitle")) return;
  const ax = document.createElement("label");
  ax.className = "wide";
  const axTitle = document.createElement("input");
  axTitle.type = "text";
  axTitle.style.width = "56px";
  axTitle.placeholder = "e.g. €m";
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
    renderPreview();
  });
  axLog.setAttribute("aria-label", "Logarithmic scale");
  sidewaysDead(axLog);
  axTitle.setAttribute("aria-label", "Axis title");
  ax.append("Axis title ", axTitle);
  if (offersControl(state.kind, "logScale")) ax.append(" ", axLog, " log scale");
  G.axes.body.appendChild(ax);
}

/**
 * The kinds that read `decorations.labelContent` (types.ts, "READ BY"; the manual's
 * label-content paragraph). Every other kind prints no per-cell value label that the
 * four parts could rewrite, so the control would do nothing there and is not offered.
 */
export const LABEL_CONTENT_KINDS: readonly string[] = [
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
  // Label content (think-cell's label dropdown).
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
    // A pick replaces what the chart arrived with — including an empty list that
    // `currentConfig` was carrying, which would otherwise come back on "Default".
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
  const nf = document.createElement("label");
  nf.className = "wide";
  const nfDec = document.createElement("select");
  const decOptions = ["auto", "0", "1", "2"];
  // An imported chart may carry decimals outside the four presets (3, say).
  // Without an option of its own the select falls to value "", and emitNf — which
  // writes BOTH controls — then rewrote decimals to 0 as soon as the suffix box
  // was touched. Carry the loaded value as its own option instead.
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
  nfSuffix.style.width = "48px";
  nfSuffix.placeholder = "e.g. €m";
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
  // Each control its own name: a label round three controls named the first "Labels: decimals suffix locale en-US".
  nfDec.dataset.nfControl = "decimals";
  nfSuffix.dataset.nfControl = "suffix";
  nfDec.setAttribute("aria-label", "Labels: decimals");
  nfSuffix.setAttribute("aria-label", "Label suffix");
  nfLoc.setAttribute("aria-label", "Label locale");
  // The waffle prints a share, not a number: only the locale of its "%" is read.
  nf.append("Labels:");
  if (offersControl(state.kind, "decimals")) nf.append(" decimals ", nfDec);
  if (offersControl(state.kind, "suffix")) nf.append(" suffix ", nfSuffix);
  nf.append(" locale ", nfLoc);
  G.labels.body.appendChild(nf);
  // Why a number-format control is greyed out, when it is: written by `syncDataGatedControls`, which runs as the sheet changes.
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
  fnInput.style.width = "180px";
  fnInput.value = showBreaks(state.footnote);
  wireBreakBox(nfSuffix, fnInput);
  fnInput.addEventListener("input", () => {
    state.footnote = readBreaks(fnInput.value);
    renderPreview();
  });
  fn.append("Footnote / source ", fnInput);
  G.colours.body.appendChild(fn);

  // Palette preset + per-series color overrides.
  const pal = document.createElement("label");
  pal.className = "wide";
  const palSel = document.createElement("select");
  const palNames = [...Object.keys(PALETTES), ...(styleSources.theme ? ["Theme"] : [])];
  for (const name of palNames) {
    const opt = document.createElement("option");
    opt.value = name;
    opt.textContent = name;
    palSel.appendChild(opt);
  }
  palSel.value = state.paletteName;
  palSel.addEventListener("change", () => {
    state.paletteName = palSel.value;
    // An explicit pick — "Default" included — replaces a custom palette the
    // loaded chart brought with it.
    delete state.style?.palette;
    renderPreview();
  });
  // Read the deck's theme accent colors (PowerPointApi 1.10) as a palette.
  const themeBtn = document.createElement("button");
  themeBtn.type = "button";
  // THE SAME TRAP AS THE TWO DECK-STYLE BUTTONS, and found by sweeping for it:
  // `renderOptions()` is called at module scope, so this gate is first evaluated
  // before `Office.context` exists and answers false inside PowerPoint. It is
  // less visible than those two only because an incidental re-render can undo
  // it — which makes it worse to diagnose, not better. An id puts it under
  // `syncHostOnlyButtons` with its siblings.
  themeBtn.id = "style-deck-theme";
  themeBtn.textContent = "Use deck theme";
  themeBtn.disabled = !isPowerPointHost();
  themeBtn.addEventListener("click", async () => {
    const loaded = await loadThemePalette();
    if (!loaded) {
      themeBtn.textContent = t("Theme unavailable");
      return;
    }
    styleSources.theme = loaded;
    if (![...palSel.options].some((o) => o.value === "Theme")) {
      const opt = document.createElement("option");
      opt.value = "Theme";
      opt.textContent = "Theme";
      palSel.appendChild(opt);
    }
    state.paletteName = "Theme";
    palSel.value = "Theme";
    // The panel is NOT rebuilt for this: the Theme option was added above and the
    // swatches follow the palette from the preview. The rebuild shut the Colours
    // group the person was working in and destroyed the button they had just
    // pressed, taking keyboard focus with it. It was also what put a "Theme
    // unavailable" from an earlier try back to the button's own words, so that
    // is done by hand.
    themeBtn.textContent = t("Use deck theme");
    renderPreview();
  });
  palSel.setAttribute("aria-label", "Palette");
  pal.append("Palette ", palSel, " ", themeBtn);
  if (offersControl(state.kind, "palette")) G.colours.body.appendChild(pal);

  // The per-series swatches are FILLED by `syncSeriesSwatches`, below and from
  // every place the sheet or the palette changes — not built here once.
  const colors = document.createElement("div");
  colors.className = "wide series-colors";
  G.colours.body.appendChild(colors);
}

const CONTROLS = "input, select, textarea, button";

/** What identifies a control across a rebuild: its kind, its data key or aria name, and its label's opening words. */
function controlSignature(el: Element): string {
  const input = el as HTMLInputElement;
  const label = (el.closest("label")?.textContent ?? "").trim().slice(0, 30);
  return [el.tagName, input.type, el.id, el.getAttribute("data-number-key"), el.getAttribute("aria-label"), label].join(
    "|",
  );
}

/**
 * The control that has focus inside the panel, as something that survives the panel
 * being emptied. Ctrl+Z from the Gridlines box undoes a column edit and, when that moved an
 * index field, rebuilds this panel: the focused element was removed and focus fell to
 * <body>, so the next keystroke or Tab started from the top of the page. Returned
 * is a function that puts focus on the same control in the new panel.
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
  // think-cell surfaces these controls contextually on the chart; in the pane
  // they're grouped so the long list stays scannable.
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
    // The groups the person had open stay open: this panel is rebuilt for a
    // chart type pick and a load, and it used to snap all but Labels shut under
    // the pointer.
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
  restoreFocus();
}

/** The series the sheet holds now: its rows under the header. */
const seriesNow = (): number => Math.max(0, state.sheet.cells.length - 1);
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

/**
 * The zero-based category a from/to box names. An emptied box is the first one, which is where the engine clamps it too; it
 * used to be stored as -1 and come back as 0 when the chart was opened again. `putBack` shows that when the box is left.
 */
const categoryIn = (box: HTMLInputElement): number => {
  const n = Math.max(1, Math.trunc(Number(box.value)) || 1);
  // Not past the box's own maximum (the categories the sheet holds now). Only the value read out is clamped: a stored one is not
  // rewritten when the data later shrinks, the engine clamps it as it draws.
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
  const wrap = document.createElement("label");
  wrap.className = "wide";
  const cb = document.createElement("input");
  cb.type = "checkbox";
  cb.checked = !!current;
  // Bounded by the sheet as it is NOW: renderOptions runs again after a category is added or
  // removed or the sheet is transposed, so an unticked pair names the new last category and a
  // ticked one keeps the person's indices under a max that is true.
  const from = numInput((current?.from ?? 0) + 1, 1, nCats, "categories");
  const to = numInput((current?.to ?? Math.max(0, nCats - 1)) + 1, 1, nCats, "categories");
  const emit = () => onChange(cb.checked ? { from: categoryIn(from), to: categoryIn(to) } : undefined);
  [from, to].forEach(putBack);
  cb.addEventListener("change", emit);
  from.addEventListener("input", emit);
  to.addEventListener("input", emit);
  cb.setAttribute("aria-label", label);
  from.setAttribute("aria-label", "From category");
  to.setAttribute("aria-label", "To category");
  wrap.append(cb, label, " from ", from, " to ", to);
  return wrap;
}
