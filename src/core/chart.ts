import type {
  ChartConfig,
  ChartData,
  ChartKind,
  ChartStyle,
  Decorations,
  LayoutAnchors,
  NumberFormat,
  Series,
} from "./types";
import { flattenPieces, type Scene } from "./scene";
import { maxOf, minOf, pushAll, settle, settledSum } from "./agg";
import { MAX_CATEGORIES, MAX_DECORATION_ITEMS, MAX_SERIES } from "./node-estimate";
import { DEFAULT_DECOR, resolveStyle, seriesColor } from "./style";
import { isReadableColor, plateFill } from "./color";
import { authoredNumber, categoryAt, finiteNumber, isPareto } from "./authored-number";
import { authoredDetailGroups, authoredIndices, bandAxis, drawnValueLine } from "./authored-indices";
import { authoredStyle } from "./authored-style";
import { capText, isNoText, isRest, labelText, nameText, oneLine, restName } from "./authored-text";
import { cleanOffsets, fewFields, isRecord, type ObjectFields, plainParts } from "./config-parts";
import { layoutColumns, layoutCombo } from "./layout/column";
import { layoutWaterfall, waterfallExtent, waterfallFormat, waterfallNumbers } from "./layout/waterfall";
import { comboColumnsChart, comboExtent } from "./layout/combo-base";
import { columnPositiveTotal, drawnStack, stackExtent } from "./layout/totals";
import { clusteredTopValue } from "./layout/column-totals";
import { layoutMekko } from "./layout/mekko";
import { clearNumbersOfCut } from "./axis-break-text";
import { drawsBump, drawsSlope, drawsSparkline, layoutLine, sparkGutters, withSparkGutters } from "./layout/line";
import { BAND_HIGH, BAND_LOW, BAND_ROW, splitBandRows } from "./layout/line-draw";
import { butterflyDraws, layoutButterfly } from "./layout/butterfly";
import { layoutScatter, spreadCap } from "./layout/scatter";
import { layoutGantt } from "./layout/gantt";
import { layoutPie } from "./layout/pie";
import { noMarksReason } from "./named-rows";
import { boxplotExtent, layoutBoxplot } from "./layout/boxplot";
import { layoutRadar } from "./layout/radar";
import { layoutHeatmap } from "./layout/heatmap";
import {
  asList,
  categoryNoun,
  countNamed,
  drawnCategoryIndices,
  drawnSeries,
  rowsAreObservations,
  spokenCategory,
  spokenSeries,
} from "./describe-series";
import { layoutTilemap } from "./layout/tilemap";
import { inkLineNumbers } from "./layout/combo-fill-index";
import { layoutCascade } from "./layout/cascade";
import { layoutFunnel } from "./layout/funnel";
import { layoutWaffle } from "./layout/waffle";
import { layoutTreemap } from "./layout/treemap";
import { layoutSunburst } from "./layout/sunburst";
import { layoutViolin } from "./layout/violin";
import { candleRows, layoutCandlestick } from "./layout/candlestick";
import {
  cutOf,
  drawsLogAxis,
  hasPlaceOnAxis,
  MIN_LABEL_FS,
  footnoteNode,
  footnoteRowH,
  notedTotal,
  notedTotalFormat,
  titleHeight,
  titleInkBottom,
  titleNode,
  decadeUnder,
  logFloor,
  livableScale,
  printedSeriesName,
} from "./layout/frame";
import { settleGrowthCaption } from "./growth-arrow";
import { clearNumbersOfWhiskers } from "./whisker-numbers";
import { barsByCategory, clearTargetGap, clearTargetTicks, targetGapNodes } from "./target-gap";
import { arrowShortfall, bandNodes, cagrArrowNodes, calloutNodes, categorySpan, decorationNodes } from "./decor";
import { bringToFront, settleBandLabels } from "./band-labels";
import { inkOverZones } from "./zone-ink";
import { settleValueLineLabels } from "./value-line-labels";
import { differenceHitsText, settleDifferenceCaption } from "./diff-caption";
import {
  clearCallouts,
  bubblesInTheWay,
  TAIL_KEEPS_OFF_SETTLED,
  clearComboLines,
  clearWhiskers,
  trimCalloutTails,
  clearGrandTotal,
  liftGrandTotal,
  clearTotalsOfLevelLines,
  breakLevelsAtEndNumbers,
  isLevelLine,
  resolveLabelCollisions,
  unplaceableComboLabels,
  tickLabelsUnderPointLabels,
  tightBox,
} from "./collide";
import { liftNumbersFromBubbles, stepNumbersOffLines } from "./layout/step-off";
import {
  formatNumber,
  niceEnds,
  ticksFromSetEnds,
  authoredDecimals,
  resolveFormat,
  yearsBetween,
  tickStepFloor,
  cellReader,
  MAX_LOCALE_CHARS,
  isWhole,
} from "./format";
import type { RectNode, SceneNode, TextNode } from "./scene";
import { clipTextToFrame, drawSwatches, finiteNodes, holdLines } from "./scene";
import type { LayoutResult } from "./layout/column";
import { buildComboBothWays } from "./layout/column-combo";
import { keepInCanvas, shifted } from "./multiples-fit";
import { endPassContext } from "./end-pass";
import { checkNodeBudget, nodesHeldBefore, withEndPass, withNodesHeld } from "./node-budget";

export const DEFAULT_SIZE = { width: 480, height: 300 };

/**
 * The kinds whose layout reads `horizontal` and rotates; `normalizeConfig` drops the flag for every other kind.
 * A list rather than derived, as no layout can be asked whether it consulted the flag: `test/layouts.test.ts`
 * fails if what `normalizeConfig` keeps and what the layouts do disagree, in either direction.
 */
const ROTATABLE_KINDS: ReadonlySet<ChartKind> = new Set<ChartKind>([
  "stacked",
  "clustered",
  "stacked100",
  "combo",
  "waterfall",
  "mekko",
  "line",
  "area",
  "boxplot",
]);

/**
 * The ceiling for a chart dimension, in points. pptxgenjs treats any number >= 100 inches as EMU already, and 7200pt
 * is exactly 100 inches (`7200 / 72 === 100`), so a clamp to 7200 would land on the broken value and write
 * `<a:ext cx="100"/>`. 7199 stays under it and is still seven times the widest slide.
 */
const MAX_DIM = 7199;

/**
 * A chart dimension the rest of the engine can rely on: `fallback` unless `v` is a positive finite number, else `v`
 * capped at `MAX_DIM`. Exported because the pane needs the same rule before `buildChart` sees the config
 * (`??` lets `NaN` through), and two clamps agree only until somebody changes one.
 */
export function clampDim(v: number | undefined, fallback: number): number {
  const n = finiteNumber(v) ?? 0;
  return n > 0 ? Math.min(n, MAX_DIM) : fallback;
}

/** The longest suffix: it is printed on every number. */
const MAX_SUFFIX_CHARS = 60;

/**
 * Every free-text field of a config held to `MAX_TEXT_CHARS` (category and series names to less, in `nameText`).
 * The same object comes back for each part that needs no change.
 */
function capTexts(cfg: ChartConfig): ChartConfig {
  const top = cleanFields(cfg, ["title", "footnote", "valueAxisTitle"], textField);
  // A blank word is no word: the engine's own is used.
  const labels = cleanFields(top.labels, ["other", "cumulative"], (v) => nameText(textField(v)) || undefined);
  const numberFormat = cleanFields(top.numberFormat, ["suffix"], (v) => capText(textField(v), MAX_SUFFIX_CHARS));
  const decorations = capDecorationText(top.decorations);
  if (labels === top.labels && numberFormat === top.numberFormat && decorations === top.decorations) return top;
  return {
    ...top,
    ...(labels !== top.labels ? { labels } : {}),
    ...(numberFormat !== top.numberFormat ? { numberFormat } : {}),
    ...(decorations !== top.decorations ? { decorations } : {}),
  };
}

function capDecorationText(decor: Partial<Decorations> | undefined): Partial<Decorations> | undefined {
  if (!decor || typeof decor !== "object") return decor;
  let out: Partial<Decorations> | undefined;
  const entries = <T>(list: T[] | undefined, keys: readonly string[]): T[] | undefined => {
    if (!Array.isArray(list)) return list;
    const fixed = list.map((e) => cleanFields(e, keys, textField));
    return fixed.every((e, i) => e === list[i]) ? list : fixed;
  };
  const callouts = entries(decor.callouts, ["text"]);
  const bands = entries(decor.bands, ["label"]);
  if (callouts !== decor.callouts) out = { ...decor, callouts };
  if (bands !== decor.bands) out = { ...(out ?? decor), bands };
  const q = decor.quadrants;
  if (q && typeof q === "object" && Array.isArray(q.labels)) {
    const labels = q.labels.map((l) => textField(l) ?? "") as typeof q.labels;
    if (labels.some((l, i) => l !== q.labels![i])) out = { ...(out ?? decor), quadrants: { ...q, labels } };
  }
  return out ?? decor;
}

// Hard ceilings on grid size: buildChart is fed arbitrary authored JSON, and millions of categories × thousands of
// series would make normalizeData allocate ~10⁹ cells. Far above any real chart (a multi-year daily calendar heatmap
// is ~1–4k days), so truncating past them is a no-op for valid input.
export { MAX_CATEGORIES, MAX_SERIES };

/**
 * `labelText` for a free-text field: an object, a list or `false` is no text and is dropped, rather than drawn as "[object Object]",
 * and a field left out stays out.
 */
const textField = (v: unknown): unknown => (isNoText(v) ? undefined : v == null ? v : labelText(v));

const NO_DATA = "chart config has no `data` object (needs at least `{ categories: [], series: [] }`)";

/** A series' cells as they are drawn, one per category, and whether one of them is a date a Gantt row spells. */
function seriesCells(s: Series, n: number, kind: ChartKind, locale?: string) {
  const raw: unknown[] = Array.isArray(s.values) ? s.values : [];
  const read = cellReader(kind, labelText(s.name), locale);
  let dated = false;
  const values = Array.from({ length: n }, (_, c) => {
    const { value, date } = read(raw[c]);
    if (date && value !== null) dated = true;
    return value;
  });
  return { values, dated };
}

const rowCells = (row: (number | null)[] | undefined, n: number): (number | null)[] | undefined =>
  Array.isArray(row) ? Array.from({ length: n }, (_, c) => finiteNumber(row[c]) ?? null) : undefined;

/**
 * The data with every cell as the engine reads it, for the pane's sheet: a typed cell takes more spellings of a number than a config's
 * does (`"1,234"`, `"35%"`), and a chart opened there would come to hold numbers it does not draw.
 */
export function withReadCells(data: ChartData, kind: ChartKind, locale?: string): ChartData {
  const n = data.categories.length;
  let dates = data.dates;
  const series = data.series.map((s) => {
    const { values, dated } = seriesCells(s, n, kind, locale);
    if (dated) dates ??= true;
    return { ...s, values };
  });
  return {
    ...data,
    series,
    hundredPercent: rowCells(data.hundredPercent, n),
    xExtent: rowCells(data.xExtent, n),
    dates,
  };
}

/** Coerce a data block to trustworthy arrays: every series padded to the category count, non-finite cells nulled, per-category arrays aligned. */
function normalizeData(raw: ChartData, kind: ChartKind, locale?: string): ChartData {
  // A config with no data object is refused deliberately and by name: a silent empty frame would be worse than an
  // error for a batch renderer, which needs a sentence saying what was wrong. An empty `{}` is still fine.
  if (!isRecord(raw)) throw new Error(NO_DATA);
  const data = fewFields(raw);
  const categories = (Array.isArray(data.categories) ? data.categories : []).slice(0, MAX_CATEGORIES).map(nameText);
  const n = categories.length;
  // Whether a Gantt row arrived as a calendar. The conversion below turns an ISO string into days-since-epoch, which
  // cannot say where it came from, and `layoutGantt` gates everything calendar on `data.dates`. The flag is `|| undefined`
  // rather than `false`, so a config that never carried dates is unchanged.
  let sawDate = false;
  const series = (Array.isArray(data.series) ? data.series : [])
    .slice(0, MAX_SERIES)
    // A null entry has no name and would die in every `s.name.trim()`; a series that is not an object is not a series.
    .filter((s) => isRecord(s))
    .map((s) => {
      const { values: cells, dated } = seriesCells(s, n, kind, locale);
      // A cell may hold a sum of the sheet's own (=A1+A2-A3).
      const largest = cells.reduce((m: number, v) => Math.max(m, Math.abs(v ?? 0)), 0);
      const values = cells.map((v) => (v === null ? v : settle(v, largest)));
      if (dated) sawDate = true;
      // Always a string, even with no name at all: `Series.name` is a string and callers act on it unguarded
      // (`s.name.trim()`). An empty name is dropped by the one consumer that lists names, as an absent one is.
      const named = { ...fewFields(s), name: nameText(s.name) };
      // A colour is a string a renderer can read, or it is no colour; dropped, the kind draws its palette colour.
      if (named.color != null && !isReadableColor(named.color)) delete named.color;
      if (Array.isArray(named.colors)) {
        const pick = (c: number) => (isReadableColor(named.colors![c]) ? named.colors![c] : null);
        return { ...named, values, colors: Array.from({ length: n }, (_, c) => pick(c)) };
      }
      // A list or nothing, as `style.palette` is (see `dropPaletteThatIsNoList`): a
      // string's characters are not per-category colours.
      if (named.colors != null) delete named.colors;
      return { ...named, values };
    });
  // `Array.isArray`, not truthiness: a falsy non-array (`xExtent: NaN`) would be handed straight back and die on
  // `.some`. Every cell is read as the series' cells are, so a NaN or infinite extent cannot reach the mekko.
  return {
    ...data,
    categories,
    series,
    hundredPercent: rowCells(data.hundredPercent, n),
    xExtent: rowCells(data.xExtent, n),
    // An author's `dates` is kept; otherwise it is set only when a Gantt row parsed as a calendar (see `sawDate`).
    dates: data.dates ?? (sawDate || undefined),
  };
}

/**
 * Decoration keys whose value is a list of objects the layout iterates with named fields and no guard, so a value of
 * the wrong shape (`valueLines: "mean"`) crashes rather than mis-renders. `labelContent` is
 * a list of words, read by `option-words.ts`.
 */
const OBJECT_LIST_DECORATIONS = ["valueLines", "callouts", "bands"] as const;

/** `decorations.labelContent`, already read as a list of its words, with each word once: every segment label formats the whole list. */
const cleanLabelContent = (v: Decorations["labelContent"]) => (v && new Set(v).size < v.length ? [...new Set(v)] : v);

/**
 * Keep only the entries of those lists that the layout can read: an array of non-null objects, or nothing. Dropping
 * beats repairing: there is no sensible reading of `"mean"` as a value line, and guessing would make a typo
 * silently mean something.
 */
function cleanDecorations(decor: Partial<Decorations>): Partial<Decorations> {
  let out: Record<string, unknown> | undefined;
  // `fillBetween` is a pair of series indices that the line layout destructures, which throws on anything that is not
  // iterable; it is checked as the pair it is.
  const fb: unknown = decor.fillBetween;
  const pair = authoredIndices(fb);
  if (fb !== undefined && !(pair === fb && pair?.length === 2)) {
    out = { ...decor } as Record<string, unknown>;
    if (Array.isArray(fb) && fb.length === 2 && pair?.length === 2) out.fillBetween = pair;
    else delete out.fillBetween;
  }
  const cleanContent = cleanLabelContent(decor.labelContent);
  if (cleanContent !== decor.labelContent) {
    out = { ...(out ?? decor), labelContent: cleanContent };
  }
  for (const key of OBJECT_LIST_DECORATIONS) {
    const v: unknown = decor[key];
    if (v === undefined) continue;
    const objects = Array.isArray(v) ? v.filter(isRecord) : [];
    const kept = objects
      .slice(0, MAX_DECORATION_ITEMS)
      .map((e) => cleanEntryNumbers(key, singleValues(e as object)))
      .filter((e) => e !== null);
    // The same array comes back unless something was wrong.
    if (Array.isArray(v) && kept.length === v.length && kept.every((e, i) => e === v[i])) continue;
    out ??= { ...decor } as Record<string, unknown>;
    if (kept.length) out[key] = kept;
    else delete out[key];
  }
  for (const key of ["cagr", "difference", "variance", "valueLine"] as const) {
    const v: unknown = (out ?? decor)[key];
    if (!v || typeof v !== "object" || Array.isArray(v)) continue;
    const single = spelledNumbers(singleValues(v) as Record<string, unknown>, numbersOf(key));
    if (single === v) continue;
    out ??= { ...decor } as Record<string, unknown>;
    out[key] = single;
  }
  // The crossing of the quadrants is one point: with either half no number there is none.
  const q: unknown = (out ?? decor).quadrants;
  if (isRecord(q)) {
    const at = spelledNumbers(q, numbersOf("quadrants"));
    const placed = Number.isFinite(at.x) && Number.isFinite(at.y);
    if (at !== q || !placed) out = { ...(out ?? decor), quadrants: placed ? at : undefined };
  }
  const numbers = cleanFields(
    cleanFields(out ?? decor, ["fillOpacity"], finiteNumber) as Partial<Decorations>,
    // The first category that is a forecast, whole as every index is. One past the end stays: nothing is a forecast.
    ["forecastFrom"],
    (v) => {
      const at = finiteNumber(v);
      return at === undefined ? undefined : Math.max(0, Math.round(at));
    },
  );
  if (numbers !== (out ?? decor)) out = numbers as Record<string, unknown>;
  // The legacy single value line is held to the same rule as the list.
  const legacy: unknown = (out ?? decor).valueLine;
  const line = legacy && typeof legacy === "object" ? cleanEntryNumbers("valueLines", legacy) : legacy;
  if (line !== legacy) {
    out ??= { ...decor } as Record<string, unknown>;
    if (line) out.valueLine = line;
    else delete out.valueLine;
  }
  // A CAGR pair reads left to right however it was written (the reverse pair is the same rate), and is put that way
  // round here, before any category sort moves its ends.
  const cg: unknown = (out ?? decor).cagr;
  const ends = cg && typeof cg === "object" ? (cg as { from: number; to: number }) : null;
  if (ends && (authoredNumber(ends.from) ?? NaN) > (authoredNumber(ends.to) ?? NaN)) {
    out ??= { ...decor } as Record<string, unknown>;
    out.cagr = { ...ends, from: ends.to, to: ends.from };
  }
  return (out as Partial<Decorations> | undefined) ?? decor;
}

/** What a decoration holds its fields in: itself, or each entry of its list. */
type Entry<T> = NonNullable<T> extends readonly (infer E)[] ? E : NonNullable<T>;
type NumberFields<E> = E extends object
  ? { [K in keyof E]-?: NonNullable<E[K]> extends number ? K : never }[keyof E]
  : never;

/**
 * The number fields of every decoration made of objects, each read as a number at the entrance: a sort or a fold looks an index up,
 * and a value places a line. The type names every one that this list lacks, so a new field cannot be forgotten.
 */
const DECORATION_NUMBERS: {
  [K in "cagr" | "difference" | "variance" | "valueLines" | "valueLine" | "callouts" | "bands" | "quadrants"]: Record<
    NumberFields<Entry<Decorations[K]>>,
    true
  >;
} & {
  [
    K in keyof Decorations as K extends "legendAlso"
      ? never
      : NumberFields<Entry<Decorations[K]>> extends never
        ? never
        : K
  ]-?: unknown;
} = {
  cagr: { from: true, to: true, series: true, periods: true },
  difference: { from: true, to: true, series: true, fromValueLine: true },
  variance: { actual: true, reference: true },
  valueLines: { value: true },
  valueLine: { value: true },
  callouts: { dx: true, dy: true, category: true, series: true },
  bands: { from: true, to: true },
  quadrants: { x: true, y: true },
};
const numbersOf = (key: keyof typeof DECORATION_NUMBERS): string[] => Object.keys(DECORATION_NUMBERS[key]);

/** `e` with a number written as text ("50") read as that number, and anything else that is none as null. */
function spelledNumbers(e: Record<string, unknown>, fields: readonly string[]): Record<string, unknown> {
  const odd = fields.filter((f) => e[f] != null && typeof e[f] !== "number");
  return odd.length ? { ...e, ...Object.fromEntries(odd.map((f) => [f, authoredNumber(e[f]) ?? null])) } : e;
}

/** A number JSON cannot hold: null, NaN or an infinity. `JSON.stringify` turns the last two into null. */
function isLostNumber(v: unknown): boolean {
  return v === null || (typeof v === "number" && !Number.isFinite(v));
}

/**
 * One decoration entry with the numbers JSON would change put right, or null when it cannot be drawn without one.
 * A shape tag stores the config as JSON, where Infinity and NaN become null, so both spellings must give one answer:
 * a callout nudge that is no number is not applied; a value line with no value and a band with no end are dropped.
 * The same object comes back when nothing needs changing.
 */
function cleanEntryNumbers(key: (typeof OBJECT_LIST_DECORATIONS)[number], entry: unknown): object | null {
  const e = spelledNumbers(entry as Record<string, unknown>, numbersOf(key));
  if (key === "callouts") {
    if (!isLostNumber(e.dx) && !isLostNumber(e.dy)) return e;
    const fixed = { ...e };
    if (isLostNumber(e.dx)) delete fixed.dx;
    if (isLostNumber(e.dy)) delete fixed.dy;
    return fixed;
  }
  // Settled here, so that the axis, the drawing and Same scale read one mode.
  if (key === "valueLines") return drawnValueLine(e);
  if (isLostNumber(e.from) || isLostNumber(e.to)) return null;
  const axis = bandAxis(e.axis);
  if (e.axis !== axis) return cleanEntryNumbers(key, { ...e, axis });
  // A band colour that is no readable colour is dropped, so the band draws in the default grey.
  return e.color == null || isReadableColor(e.color) ? e : { ...e, color: undefined };
}

const NUMBER_FORMAT_FIELDS: readonly string[] = [
  "decimals",
  "suffix",
  "forceSign",
  "locale",
  "grouping",
  "autoFrom",
  "autoWhole",
] satisfies (keyof NumberFormat)[];

/** A `numberFormat` without anything that is no field of it or a locale longer than any. */
function knownNumberFormat(v: ChartConfig["numberFormat"]): ChartConfig["numberFormat"] {
  if (v == null) return v;
  const rec = v as unknown as Record<string, unknown>;
  const usable = (k: string) =>
    !(rec[k] && typeof rec[k] === "object") && !(k === "locale" && String(rec[k]).length > MAX_LOCALE_CHARS);
  const known = NUMBER_FORMAT_FIELDS.filter((k) => rec[k] !== undefined && usable(k));
  return Object.fromEntries(known.map((k) => [k, rec[k]])) as unknown as NumberFormat;
}

/** The decorations that are an object or a list; every other one is a word, a number or a switch. */
const OBJECT_DECORATIONS: Record<ObjectFields<Decorations>, true> = {
  legendAlso: true,
  variance: true,
  labelContent: true,
  cagr: true,
  difference: true,
  valueLines: true,
  valueLine: true,
  callouts: true,
  bands: true,
  quadrants: true,
  fillBetween: true,
};

/** `rec` without the fields that hold an object or a list where a single value belongs: each reader would turn it to text again for every point drawn. */
function singleValues<T extends object>(all: T, mayBeObjects: object = {}): T {
  const rec = fewFields(all);
  let out: T | undefined;
  for (const k of Object.keys(rec) as (keyof T & string)[]) {
    const v = rec[k];
    if (v !== null && typeof v === "object" && !Object.keys(mayBeObjects).includes(k)) delete (out ??= { ...rec })[k];
  }
  return out ?? rec;
}

/**
 * `numberFormat.decimals` out of authored JSON: a numeric string is the count it spells, and everything else is left
 * as written. Not `authoredNumber`, which would drop `"auto"`, the documented value; a count that is no number at all
 * prints whole numbers (`safeDecimals` answers 0), and a repair is not the place to change that.
 */
export function authoredDecimalsCount(v: unknown): unknown {
  const auto = typeof v === "string" && v.length < 20 && v.trim().toLowerCase() === "auto";
  return auto ? "auto" : (finiteNumber(v) ?? v);
}

/**
 * Repair the named numeric fields of a nested option object: a value that is no number is dropped, so the consumer's
 * own `??` default applies, and a numeric string becomes the number. The same object comes back unless something was
 * wrong. An option that is not an object is read as absent downstream.
 */
function cleanNumbers<T>(obj: T, keys: readonly string[]): T {
  return cleanFields(obj, keys, authoredNumber);
}

/**
 * `cleanNumbers` for any field `repair` can read: it answers the value the field should hold, the same object when
 * nothing needs changing, or undefined when there is no reading of it, and then the field is dropped.
 */
function cleanFields<T>(obj: T, keys: readonly string[], repair: (v: unknown) => unknown): T {
  if (!obj || typeof obj !== "object" || Array.isArray(obj)) return obj;
  const rec = obj as Record<string, unknown>;
  let out: Record<string, unknown> | undefined;
  for (const key of keys) {
    const v = rec[key];
    if (v == null) continue;
    const n = repair(v);
    if (n === v) continue;
    const repaired = (out ??= { ...rec });
    if (n === undefined) delete repaired[key];
    else repaired[key] = n;
  }
  return (out as T | undefined) ?? obj;
}

/**
 * Whether Same scale pinned this table of sparklines (`autoMax` marks it), which nobody chose. With one series there is
 * no table and the chart takes part in Same scale as any other. Asked of a config nothing has checked yet.
 */
export function pinnedOnTable({ kind, multiples, decorations, scale, data }: ChartConfig): boolean {
  if (!(multiples && drawsSparkline({ kind, decorations }) && scale?.max) || !MULTIPLES_KINDS.includes(kind))
    return false;
  if ((scale as { autoMax?: number }).autoMax !== scale.max) return false;
  const rows: unknown[] = Array.isArray(data?.series) ? data.series : [];
  const names = rows
    .slice(0, MAX_SERIES)
    .filter((s): s is Series => isRecord(s))
    .map((s) => labelText(s.name));
  return carriedRowRoles(kind, names).filter((role) => role === null).length > 1;
}

/**
 * Coerce a possibly-malformed ChartConfig into one the layout engine can trust. It repairs rather than throws, and
 * every branch is a no-op unless the field is out of range, so valid configs render identically.
 */
export function normalizeConfig(given: ChartConfig): ChartConfig {
  // A list is no config, and is refused before it is copied: millions of entries would each become a field.
  if (!isRecord(given)) throw new Error(NO_DATA);
  const cfg = plainParts(fewFields(given));
  const width = clampDim(cfg.width, DEFAULT_SIZE.width);
  const height = clampDim(cfg.height, DEFAULT_SIZE.height);

  // `horizontal` is a request to rotate, and only these kinds have a layout that can honour it. It is dropped here
  // rather than at each reader, so the layouts, the decoration gate and the accessible description agree.
  const horizontal = cfg.horizontal && ROTATABLE_KINDS.has(cfg.kind) ? cfg.horizontal : undefined;

  const scale = pinnedOnTable(cfg) ? undefined : authoredScale(cfg.scale);

  const style = authoredStyle(cfg.style);

  // The authored counts and limits are arithmetic too, and each reaches a clamp that passes NaN straight through
  // (see `authoredNumber`), so a non-numeric string such as "auto" is dropped here and the default applies.
  const authored = cleanNumbers(cfg, ["gapWidth", "overlap"]);
  const otherBucket = cleanNumbers(cfg.otherBucket, ["max"]);
  const scatter = cleanNumbers(cfg.scatter, ["spreadLimit", "trendDegree"]);
  const butterfly = cleanNumbers(cfg.butterfly, ["split"]);
  const boxplot = cleanNumbers(cfg.boxplot, ["iqrMultiplier"]);
  const multiples = cleanNumbers(cfg.multiples, ["columns"]);
  // The documented lists are iterated by the layouts, so a scalar would throw out of `buildChart` (see `authoredIndices`).
  const waterfall = cleanFields(
    cleanFields(cfg.waterfall, ["totalIndices", "spacerIndices"], authoredIndices),
    ["detailGroups"],
    authoredDetailGroups,
  );
  const pie = cleanFields(cfg.pie, ["explode", "breakout"], authoredIndices);
  // The break's ends are numbers too: the layout's `to > from` would compare two strings as text ("100" sorts before
  // "50"). A break without two numbers is no break.
  const breakFrom = authoredNumber(cfg.axisBreak?.from);
  const breakTo = authoredNumber(cfg.axisBreak?.to);
  const axisBreak =
    cfg.axisBreak == null
      ? cfg.axisBreak
      : breakFrom !== undefined && breakTo !== undefined
        ? { from: breakFrom, to: breakTo }
        : undefined;
  // `numberFormat.decimals` is `number | "auto"` (see `authoredDecimalsCount`). Only the known fields are kept: the
  // format is copied for every number drawn, so a huge list in its place is costly.
  const numberFormat = cleanFields(knownNumberFormat(cfg.numberFormat), ["decimals"], authoredDecimalsCount);
  const locale = typeof numberFormat?.locale === "string" ? numberFormat.locale : undefined;
  let decorations = cfg.decorations && cleanDecorations(singleValues(cfg.decorations, OBJECT_DECORATIONS));
  // Dropped here like `horizontal`, so that the shared scale of small multiples and the layouts agree on what is a sparkline.
  if (decorations?.sparkline && !drawsSparkline(cfg)) decorations = { ...decorations, sparkline: undefined };

  return capTexts({
    ...authored,
    width,
    height,
    scale,
    style,
    horizontal,
    numberFormat,
    otherBucket,
    scatter,
    butterfly,
    boxplot,
    multiples,
    waterfall,
    pie,
    axisBreak,
    // The bars of a Pareto are columns; on another kind it would turn the chart into a combo of its first series.
    ...(cfg.pareto && !isPareto(cfg) ? { pareto: undefined } : {}),
    data: normalizeData(cfg.data, cfg.kind, locale),
    decorations,
    labelOffsets: cfg.labelOffsets && cleanOffsets(cfg.labelOffsets),
  });
}

const SORTABLE: ChartKind[] = ["stacked", "clustered", "stacked100", "mekko", "pie", "doughnut", "butterfly"];

/** Old category index → new one, after `order` has been applied. */
function positionMap(order: number[]): (i: number) => number {
  const pos = new Map(order.map((oldIdx, newIdx) => [oldIdx, newIdx]));
  return (i: number) => pos.get(i) ?? i;
}

/**
 * Move every per-category decoration through a category permutation, `order[newPosition] = oldIndex`. A decoration
 * belongs to a data point, not a screen position, and `decorationNodes` reads `columnValue[from]`/`[to]` at those
 * indices. An x-band spans a range that an arbitrary permutation does not keep contiguous; its endpoints are moved
 * and re-ordered, which is the best a span can do.
 */
function remapDecorations(cfg: ChartConfig, order: number[]): ChartConfig["decorations"] {
  const { decorations: decor, numberFormat } = cfg;
  if (!decor) return decor;
  const { categories } = cfg.data;
  // Read as the drawing reads it: a category past the end is the last one, wherever the sort puts that one.
  const to = positionMap(order);
  const at = (i: number) => to(categoryAt(i, categories.length) ?? i);
  // The CAGR period is read from the categories as the author ordered them: once sorted, the years no longer rise.
  const withPeriods = (c: NonNullable<Decorations["cagr"]>): NonNullable<Decorations["cagr"]> => {
    if (c.periods != null) return c; // an earlier transform (pareto) already fixed it
    const [from, to] = [categoryAt(c.from, categories.length), categoryAt(c.to, categories.length)];
    if (from == null || to == null) return c;
    const [lo, hi] = [Math.min(from, to), Math.max(from, to)];
    return { ...c, periods: yearsBetween(categories, lo, hi, cfg.kind === "line", numberFormat?.locale) ?? hi - lo };
  };
  // A band is a span, so its ends are put back in order. An arrow is a reading: `from -> to` is the direction the
  // number went, so it keeps its authored orientation (the layout orders where it stands).
  const moved = <T extends { from: number; to: number }>(p: T): T => ({ ...p, from: at(p.from), to: at(p.to) });
  const pair = <T extends { from: number; to: number }>(p: T): T => {
    const [from, to] = [at(p.from), at(p.to)].sort((a, b) => a - b);
    return { ...p, from, to };
  };
  return {
    ...decor,
    ...(decor.callouts ? { callouts: decor.callouts.map((c) => ({ ...c, category: at(c.category) })) } : {}),
    ...(decor.cagr ? { cagr: moved(withPeriods(decor.cagr)) } : {}),
    ...(decor.difference ? { difference: moved(decor.difference) } : {}),
    ...(decor.bands ? { bands: decor.bands.map((b) => (b.axis === "x" ? pair(b) : b)) } : {}),
  };
}

/**
 * A series index that no longer names a series. Out of range on purpose: readers treat an index off the end as "no
 * such series" (arrows and callouts keep their category-wide anchor, the variance tier has nothing to compare).
 * Negative rather than `length`, so a later transform that grows the list cannot make it name something again.
 */
const NO_SERIES = -1;

/**
 * Carry the series indices a decoration holds through a transform that removed or reordered series, as
 * `remapDecorations` carries the category ones. They index `data.series` as authored, which `extractErrorRows`,
 * `collapseOther` and `applyPareto` rewrite. `kept[newIndex]` is the old index of the series now at `newIndex`, or
 * null for one the transform made up (the Other bucket, the cumulative line); a series that did not survive maps to
 * `NO_SERIES`.
 */
function remapSeriesDecorations<T extends Partial<Decorations> | undefined>(decor: T, kept: (number | null)[]): T {
  if (!decor) return decor;
  // `null` is "no series" in a decoration and "made up here" in `kept`: the one must not find the other.
  const at = (old: number | null) => {
    const i = old === null ? -1 : kept.indexOf(old);
    return i < 0 ? NO_SERIES : i;
  };
  const named = <T extends { series?: number }>(o: T): T => (o.series == null ? o : { ...o, series: at(o.series) });
  return {
    ...decor,
    ...(decor.callouts ? { callouts: decor.callouts.map(named) } : {}),
    ...(decor.cagr ? { cagr: named(decor.cagr) } : {}),
    ...(decor.difference ? { difference: named(decor.difference) } : {}),
    ...(decor.variance
      ? { variance: { ...decor.variance, actual: at(decor.variance.actual), reference: at(decor.variance.reference) } }
      : {}),
  };
}

/** Reorder categories (and every per-category array) by column total. */
function sortCategories(cfg: ChartConfig): ChartConfig {
  const sign = cfg.categorySort === "ascending" ? 1 : cfg.categorySort === "descending" ? -1 : 0;
  if (!sign || !SORTABLE.includes(cfg.kind)) return cfg;
  const { data } = cfg;
  // Sort runs before error/target rows are extracted; those carried rows are not real stack contributors, so they
  // are left out of the ranking totals. A pie or doughnut draws its slices from `series[0]` alone (any other row is a
  // radius), so it ranks by that; a butterfly without `split` by its first two. Rank by what is drawn.
  const roles = carriedRowRoles(
    cfg.kind,
    data.series.map((s) => s.name),
  );
  const ranked =
    cfg.kind === "pie" || cfg.kind === "doughnut"
      ? data.series.slice(0, 1)
      : cfg.kind === "butterfly"
        ? data.series.slice(0, butterflyDraws(cfg.butterfly, data.series.length))
        : data.series.filter((_, i) => roles[i] == null);
  // A Marimekko's columns are as wide as their positive cells, so those rank them. A butterfly's negative is a bar of its size.
  const size = cfg.kind === "mekko" ? (v: number) => Math.max(0, v) : cfg.kind === "butterfly" ? Math.abs : Number;
  const totals = data.categories.map((_, c) => ranked.reduce((a, s) => a + size(s.values[c] ?? 0), 0));
  const order = data.categories.map((_, c) => c).sort((a, b) => sign * (totals[a] - totals[b]));
  const pick = <T>(arr: T[] | undefined) => (arr ? order.map((c) => arr[c]) : undefined);
  return {
    ...cfg,
    data: {
      ...data,
      categories: order.map((c) => data.categories[c]),
      // colors is per-category too: a highlight belongs to its data point, not a screen position.
      series: data.series.map((s) => ({
        ...s,
        values: order.map((c) => s.values[c]),
        ...(s.colors ? { colors: pick(s.colors) } : {}),
      })),
      hundredPercent: pick(data.hundredPercent),
      xExtent: pick(data.xExtent),
    },
    decorations: remapDecorations(cfg, order),
    // `pie.explode` and `pie.breakout` are category indices that live outside `decorations`, so `remapDecorations`
    // does not see them; they move with the data points they name.
    ...(cfg.pie ? { pie: remapPieIndices(cfg.pie, order) } : {}),
  };
}

function remapPieIndices(pie: NonNullable<ChartConfig["pie"]>, order: number[]): NonNullable<ChartConfig["pie"]> {
  const at = positionMap(order);
  return {
    ...pie,
    ...(pie.explode ? { explode: pie.explode.map(at) } : {}),
    ...(pie.breakout ? { breakout: pie.breakout.map(at) } : {}),
  };
}

/** Column-family kinds whose series can be collapsed into an "Other" bucket. */
const OTHER_KINDS: ChartKind[] = ["stacked", "clustered", "stacked100"];

/**
 * Collapse the long tail of series into one "Other" segment: keep the
 * (max − 1) largest by absolute total and sum the rest into "Other", so the
 * result has at most `max` series. A series that is called "Other" already goes into it, and the bucket is that series with more
 * in it: its colour, and the arrow or callout that names it. No-op when already within budget. The stacks of a clustered-stacked
 * chart are folded one by one, or one stack's tail would be counted in another; on a kind that draws no stacks the marks say nothing.
 */
function collapseOther(cfg: ChartConfig): ChartConfig {
  const ob = cfg.otherBucket;
  if (!ob || !OTHER_KINDS.includes(cfg.kind)) return cfg;
  const max = Math.max(2, Math.floor(ob.max ?? 5));
  const { series } = cfg.data;
  const totals = series.map((s) => s.values.reduce((a: number, v) => a + Math.abs(v ?? 0), 0));
  const keep = new Set(series.keys());
  const buckets: { from: Series[]; own: number }[] = [];
  const stackOf = (s: Series) => drawnStack(cfg.kind, s);
  for (const stack of new Set(series.map(stackOf))) {
    const at = series.flatMap((s, i) => (stackOf(s) === stack ? [i] : []));
    if (at.length <= max) continue;
    const rank = at.filter((i) => !isRest(series[i].name, cfg.labels)).sort((a, b) => totals[b] - totals[a]);
    const top = new Set(rank.slice(0, max - 1));
    const folded = at.filter((i) => !top.has(i));
    for (const i of folded) keep.delete(i);
    const own = folded.find((i) => isRest(series[i].name, cfg.labels)) ?? -1;
    buckets.push({ from: folded.map((i) => series[i]), own });
  }
  if (!buckets.length) return cfg;
  const kept = series.filter((_, i) => keep.has(i)); // original order preserved
  // A sum of nothing is blank, not zero: a category empty in every folded series would otherwise be a measured 0,
  // which `columnHasData` counts as data (a total of "0", a mean line dragged down). An authored blank is already
  // null; only this synthesized series can make the mistake.
  const sum = (from: Series[]) =>
    cfg.data.categories.map((_, c) => {
      const cells = from.map((s) => s.values[c]).filter((v): v is number => v != null);
      return cells.length ? settledSum(cells) : null;
    });
  const rest = buckets.map(({ from, own }): Series => {
    const { stack } = from[0];
    return { ...(series[own] ?? (stack != null ? { stack } : {})), name: restName(cfg.labels), values: sum(from) };
  });
  return {
    ...cfg,
    data: { ...cfg.data, series: [...kept, ...rest] },
    // The folded series have no index of their own and the survivors moved up (see `remapSeriesDecorations`); null is a bucket
    // of the engine's own.
    decorations: remapSeriesDecorations(cfg.decorations, [...keep, ...buckets.map((b) => (b.own < 0 ? null : b.own))]),
  };
}

/** The series a Pareto sorts as its bars, if there is one. */
function paretoBar(cfg: ChartConfig): ChartConfig["data"]["series"][number] | undefined {
  // The bars are the first series that is neither overlay kind (else a marker series written first would rank the
  // columns by its own benchmark), nor a special row such as Target (this runs before `extractErrorRows` takes them
  // out; `carriedRowRoles` is the test `sortCategories` uses), nor a band row, which is a line's: a bound is no measure to rank by.
  const roles = carriedRowRoles(
    cfg.kind,
    cfg.data.series.map((s) => s.name),
  );
  return cfg.data.series.find(
    (s, i) => s.type !== "line" && s.type !== "marker" && roles[i] == null && !BAND_ROW.test(s.name.trim()),
  );
}

/**
 * Whether the chart is drawn as a Pareto over stacked columns, which has no logarithmic axis. Small multiples draw
 * their panels without it, and clustered columns keep the axis asked for.
 */
export function drawsStackedPareto(cfg: ChartConfig): boolean {
  if (!isPareto(cfg) || cfg.combo?.columns === "clustered") return false;
  const clean = normalizeConfig(cfg);
  return !panelGrid(clean) && !!paretoBar(clean);
}

/**
 * Pareto helper: sort categories by the first bar series descending and overlay a computed cumulative-% line on a
 * secondary axis (the classic 80/20 view). Rewrites the config into a combo.
 */
function applyPareto(cfg: ChartConfig): ChartConfig {
  if (!cfg.pareto) return cfg;
  const bar = paretoBar(cfg);
  // With nothing to sort no Pareto is drawn, and what reads the flag later (the lines' percent format) is not to think one is.
  if (!bar) return { ...cfg, pareto: undefined };
  const order = cfg.data.categories.map((_, c) => c).sort((a, b) => (bar.values[b] ?? 0) - (bar.values[a] ?? 0));
  const pick = <T>(arr: T[] | undefined) => (arr ? order.map((c) => arr[c]) : undefined);
  // The bar keeps its blanks: coalescing them to 0 would hand `columnHasData` a finite number, and an unfilled
  // category would print a total of "0". Only the running share below treats a blank as nothing to add.
  const barVals = order.map((c) => bar.values[c] ?? null);
  const total = barVals.reduce((a: number, v) => a + Math.max(0, v ?? 0), 0) || 1;
  let run = 0;
  const cum = barVals.map((v) => {
    run += Math.max(0, v ?? 0);
    // Unrounded: the label formatter rounds to the authored decimals; only float noise is trimmed, so 99.996% never reads 100.0%.
    return Math.round((run / total) * 100 * 1e9) / 1e9;
  });
  return {
    ...cfg,
    kind: "combo",
    secondaryAxis: true,
    scale: paretoScale(cfg, barVals, total),
    data: {
      ...cfg.data,
      categories: order.map((c) => cfg.data.categories[c]),
      series: [
        // colors follows the permutation like values: a highlight travels with its data point.
        { ...bar, values: barVals, ...(bar.colors ? { colors: pick(bar.colors) } : {}) },
        { name: cfg.labels?.cumulative ?? "Cumulative %", type: "line", values: cum },
      ],
      hundredPercent: pick(cfg.data.hundredPercent),
    },
    // Two series survive and only the bar was authored, so every other index is gone and 1 must not name the cumulative line.
    decorations: remapSeriesDecorations(remapDecorations(cfg, order), [cfg.data.series.indexOf(bar), null]),
  };
}

/** The value lines of a chart, written as a list or as the one of old. */
const valueLinesOf = (decor?: Partial<Decorations> | null): NonNullable<Decorations["valueLines"]> =>
  decor?.valueLines ?? (decor?.valueLine ? [decor.valueLine] : []);

/**
 * The bars' axis of a Pareto ends at their total, so 100% of the line stands level with it and the line starts at the top of the
 * first bar. Not where the author set an end, a break or a logarithmic axis, nor with a negative bar: the axis then
 * starts under zero, and the two cannot agree; nor with a value line above the total, which would be drawn at the total. A sideways one keeps its axis: a bar's number and the line's share its row.
 */
function paretoScale(cfg: ChartConfig, bars: (number | null)[], total: number): ChartConfig["scale"] {
  const { axisBreak, logScale, horizontal } = cfg;
  const scale = livableScale(cfg.scale, [0, maxOf(bars.map((v) => v ?? 0))]);
  // A log scale is the author's own only where one is drawn: on clustered columns.
  const log = logScale && cfg.combo?.columns === "clustered";
  const own = scale?.min != null || scale?.max != null || axisBreak || log || horizontal;
  const over = valueLinesOf(cfg.decorations).some((l) => l.mode === "value" && (l.value ?? 0) > total);
  return own || over || !Number.isFinite(total) || bars.some((v) => (v ?? 0) < 0)
    ? cfg.scale
    : { ...scale, max: total };
}

/** "After" / "Dep" row: a 1-based predecessor index, so it moves with the rows. */
const AFTER_ROW = /^(after|dep(endency)?)$/i;

/**
 * Gantt lanes: regroup task rows under one synthesized header per owner. A stable partition, not a sort: inside a
 * lane the rows keep the order they were written in, as that order is the plan. Tasks with no owner go at the end
 * under a header of their own. `After` values are 1-based row indices, so they are renumbered with the rows.
 */
function applyGanttLanes(cfg: ChartConfig): ChartConfig {
  if (cfg.kind !== "gantt" || cfg.gantt?.lanes !== "owner") return cfg;
  const { data } = cfg;
  const part = (c: string, i: number) => (c.split("|")[i] ?? "").trim();
  // The rows of each owner, first seen first. Unassigned rows keep their own order, after the lanes, under a header of their
  // own: otherwise they would read as the last owner's work and sit inside that owner's summary bar. Named with the caller's
  // word for "Other" (`labels.other`), as the engine stays language-agnostic; an owner of that name comes last, with them.
  const lanes = new Map<string, number[]>();
  const rest: number[] = [];
  let restLane: string | undefined;
  data.categories.forEach((c, i) => {
    const owner = part(c, 1);
    if (owner && !isRest(owner, cfg.labels)) {
      const rows = lanes.get(owner);
      if (rows) rows.push(i);
      else lanes.set(owner, [i]);
      return;
    }
    if (owner) restLane ??= owner;
    rest.push(i);
  });
  if (!lanes.size && restLane === undefined) return cfg;
  if (rest.length) lanes.set(restLane ?? restName(cfg.labels), rest);

  /** New row order: -1 marks a synthesized header. */
  const perm: number[] = [];
  const labels: string[] = [];
  for (const [lane, rows] of lanes) {
    labels.push(lane);
    perm.push(-1);
    for (const i of rows) {
      const c = data.categories[i];
      const act = part(c, 0).replace(/^>+\s*/, "");
      const remark = part(c, 2);
      // Drop the owner from the row — the lane header carries it now.
      labels.push(remark ? `> ${act} |  | ${remark}` : `> ${act}`);
      perm.push(i);
    }
  }

  const oldToNew = new Map<number, number>();
  perm.forEach((old, next) => {
    if (old >= 0) oldToNew.set(old, next);
  });
  return {
    ...cfg,
    data: {
      ...data,
      categories: labels,
      series: data.series.map((s) => ({
        ...s,
        values: perm.map((old, next) => {
          if (old < 0) return null; // synthesized header: no bar
          const v = s.values[old];
          if (v == null || !AFTER_ROW.test(s.name.trim())) return v;
          // Renumber the dependency onto its row's new position.
          const target = oldToNew.get(Math.round(v) - 1);
          return target == null || target === next ? null : target + 1;
        }),
      })),
    },
  };
}

/** Datasheet rows carrying error-bar deltas: Error (±), Error+ / Error−. */
const ERROR_ROW = /^error\s*([+\-−])?$/i;
/** Bullet-chart target row: a bold tick across each column at the value. */
const TARGET_ROW = /^target$/i;
const ERROR_KINDS: ChartKind[] = ["stacked", "clustered", "line", "area"];
/** Kinds that accept a Target row (error bars stay column/line-family). */
const TARGET_KINDS: ChartKind[] = [...ERROR_KINDS, "waterfall"];

/**
 * Pull Error rows out of the data (so they don't render as segments) and
 * return per-category plus/minus deltas. Bars anchor at the column total
 * (single-series charts: the value) or the first line series.
 */
function extractErrorRows(cfg: ChartConfig): {
  cfg: ChartConfig;
  errors: { plus: (number | null)[]; minus: (number | null)[] } | null;
  targets: (number | null)[] | null;
} {
  if (!TARGET_KINDS.includes(cfg.kind)) return { cfg, errors: null, targets: null };
  const rows = ERROR_KINDS.includes(cfg.kind) ? cfg.data.series.filter((s) => ERROR_ROW.test(s.name.trim())) : [];
  const targetRow = cfg.data.series.find((s) => TARGET_ROW.test(s.name.trim()));
  if (!rows.length && !targetRow) return { cfg, errors: null, targets: null };
  // The rows that stay, by position in the list as authored (the rows taken out leave a gap and every series below
  // moves up). Only rows really taken as marks count: a waterfall draws no error bars, so its "Error" row is a series.
  const kept = cfg.data.series.flatMap((s, i) => (rows.includes(s) || s === targetRow ? [] : [i]));
  // A chart whose only rows are these has no series to draw without them: they stay ordinary series (by name, not values).
  if (!kept.length) return { cfg, errors: null, targets: null };
  const pick = (sign: "+" | "-") =>
    cfg.data.categories.map((_, c) => {
      for (const r of rows) {
        const m = r.name.trim().match(ERROR_ROW)!;
        const dir = m[1] === "−" ? "-" : (m[1] ?? "both");
        if ((dir === "both" || dir === sign) && r.values[c] != null) return Math.abs(r.values[c]!);
      }
      return null;
    });
  return {
    cfg: {
      ...cfg,
      data: {
        ...cfg.data,
        series: kept.map((i) => cfg.data.series[i]),
      },
      decorations: remapSeriesDecorations(cfg.decorations, kept),
    },
    errors: rows.length ? { plus: pick("+"), minus: pick("-") } : null,
    targets: targetRow ? cfg.data.categories.map((_, c) => targetRow.values[c] ?? null) : null,
  };
}

/** Kinds whose multi-series data splits cleanly into per-series panels. */
const MULTIPLES_KINDS: ChartKind[] = ["stacked", "clustered", "line", "area", "waterfall", "radar"];

/**
 * Whether the config asks for small multiples: with two data series or more, each is then drawn in a panel of its own,
 * as series 0. A radar whose spokes are scaled against one another, or with a peer band, is drawn whole: both compare
 * the series, and a panel holds one.
 */
export function asksForPanels(
  kind: ChartKind,
  multiples: unknown,
  radar?: ChartConfig["radar"],
  decorations?: Partial<Decorations>,
): boolean {
  const compares = kind === "radar" && !radar?.stacked && !radar?.bars && !!(radar?.perSpoke || decorations?.radarBand);
  return !!multiples && MULTIPLES_KINDS.includes(kind) && !compares;
}

/** Shift a scene's nodes by (dx, dy) and prefix their names. */
function translateNodes(nodes: SceneNode[], dx: number, dy: number, prefix: string): SceneNode[] {
  return nodes.map((node) => {
    const n = { ...node, name: node.name ? `${prefix}${node.name}` : undefined };
    switch (n.kind) {
      case "rect":
      case "text":
      case "chevron":
      case "arrowhead":
        n.x += dx;
        n.y += dy;
        break;
      case "line":
        n.x1 += dx;
        n.y1 += dy;
        n.x2 += dx;
        n.y2 += dy;
        break;
      case "ellipse":
      case "wedge":
      case "symbol":
        n.cx += dx;
        n.cy += dy;
        break;
      case "polygon":
        n.points = n.points.map((p) => ({ x: p.x + dx, y: p.y + dy }));
        break;
      default: {
        // A new SceneNode kind reaching here would be left at the origin panel's coordinates; this makes it a compile error.
        const unreached: never = n;
        return unreached;
      }
    }
    return n;
  });
}

/**
 * The number format of each panel. "auto" decimals are read from the data, so a panel of 2.5 and 7 would print "7.0"
 * beside its neighbour's "10": every panel reads the whole chart's magnitude. An authored count is left alone, and so
 * is a table of sparklines, whose rows are unlike units.
 */
function panelNumberFormat(cfg: ChartConfig, dataSeries: ChartConfig["data"]["series"]): ChartConfig["numberFormat"] {
  if (authoredDecimals(cfg.numberFormat) !== undefined || cfg.decorations?.sparkline) return cfg.numberFormat;
  // A waterfall prints the totals it works out, and they are among the numbers its panels format.
  const printed = (s: ChartConfig["data"]["series"][number]) =>
    cfg.kind === "waterfall" ? waterfallNumbers({ ...cfg, data: { ...cfg.data, series: [s] } }) : s.values;
  const seen = dataSeries.flatMap((s) => printed(s).filter((v): v is number => v != null && Number.isFinite(v)));
  return { ...cfg.numberFormat, autoFrom: maxOf(seen.map(Math.abs), 0), autoWhole: seen.every(isWhole) };
}

/** A small-multiples chart taken apart: its rows, and the grid its panels stand in. */
interface PanelGrid {
  /** The whole chart, its categories sorted. */
  cfg: ChartConfig;
  style: ChartStyle;
  dataSeries: ChartConfig["data"]["series"];
  /** The Error, Target and Band rows, which every panel carries. */
  carried: ChartConfig["data"]["series"];
  cols: number;
  gap: number;
  titleH: number;
  panelW: number;
  panelH: number;
}

/**
 * The rows every panel carries, one of each: what several Error rows add up to is worked out here once, not again in
 * every panel.
 */
function onceEach(cfg: ChartConfig, rows: ChartConfig["data"]["series"]): ChartConfig["data"]["series"] {
  // Two Error rows, a Target and the two edges of a band.
  if (rows.length <= 5) return rows;
  const row = (name: string, values: (number | null)[]) => ({ name, values });
  const series = [row("", []), ...rows];
  const { cfg: rest, errors, targets } = extractErrorRows({ ...cfg, data: { ...cfg.data, series } });
  // The band is drawn from the first row of each edge.
  const edge = (name: RegExp) => rest.data.series.find((s) => name.test(s.name.trim()));
  const edges = [edge(BAND_LOW), edge(BAND_HIGH)].filter((s) => s !== undefined);
  return [
    ...(errors ? [row("Error +", errors.plus), row("Error -", errors.minus)] : []),
    ...(targets ? [row("Target", targets)] : []),
    ...edges,
  ];
}

/** The grid of a chart that is drawn as small multiples; null when the config doesn't call for it or it has no room. */
function panelGrid(rawCfg: ChartConfig): PanelGrid | null {
  const multiples = rawCfg.multiples;
  if (!multiples || !asksForPanels(rawCfg.kind, multiples, rawCfg.radar, rawCfg.decorations)) return null;
  // Categories are sorted once, ranked across the full data, so every panel shares one x-axis (each panel sorting
  // itself would rank by its own single series).
  const cfg = sortCategories(rawCfg);
  const roles = carriedRowRoles(
    cfg.kind,
    cfg.data.series.map((s) => s.name),
  );
  const carried = onceEach(
    cfg,
    cfg.data.series.filter((_, i) => roles[i] != null),
  );
  const dataSeries = cfg.data.series.filter((_, i) => roles[i] == null);
  if (dataSeries.length < 2) return null;

  const style: ChartStyle = resolveStyle(cfg.style);
  const n = dataSeries.length;
  // Whole columns: a fraction would survive `Math.max`/`Math.min` into `si % cols` and misplace the panels.
  const cols = Math.max(1, Math.min(n, Math.floor(multiples.columns ?? (n <= 3 ? n : Math.ceil(Math.sqrt(n))))));
  const rows = Math.ceil(n / cols);
  const gap = 10;
  const titleH = titleHeight(cfg, style);
  const footH = cfg.footnote ? footnoteRowH(cfg.footnote, style) : 0;
  const panelW = (cfg.width - gap * (cols - 1)) / cols;
  const panelH = (cfg.height - titleH - footH - gap * (rows - 1)) / rows;
  // A grid that cannot exist is not drawn. The subtraction above can go negative (many rows on a short chart), and
  // `normalizeConfig`'s `clampDim` would take a size `<= 0` for malformed input and substitute the default height,
  // laying every panel out as a full-size chart. `> 0` and no more, so every size that renders today is unchanged;
  // declining the grid renders the chart whole, as the engine does with any reservation it cannot pay for.
  if (!(panelW > 0) || !(panelH > 0)) return null;
  return { cfg, style, dataSeries, carried, cols, gap, titleH, panelW, panelH };
}

/**
 * A panel's decorations. A callout or an arrow that names a series belongs to that series' panel alone, and the variance
 * pair compares two series no panel has; what names none is on every panel. Another panel's arrow still takes its room
 * here, so that the panels' plots stay equally high; `notHere` names its nodes, to be left out.
 */
function panelDecorations(cfg: ChartConfig, dataSeries: ChartConfig["data"]["series"], own: number) {
  const { callouts, cagr, difference, ...rest } = cfg.decorations ?? {};
  const drawn = new Set(dataSeries.map((s) => cfg.data.series.indexOf(s)));
  const ownIndex = cfg.data.series.indexOf(dataSeries[own]);
  const elsewhere = (o: { series?: number } | undefined) => o?.series !== ownIndex && drawn.has(o?.series ?? -1);
  const here = <T extends { series?: number }>(o: T): T => (drawn.has(o.series ?? -1) ? { ...o, series: 0 } : o);
  const decorations: ChartConfig["decorations"] = {
    ...rest,
    seriesLabels: false,
    variance: undefined,
    callouts: callouts?.filter((c) => !elsewhere(c)).map(here),
    cagr: cagr && here(cagr),
    difference: difference && here(difference),
  };
  const notHere = [...(elsewhere(cagr) ? ["cagr-"] : []), ...(elsewhere(difference) ? ["diff-"] : [])];
  return { decorations, notHere };
}

/**
 * The series of one panel, in the colour it has on the whole chart. One series of radial bars is coloured by category,
 * so there each bar's cell is given that colour, where the sheet does not colour it.
 */
function panelSeries(cfg: ChartConfig, s: Series, color: string): Series {
  if (cfg.kind !== "radar" || !cfg.radar?.bars) return { ...s, color };
  return { ...s, color, colors: cfg.data.categories.map((_, c) => s.colors?.[c] ?? color) };
}

/** The chart each panel is, one per data series. */
function panelConfigs(grid: PanelGrid): ChartConfig[] {
  const { cfg, style, dataSeries, carried, panelW, panelH } = grid;
  const panelFormat = panelNumberFormat(cfg, dataSeries);
  return dataSeries.map((s, si) => ({
    ...cfg,
    multiples: undefined,
    categorySort: undefined, // already applied above, on the full data
    // Pareto reorders categories too: left on, each single-series panel would sort itself and the panels would get
    // contradictory category orders, each growing its own cumulative-% line.
    pareto: undefined,
    title: oneLine(printedSeriesName(s)), // one line for every panel, so that their plots are equally high
    footnote: undefined,
    width: panelW,
    height: panelH,
    data: { ...cfg.data, series: [panelSeries(cfg, s, seriesColor(style, si, s.color)), ...carried] },
    decorations: panelDecorations(cfg, dataSeries, si).decorations,
    numberFormat: panelFormat,
  }));
}

/**
 * Per-panel extent that also covers the carried Error whiskers (base ± delta) and Target rows: `valueExtent` alone
 * treats an error row as a standalone series.
 */
function panelExtent(panel: ChartConfig, range = drawnExtent): ValueExtent | null {
  const { cfg: baseCfg, errors, targets } = extractErrorRows(panel);
  const base = extentOf(baseCfg, range);
  if (!base) return null;
  let { min, max, logMin } = base;
  const vals = baseCfg.data.series[0]?.values ?? [];
  if (errors) {
    vals.forEach((v, c) => {
      if (v == null) return;
      if (errors.plus[c] != null) max = Math.max(max, v + errors.plus[c]!);
      if (errors.minus[c] != null) min = Math.min(min, v - errors.minus[c]!);
    });
  }
  if (targets) {
    for (const t of targets)
      if (t != null) {
        max = Math.max(max, t);
        min = Math.min(min, t);
        if (logMin !== undefined && t > 0) logMin = Math.min(logMin, decadeUnder(t));
      }
  }
  // An end that overflowed is no end: the bars' own stands, as in `widenForAnatomy`.
  return { min: Number.isFinite(min) ? min : base.min, max: Number.isFinite(max) ? max : base.max, logMin };
}

/** The range that holds every panel's; a panel with no numbers has none and does not count. Null when no panel has one. */
function unionExtent(panels: readonly (ValueExtent | null)[]): ValueExtent | null {
  const exts = panels.filter((e) => e !== null);
  if (!exts.length) return null;
  const feet = exts.map((e) => e.logMin).filter((v) => v !== undefined);
  const lows = exts.map((e) => e.low).filter((v) => v !== undefined);
  return {
    min: minOf(exts.map((e) => e.min)),
    max: maxOf(exts.map((e) => e.max)),
    ...(feet.length ? { logMin: minOf(feet) } : {}),
    ...(lows.length ? { low: minOf(lows) } : {}),
  };
}

/**
 * Small multiples: one single-series panel per data series, titled by the
 * series name, laid out in a grid and pinned to one shared value scale so
 * panels compare honestly. Null when the config doesn't call for it.
 */
function buildMultiples(rawCfg: ChartConfig): Scene | null {
  const grid = panelGrid(rawCfg);
  if (!grid) return null;
  const { cfg, style, dataSeries, cols, gap, titleH, panelW, panelH } = grid;
  const panels = panelConfigs(grid);

  // Shared scale across panels; radar (no valueExtent) pins the global data range. Not for a table of sparklines,
  // whose rows are routinely unlike units: a sparkline scales to its own values, and only a scale the author pinned
  // reaches it.
  let scale = cfg.scale;
  // The panels with a logarithmic axis share its foot too, a decade each of them would take from its own lowest value.
  let logPanels: { min: number; max?: number } | undefined;
  if (!cfg.decorations?.sparkline) {
    const exts = panels.map((p) => panelExtent(p));
    // The fallback range (a radar has no `valueExtent`) is the data's own, not 0..max floored at 1, which would clamp
    // a multiples radar of fractions onto a 0..1 web. `|| 1` guards an all-zero range (a pinned 0..0 would divide by
    // zero in every panel's `toR`). The min is the data minimum, so a negative value is not clamped onto the centre.
    const allVals = dataSeries.flatMap((s) => s.values.filter((v): v is number => v != null));
    const shared = unionExtent(exts);
    const data = shared
      ? { min: shared.low ?? shared.min, max: shared.max }
      : { min: minOf(allVals, 0), max: maxOf(allVals, 0) || 1 };
    scale = usablePin(scale, unionExtent(panels.map((p) => panelExtent(p, pinRange))) ?? data);
    // The free end is rounded from the set one, as each panel's own axis is (`ticksFromSetEnds`).
    const ends = niceEnds(scale.min ?? data.min, scale.max ?? data.max, tickStepFloor(cfg.numberFormat));
    const global = { logMin: shared?.logMin, ...ends };
    const max = scale.max ?? global.max;
    if (global.logMin !== undefined && scale.min == null) logPanels = { min: global.logMin, max };
    scale = { min: scale.min ?? global.min, max };
  }

  // The canvas passes the whole composition goes through, run on each part as it is placed so the node budget
  // knows how many nodes the panels so far will leave (every one of them is per node or per panel group).
  const fitToCanvas = (part: SceneNode[]) =>
    clipTextToFrame(aboveLabelFloor(keepInCanvas(part, cfg.width, cfg.height), style.fontSize), cfg.width);
  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) pushAll(nodes, fitToCanvas([titleN]));
  // A table of sparklines: one label and one last-value column for every row, or a period would stand elsewhere in each.
  const rows = cfg.decorations?.sparkline ? panels.map((p) => sparkGutters(p, style)) : [];
  const gutters = rows.length
    ? { labelW: maxOf(rows.map((r) => r.labelW)), endW: maxOf(rows.map((r) => r.endW)) }
    : undefined;
  panels.forEach((pcfg, si) => {
    // Built as a build that already holds the panels before it: one panel is a small part of a scene the budget bounds as a whole.
    const own = logPanels && drawsLogAxis(pcfg) ? logPanels : scale;
    const panel = withNodesHeld(nodes.length, () =>
      withSparkGutters(gutters, () => buildChart({ ...pcfg, scale: own })),
    );
    const { notHere } = panelDecorations(cfg, dataSeries, si);
    const kept = notHere.length ? panel.nodes.filter((n) => !notHere.some((p) => n.name?.startsWith(p))) : panel.nodes;
    const dx = (si % cols) * (panelW + gap);
    const dy = titleH + Math.floor(si / cols) * (panelH + gap);
    pushAll(nodes, fitToCanvas(translateNodes(kept, dx, dy, `p${si}-`)));
    // The panel's own labels and rectangles were not counted while it was built (the canvas passes may still cut
    // them); now they are, so a build past the bound stops here and not at the next panel's first category.
    checkNodeBudget(nodes.length);
  });
  const foot = footnoteNode(cfg, style, String(cfg.footnote ?? ""));
  if (foot) pushAll(nodes, fitToCanvas([foot]));
  return {
    width: cfg.width,
    height: cfg.height,
    nodes,
    // Described from what the panels draw, as `buildChart` does for a single chart: the categories in the order the
    // panels plot them, and the series that became panels (the Error, Target and Band rows carried into every panel
    // are marks, not data series). A row with no number in it has its panel and its title too.
    desc: describeChart({ ...cfg, data: { ...cfg.data, series: dataSeries } }, undefined, dataSeries),
  };
}

/** Human-readable chart-kind names for the accessible description. */
const KIND_LABEL: Record<ChartKind, string> = {
  stacked: "stacked column chart",
  clustered: "clustered column chart",
  stacked100: "100% stacked column chart",
  waterfall: "waterfall chart",
  mekko: "Mekko chart",
  line: "line chart",
  area: "area chart",
  butterfly: "butterfly chart",
  scatter: "scatter plot",
  bubble: "bubble chart",
  gantt: "Gantt chart",
  combo: "combination chart",
  pie: "pie chart",
  doughnut: "doughnut chart",
  boxplot: "box-and-whisker plot",
  radar: "radar chart",
  heatmap: "heatmap",
  tilemap: "tile-grid map",
  cascade: "cascade chart",
  funnel: "funnel chart",
  waffle: "waffle chart",
  treemap: "treemap",
  sunburst: "sunburst chart",
  violin: "violin plot",
  candlestick: "candlestick chart",
};

/**
 * A one-line text alternative for the chart — the accessible description a
 * screen reader reads after the title. Names the kind, the series and the
 * categories; a scatter or bubble chart's are its points and a gantt's its tasks, and the
 * rows those are read from are no series. Deliberately concise; it is a summary, not a data table.
 */
export function describeChart(
  cfg: ChartConfig,
  drawnIndices?: ReadonlySet<number>,
  series: ChartData["series"] = drawnSeries(cfg),
): string {
  // hasOwnProperty, not a bare lookup: `kind: "constructor"` would reach Object.prototype, and `??` does not catch a function.
  const label = (Object.prototype.hasOwnProperty.call(KIND_LABEL, cfg.kind) && KIND_LABEL[cfg.kind]) || "chart";
  // What is drawn, counted: a nameless series or category is still one. A waterfall's blank spacer columns are gaps, not categories.
  const spacers = new Set(cfg.kind === "waterfall" ? asList(cfg.waterfall?.spacerIndices) : []);
  const drawn = drawnIndices ?? new Set(drawnCategoryIndices(cfg));
  const allCats = (cfg.data?.categories ?? [])
    .filter((c, i) => drawn.has(i) && !(spacers.has(i) && !c))
    .map((c) => spokenCategory(cfg.kind, c));
  const cats = allCats.filter(Boolean);
  const seriesNames = series.map((s) => spokenSeries(cfg.kind, s.name)).filter(Boolean);
  const list = (xs: string[], n = 4) =>
    xs.length <= n ? xs.join(", ") : `${xs.slice(0, n).join(", ")} and ${xs.length - n} more`;
  const bits: string[] = [`${label}${cfg.horizontal ? " (horizontal)" : ""}`];
  const [one, many] = categoryNoun(cfg.kind);
  if (one === "point" && !noMarksReason(cfg)) series = [];
  if (series.length && rowsAreObservations(cfg))
    bits.push(`${series.length} observation${series.length === 1 ? "" : "s"}`);
  else if (series.length) bits.push(countNamed(series.length, "data series", seriesNames, list));
  if (allCats.length) bits.push(countNamed(allCats.length, allCats.length === 1 ? one : many, cats, list));
  return bits.join(". ") + ".";
}

type LayoutFn = (cfg: ChartConfig, style: ChartStyle, decor: Decorations) => LayoutResult;

/**
 * The layout each kind is drawn by. A kind with no entry (stacked, clustered,
 * 100%, and anything unrecognised) is a column chart. A Map and not an object, so
 * a hostile `kind` of "constructor" finds nothing rather than a function.
 */
const LAYOUT_BY_KIND = new Map<ChartKind, LayoutFn>([
  ["waterfall", layoutWaterfall],
  ["mekko", layoutMekko],
  ["line", layoutLine],
  ["area", layoutLine],
  ["butterfly", layoutButterfly],
  ["scatter", layoutScatter],
  ["bubble", layoutScatter],
  ["gantt", layoutGantt],
  ["combo", layoutCombo],
  ["pie", layoutPie],
  ["doughnut", layoutPie],
  ["boxplot", layoutBoxplot],
  ["radar", layoutRadar],
  ["heatmap", layoutHeatmap],
  ["tilemap", layoutTilemap],
  ["cascade", layoutCascade],
  ["funnel", layoutFunnel],
  ["treemap", layoutTreemap],
  ["sunburst", layoutSunburst],
  ["violin", layoutViolin],
  ["candlestick", layoutCandlestick],
  ["waffle", layoutWaffle],
]);

/**
 * The kinds that take no decoration stage (cagr and difference arrows, value lines, callouts, label de-collision) and
 * no background bands. This is not the same as a chart on its side: the Error and Target marks follow whichever axis
 * carries the value, so a horizontal bar chart still draws them (the documented bullet-chart recipe is horizontal).
 */
const DECORLESS_KINDS: ReadonlySet<ChartKind> = new Set<ChartKind>([
  "butterfly",
  "scatter",
  "bubble",
  "gantt",
  "pie",
  "doughnut",
  "radar",
  "heatmap",
  "tilemap",
  "cascade",
  "funnel",
  "waffle",
]);

/** Kinds that keep the decoration stage but have no axis a band could stand on: a band would be a rectangle over the whole chart. */
const BANDLESS_KINDS: ReadonlySet<ChartKind> = new Set<ChartKind>(["treemap", "sunburst"]);

/** The Error / Error+ / Error− rows' per-category deltas, as `extractErrorRows` leaves them. */
type ErrorDeltas = { plus: (number | null)[]; minus: (number | null)[] };

/**
 * The pinned scale as a chart of this extent uses it: without an end of zero or less on a logarithmic axis, which has no place
 * for it, and empty where the chart's data cannot live in it. Same Scale asks it too.
 */
export function usablePin(scale: ChartConfig["scale"], ext: ValueExtent): NonNullable<ChartConfig["scale"]> {
  const off = (v: number | undefined) => ext.logMin !== undefined && v != null && v <= 0;
  const pin =
    off(scale?.min) || off(scale?.max)
      ? authoredScale({ min: positive(scale?.min), max: positive(scale?.max) })
      : scale;
  return livableScale(pin, [ext.logMin ?? ext.low ?? ext.min, ext.max]);
}
const positive = (v: number | undefined) => (v != null && v > 0 ? v : undefined);

/** The two set ends of an axis, in order and without one that is no number: a NaN or inverted bound would blank the whole value axis. */
export function authoredScale(scale: ChartConfig["scale"]): ChartConfig["scale"] {
  if (!scale) return scale;
  let min = finiteNumber(scale.min);
  let max = finiteNumber(scale.max);
  if (min != null && max != null && min > max) [min, max] = [max, min];
  return { ...(min != null ? { min } : {}), ...(max != null ? { max } : {}) };
}

/** The kinds whose value axis `scale` pins. A 100% chart, a Marimekko and the kinds with no such axis have their own. */
export const SCALE_KINDS: ChartKind[] = [
  "stacked",
  "clustered",
  "waterfall",
  "line",
  "area",
  "combo",
  "boxplot",
  "radar",
  "violin",
  "candlestick",
];

/**
 * The chart without a pinned scale it has no use for: one no axis of its kind reads, or one its data cannot live in (see `livableScale`), left in the box when other data was pasted.
 * Taken out before anything reads it: the whiskers, the target ticks, the value lines and the room for an arrow each ask the pin.
 */
function withLivableScale(
  cfg: ChartConfig,
  errors: ErrorDeltas | null,
  targets: (number | null)[] | null,
): ChartConfig {
  if (cfg.scale?.min == null && cfg.scale?.max == null) return cfg;
  const columns = cfg.kind === "combo" ? comboColumnsChart(cfg) : cfg;
  if (!SCALE_KINDS.includes(columns.kind)) return { ...cfg, scale: undefined };
  const ext = pinnedAxisRange(cfg, errors, targets);
  if (!ext) return cfg;
  const scale = usablePin(cfg.scale, ext);
  return scale === cfg.scale ? cfg : { ...cfg, scale };
}

/**
 * Widen the auto scale so error bars and target ticks stay inside the plot. `valueExtent` already folds the whiskers
 * and ticks in (Same Scale reads it), so this only rounds the result to nice ticks. It is arithmetic on the value
 * domain, so it applies to either orientation.
 */
function widenScaleForMarks(
  cfg: ChartConfig,
  errors: ErrorDeltas | null,
  targets: (number | null)[] | null,
): ChartConfig {
  if (!(errors || targets) || (cfg.scale?.max != null && cfg.scale?.min != null)) return cfg;
  const ext = drawnExtent(cfg, errors, targets);
  if (!ext) return cfg;
  const ticks = ticksFromSetEnds(cfg.scale, ext.min, ext.max, tickStepFloor(cfg.numberFormat));
  return {
    ...cfg,
    scale: {
      ...cfg.scale,
      min: cfg.scale?.min ?? ext.logMin ?? ticks[0],
      max: cfg.scale?.max ?? ticks[ticks.length - 1],
    },
  };
}

/**
 * The scale that also holds the value lines, or undefined where the drawn one does (or the author pinned it). Read off
 * the drawn chart, whose map of values to heights stops at the plot's edge: a line past it stands where a slightly
 * smaller one would.
 */
function scaleForValueLines(cfg: ChartConfig, decor: Decorations, a: LayoutAnchors): ChartConfig["scale"] | undefined {
  const toY = a.valueToY;
  const log = drawsLogAxis(cfg);
  const at = valueLinesOf(decor)
    .map((l) => (l.mode === "value" ? l.value : NaN))
    .filter((v) => Number.isFinite(v) && !(log && v <= 0));
  if (!toY || !at.length) return undefined;
  const upper = (v: number) => toY(v) < a.plot.y + a.plot.h / 2;
  // A step the axis would show: a share of what the data reach, since a share of a line at zero is no step.
  const reach = log ? 0 : maxOf(cfg.data.series.flatMap((s) => s.values.map((v) => Math.abs(v ?? 0))));
  const past = (v: number, inward: number) => toY(v) === toY(v + inward * Math.max(Math.abs(v), reach) * 1e-6);
  const [lo, hi] = [minOf(at), maxOf(at)];
  const over = cfg.scale?.max == null && upper(hi) && past(hi, -1);
  const under = cfg.scale?.min == null && !upper(lo) && past(lo, 1);
  if (!over && !under) return undefined;
  // An axis that follows its data (or is logarithmic) has no zero to count its round steps from: it ends at the line itself.
  const exact = log || cfg.kind === "candlestick" || cfg.kind === "boxplot" || cfg.kind === "violin";
  const ext = drawnExtent(cfg, null, null);
  const ticks = ticksFromSetEnds(
    cfg.scale,
    Math.min(0, lo, ext?.min ?? 0),
    Math.max(0, hi, ext?.max ?? 0),
    tickStepFloor(cfg.numberFormat),
  );
  // An end that moves changes the step the other is rounded to, so the other is held too where a line stands past the data there.
  const own = pinRange(cfg, null, null) ?? { min: 0, max: 0 };
  const [bottom, top] = exact ? [own.min, own.max] : [Math.min(0, own.min), Math.max(0, own.max)];
  const holds = {
    max: over || (cfg.scale?.max == null && hi > top),
    min: under || (cfg.scale?.min == null && lo < bottom),
  };
  return {
    ...cfg.scale,
    ...(holds.max ? { max: exact ? hi : ticks[ticks.length - 1] } : {}),
    ...(holds.min ? { min: exact ? lo : ticks[0] } : {}),
  };
}

/**
 * Error bars from Error / Error+ / Error− rows: a whisker with caps at the column total (or line point), on the shared
 * value scale. Added to `nodes` as they are built and counted against the node budget once a category, like any other
 * node of the scene.
 */
function errorBarNodes(
  nodes: SceneNode[],
  cfg: ChartConfig,
  style: ChartStyle,
  a: LayoutAnchors,
  errors: ErrorDeltas,
  valueToPos: (v: number) => number,
): void {
  const H = !!cfg.horizontal;
  cfg.data.categories.forEach((_, c) => {
    checkNodeBudget(nodes.length, nodes);
    const plus = errors.plus[c];
    const minus = errors.minus[c];
    // A blank category has no value to be uncertain about: its whisker would stand on the baseline.
    if ((plus == null && minus == null) || a.columnHasData?.[c] === false) return;
    const base = a.columnValue[c];
    if (!hasPlaceOnAxis(cfg, base)) return;
    // `categoryX` is the category's centre on the cross axis (x on a column chart, y on a bar). On a cluster the
    // whisker belongs to the bar whose value it stands at, not to the gap beside it.
    const mid = a.columnTopX?.[c] ?? a.categoryX[c];
    const capW = Math.min(a.categoryWidth[c] * 0.35, 10);
    const hi = valueToPos(base + (plus ?? 0));
    const lo = valueToPos(base - (minus ?? 0));
    /** A line along the VALUE axis, at `mid` on the cross axis. */
    const along = (v1: number, v2: number) =>
      H ? { x1: v1, y1: mid, x2: v2, y2: mid } : { x1: mid, y1: v1, x2: mid, y2: v2 };
    /** A cap ACROSS the value axis, at value `v`, no further than the chart reaches. */
    const from = Math.max(0, mid - capW / 2);
    const to = Math.min(H ? cfg.height : cfg.width, mid + capW / 2);
    const across = (v: number) => (H ? { x1: v, y1: from, x2: v, y2: to } : { x1: from, y1: v, x2: to, y2: v });
    nodes.push({ kind: "line", ...along(hi, lo), stroke: style.axis, strokeWidth: 1, name: `error-${c}` });
    if (plus != null)
      nodes.push({ kind: "line", ...across(hi), stroke: style.axis, strokeWidth: 1, name: `error-cap-hi-${c}` });
    if (minus != null)
      nodes.push({ kind: "line", ...across(lo), stroke: style.axis, strokeWidth: 1, name: `error-cap-lo-${c}` });
  });
}

/** How high a number that is moved may go: to the foot of the title, or of the series names in rows under it. */
const numbersTop = (cfg: ChartConfig, style: ChartStyle, a: LayoutAnchors): number =>
  cfg.horizontal ? titleInkBottom(cfg, style) : (a.legendFoot ?? titleInkBottom(cfg, style));

const TARGET_TICK_WIDTH = 2.25;

/**
 * Bullet-chart target ticks: a bold marker across each column at the target
 * value (combine with decorations.bands for the range zones). Added to `nodes` and counted against the node
 * budget once a category, like `errorBarNodes`.
 */
function targetTickNodes(
  nodes: SceneNode[],
  cfg: ChartConfig,
  style: ChartStyle,
  a: LayoutAnchors,
  targets: (number | null)[],
  valueToPos: (v: number) => number,
): void {
  const H = !!cfg.horizontal;
  const drawn = cfg.kind === "waterfall" ? barsByCategory(nodes) : null;
  // As the bars' numbers are written, and asked once: it reads them all.
  const barFormat = drawn && waterfallFormat(cfg);
  const names =
    drawn && !H ? nodes.flatMap((n) => (n.kind === "text" && /^category-/.test(n.name ?? "") ? [n.y] : [])) : [];
  const canvas = H
    ? { from: a.plot?.x ?? 0, to: cfg.width }
    : { from: numbersTop(cfg, style, a), to: Math.min(cfg.height, minOf(names)) };
  // The gaps' hatches go under the cut of a broken axis, as the bars they lie on do: over it, the axis reads as whole there.
  const cut = drawn ? nodes.findIndex((n) => n.name === "axis-break") : -1;
  const broken = drawn && !H ? cutOf(nodes) : undefined;
  const hatches: SceneNode[] = [];
  const inFront: { label: TextNode; plate: RectNode }[] = [];
  // The zero line, the connectors, the rule over a group of details and the lines at a value run across the rows or columns.
  const crossLines = nodes.flatMap((n) =>
    n.kind === "line" && (/^(?:baseline$|connector-)/.test(n.name ?? "") || isLevelLine(n)) ? [n] : [],
  );
  cfg.data.categories.forEach((_, c) => {
    checkNodeBudget(nodes.length + hatches.length, nodes);
    const t = targets[c];
    if (t == null || !hasPlaceOnAxis(cfg, t)) return;
    const mid = a.categoryX[c];
    // Never as long as its category, or the ticks of points and of touching bars run into one line.
    // A line's first and last point stand nearer the edge than the tick is long: shorten it, evenly, to stay on the canvas.
    const room = Math.min(mid, (H ? cfg.height : cfg.width) - mid) - TARGET_TICK_WIDTH / 2;
    const half = Math.max(0, Math.min(a.categoryWidth[c] * 0.62, categorySpan(a, c) * 0.45, 26, room));
    const v = valueToPos(t);
    // Across the bar at the target value: horizontal on a column chart, vertical on a bar.
    const tick = H
      ? { x1: v, y1: mid - half, x2: v, y2: mid + half }
      : { x1: mid - half, y1: v, x2: mid + half, y2: v };
    nodes.push({ kind: "line", ...tick, stroke: style.text, strokeWidth: TARGET_TICK_WIDTH, name: `target-${c}` });
    if (!drawn || !barFormat) return;
    const gap = targetGapNodes(cfg, style, a, c, t, valueToPos, barFormat);
    const inColumn = drawn.get(c) ?? { bars: [], numbers: [] };
    for (const label of clearTargetGap(gap, inColumn, H, style.text, canvas, crossLines, broken))
      inFront.push({
        label,
        plate: {
          ...tightBox(label),
          kind: "rect",
          fill: plateFill(style.background),
          name: label.name!.replace("label-", "label-plate-"),
        },
      });
    const [hatch, ...said] = gap;
    if (cut < 0 || !hatch) return pushAll(nodes, gap);
    hatches.push(hatch);
    pushAll(nodes, said);
  });
  if (hatches.length) {
    const over = nodes.splice(cut);
    pushAll(nodes, hatches);
    pushAll(nodes, over);
  }
  if (inFront.length) bringToFront(nodes, inFront);
}

/** The footnote line's parts: the "100% = N" note, the author's source, the spread disclosure. */
function footnoteParts(cfg: ChartConfig, decor: Decorations): string[] {
  const parts: string[] = [];
  const total = notedTotal(cfg, decor);
  if (total != null) parts.push(`100% = ${formatNumber(total, notedTotalFormat(cfg, decor, total))}`);
  if (cfg.footnote) parts.push(cfg.footnote);
  // Overlap relief is an approximation, so the chart discloses it, quoting the cap the layout enforces.
  const sc = spreadCap(cfg);
  if (sc) {
    parts.push(
      `${sc.axis.toUpperCase()} positions approximate: markers spread by up to ±${formatNumber(sc.limit, resolveFormat([sc.limit], cfg.numberFormat))} to reduce overlap`,
    );
  }
  return parts;
}

/**
 * The last gate on label size: text smaller than `MIN_LABEL_FS` is not drawn. Layouts that shrink a label to fit step
 * down in half points and can land just under the floor (5.3 to 4.8), so it is enforced once here, where every scene
 * passes. Only for a chart whose own font is above the floor: a font the author set at 1pt or 5pt is a request for tiny
 * text, and dropping every label would leave no chart.
 */
function aboveLabelFloor(nodes: SceneNode[], baseFontSize: number): SceneNode[] {
  if (baseFontSize < MIN_LABEL_FS + 1) return nodes;
  return nodes.some((n) => n.kind === "text" && !!n.text && n.fontSize < MIN_LABEL_FS - 1e-9)
    ? nodes.filter((n) => n.kind !== "text" || !n.text || n.fontSize >= MIN_LABEL_FS - 1e-9)
    : nodes;
}

/** Take `drop` out of the scene in place: `nodes` is the array later passes also hold. */
function removeNodes(nodes: SceneNode[], drop: ReadonlySet<SceneNode>): void {
  if (drop.size) for (let i = nodes.length - 1; i >= 0; i--) if (drop.has(nodes[i])) nodes.splice(i, 1);
}

/** What is drawn for a label and goes where it goes, by the label's name: the plates and the box under a text, a callout's tail, a slice's leader, a legend's colour. */
const COMPANIONS: [RegExp, string][] = [
  [/^callout-text-/, "callout-box-"],
  [/^callout-text-/, "callout-tail-"],
  [/^value-line-label-/, "value-line-plate-"],
  [/^band-label-/, "band-plate-"],
  [/^tick-/, "tick-plate-"],
  [/^label-/, "leader-"],
  [/^label-/, "label-plate-"],
  [/^legend-(?:label-)?/, "legend-chip-"],
  [/^legend-min$/, "legend-swatch"],
  [/^legend-nodata-label$/, "legend-nodata"],
];

/** Manual label nudges, config-driven. A tail or leader keeps the end at the mark: only the end nearest the text moves with it. */
function applyLabelOffsets(nodes: SceneNode[], offsets: NonNullable<ChartConfig["labelOffsets"]>): void {
  const byName = new Map<string, SceneNode[]>();
  for (const n of nodes) {
    if (!n.name || n.kind === "text") continue;
    const same = byName.get(n.name);
    if (same) same.push(n);
    else byName.set(n.name, [n]);
  }
  for (const n of nodes) {
    const off = n.name && offsets[n.name];
    if (off && n.kind === "text") {
      const away = (x: number, y: number) =>
        Math.hypot(Math.max(n.x - x, 0, x - n.x - n.w), Math.max(n.y - y, 0, y - n.y - n.h));
      const own = COMPANIONS.flatMap(([label, other]) =>
        label.test(n.name!) ? (byName.get(n.name!.replace(label, other)) ?? []) : [],
      );
      for (const m of own) {
        if (m.kind !== "line") {
          Object.assign(m, shifted(m, off.dx, off.dy));
        } else if (away(m.x1, m.y1) <= away(m.x2, m.y2)) {
          m.x1 += off.dx;
          m.y1 += off.dy;
        } else {
          m.x2 += off.dx;
          m.y2 += off.dy;
        }
      }
      n.x += off.dx;
      n.y += off.dy;
    }
  }
}

/**
 * A scene of more nodes than this keeps its labels where the layout put them: the passes that move labels apart look
 * at every pair of neighbours, and nothing in it can be read anyway (a slide takes 5,000 shapes). The panels of
 * small multiples count together.
 */
const MAX_TIDY_NODES = 15_000;

/**
 * The chart without its growth arrow, every label settled but the callouts: bands, the layout's marks and labels, the other
 * decorations, error bars, targets and the footnote. `arrowAt` is where the arrow's nodes belong among them.
 */
function drawBody(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  errors: ReturnType<typeof extractErrorRows>["errors"],
  targets: ReturnType<typeof extractErrorRows>["targets"],
) {
  // The layouts count their nodes against the node budget; the context says which of them the end of `buildChart`
  // may still remove (see `end-pass.ts`), so a scene that fits when it is returned is never stopped.
  const result = withEndPass(
    () => endPassContext(cfg, style, decor),
    () => (LAYOUT_BY_KIND.get(cfg.kind) ?? layoutColumns)(cfg, style, decor),
  );
  const decorless = DECORLESS_KINDS.has(cfg.kind);
  const skipDecor = cfg.horizontal || decorless;
  /** The map from a value to its position, whichever way the value axis runs. */
  const valueToPos = cfg.horizontal ? result.anchors.valueToX : result.anchors.valueToY;
  /** Where a value mark may be drawn: any kind that has them, either orientation. */
  // A bump chart's axis counts ranks: a whisker or a target given in values has no place on it.
  const markPos = decorless || drawsBump(cfg) ? undefined : valueToPos;
  // Background bands go before the layout's nodes so they render behind the data (scatter/bubble draw their own, in
  // value units). `bandNodes` reads the orientation itself, so only the kind gates them.
  const bands =
    !decorless && !BANDLESS_KINDS.has(cfg.kind) && decor.bands?.length
      ? bandNodes(cfg, style, decor, result.anchors)
      : [];
  const nodes = skipDecor
    ? [...bands, ...result.nodes]
    : [...bands, ...result.nodes, ...decorationNodes(cfg, style, decor, result.anchors, result.nodes)];

  // Counted against the node budget with the end passes in view, as the layouts' nodes are.
  withEndPass(
    () => endPassContext(cfg, style, decor),
    () => {
      if (errors && markPos) errorBarNodes(nodes, cfg, style, result.anchors, errors, markPos);
      if (targets && markPos) targetTickNodes(nodes, cfg, style, result.anchors, targets, markPos);
    },
  );

  // The callouts last: a bubble is opaque, and a whisker or a target tick drawn after it would run through its sentence.
  if (!skipDecor) pushAll(nodes, calloutNodes(cfg, style, decor, result.anchors));

  /** Is the grand total still against another number, with nowhere in its row to go? */
  let grandStuck = false;
  const top = numbersTop(cfg, style, result.anchors);
  const tidy = nodesHeldBefore() + nodes.length <= MAX_TIDY_NODES;
  if (tidy && (errors || targets) && markPos)
    clearWhiskers(nodes, pointLabelOwner(cfg.kind, decor.barStyle), !!cfg.horizontal, cfg, top);
  if (tidy && targets && (cfg.kind === "stacked" || cfg.kind === "clustered"))
    clearTargetTicks(
      nodes,
      !!cfg.horizontal,
      style.text,
      cfg.horizontal ? { from: 0, to: cfg.width } : { from: titleInkBottom(cfg, style), to: cfg.height },
    );
  if (tidy && errors && (cfg.kind === "stacked" || cfg.kind === "clustered"))
    clearNumbersOfWhiskers(nodes, !!cfg.horizontal);
  // A combo's totals off the line that runs through them.
  if (tidy && cfg.kind === "combo") clearComboLines(nodes, cfg.horizontal ? cfg.width : undefined);
  // Footnote line: source citation and/or the "100% = N" note, bottom-left.
  const footParts = footnoteParts(cfg, decor);
  if (footParts.length) {
    const foot = footnoteNode(cfg, style, footParts.join("   ·   "));
    if (foot) nodes.push(foot);
  }

  // Global de-collision for outside labels (vertical cartesian charts).
  if (tidy && !skipDecor) {
    grandStuck = liftGrandTotal(nodes, top);
    resolveLabelCollisions(nodes, cfg.height);
    // A total a value line or a difference level crosses stands just over the line instead.
    clearTotalsOfLevelLines(nodes);
    // The one fixed label the passes above cannot move: see `clearGrandTotal`.
    liftGrandTotal(nodes, top);
    grandStuck = clearGrandTotal(nodes) || grandStuck;
    // And the bubble that no label can dodge: see `clearCallouts`.
    clearCallouts(nodes, cfg.width, cfg.height, titleInkBottom(cfg, style));
  }
  // Sideways only the numbers a line runs through are moved: the other passes are written for upright rows.
  if (tidy && cfg.horizontal && !decorless) clearTotalsOfLevelLines(nodes);
  // After every pass that moves a number, none of which knows of the cut in a broken axis.
  if (tidy && cfg.axisBreak && !skipDecor) clearNumbersOfCut(nodes, top, cfg.height);
  // The difference caption takes a place the data, the text and its own arrow leave clear.
  if (tidy) settleDifferenceCaption(nodes, cfg.width, cfg.height);
  if (tidy && cfg.decorations?.sparkline) breakLevelsAtEndNumbers(nodes);
  // An arrow between two equal values has no length, and as a shape is a dot beside its caption.
  removeNodes(
    nodes,
    new Set(nodes.filter((n) => n.kind === "line" && n.name === "diff-line" && n.x1 === n.x2 && n.y1 === n.y2)),
  );
  // A sparkline too small for the arrow and its caption is drawn without them, like the other chrome that cannot be paid for.
  if (cfg.decorations?.sparkline && differenceHitsText(nodes))
    removeNodes(nodes, new Set(nodes.filter((n) => n.name?.startsWith("diff-"))));
  return { result, nodes, skipDecor, tidy, grandStuck, arrowAt: bands.length + result.nodes.length };
}

/** A second turn for the callouts in the way of a value line's number: each moves only to a spot clear in every way. */
function stepBubblesOffNumbers(nodes: SceneNode[], cfg: ChartConfig, style: ChartStyle): void {
  const only = bubblesInTheWay(nodes);
  if (only.size) clearCallouts(nodes, cfg.width, cfg.height, titleInkBottom(cfg, style), TAIL_KEEPS_OFF_SETTLED, only);
}

/** The categories a treemap drew a tile for. */
function drawnTiles(nodes: SceneNode[]): Set<number> {
  const tiles = new Set<number>();
  for (const n of nodes) {
    const m = n.kind === "rect" && n.w > 0 && n.h > 0 ? /^tile-(\d+)$/.exec(n.name ?? "") : null;
    if (m) tiles.add(Number(m[1]));
  }
  return tiles;
}

/** The line a grand total needs over the columns' own totals, in font sizes. */
const GRAND_TOTAL_LINE = 1.4;

/** Build a renderer-agnostic scene from a chart config. Pure and synchronous. */
export function buildChart(rawCfg: ChartConfig): Scene {
  return buildComboBothWays(() => buildScene(rawCfg));
}

function buildScene(rawCfg: ChartConfig): Scene {
  const cfg0 = normalizeConfig(rawCfg);
  const multiples = buildMultiples(cfg0);
  if (multiples) return { ...multiples, title: cfg0.title };
  const extracted = extractErrorRows(sortCategories(applyPareto(applyGanttLanes(cfg0))));
  const collapsed = withLivableScale(collapseOther(extracted.cfg), extracted.errors, extracted.targets);
  // Described from the config the chart is drawn from, not the one it arrived as: the transforms above reorder the
  // categories, turn a pareto into a combo with a cumulative line, and bucket the tail into "Other", and a reader who
  // cannot check the picture must get the right chart, series count and order.
  // A Gantt is described as it was written: its lanes move the owners into header rows, which are no tasks.
  const a11y = { title: collapsed.title, desc: describeChart(cfg0.kind === "gantt" ? cfg0 : collapsed) };
  const { errors, targets } = extracted;
  let cfg = widenScaleForMarks(collapsed, errors, targets);
  // `resolveStyle` reads every spelling of "no canvas" as one answer for the maths
  // in the layouts below; the SVG and the slide still take their canvas from
  // `cfg.style.background` itself.
  const style: ChartStyle = resolveStyle(cfg.style);
  // A waterfall's highest gap to a target has its label over it, and over that the total's number where its bar is too narrow for
  // it. A pinned scale (a panel's) leaves no air of its own for the second.
  let topRoom =
    cfg.kind === "waterfall" && targets && !cfg.horizontal
      ? style.fontSize * (collapsed.scale?.max != null ? 2.2 : 0.8)
      : 0;
  let decor: Decorations = { ...DEFAULT_DECOR, ...cfg.decorations, headroom: topRoom, legendAlso: undefined };
  // What a decoration that is not drawn gives back: not on a pinned scale, whose charts are compared by height (Same Scale, panels).
  const mayGiveRoom = collapsed.scale?.max == null;
  decor.plotKept = !mayGiveRoom;

  let drawn = drawBody(cfg, style, decor, errors, targets);
  // An arrow or a caption that is not drawn (a blank end, a sideways chart) needs no room either: the drawn chart says so, for every kind.
  const mayBeLeftOut = decor.difference && !DECORLESS_KINDS.has(cfg.kind);
  if (mayGiveRoom && mayBeLeftOut && !drawn.nodes.some((n) => n.name?.startsWith("diff-"))) {
    decor = { ...decor, difference: undefined };
    drawn = drawBody(cfg, style, decor, errors, targets);
  }
  const wider = drawn.skipDecor ? undefined : scaleForValueLines(cfg, decor, drawn.result.anchors);
  if (wider) {
    cfg = { ...cfg, scale: wider };
    drawn = drawBody(cfg, style, decor, errors, targets);
  }
  // A grand total with no room beside the columns' totals gets a line over them, and is left out where the scale is pinned.
  if (drawn.grandStuck && collapsed.scale?.max == null) {
    topRoom += style.fontSize * GRAND_TOTAL_LINE;
    decor = { ...decor, headroom: topRoom };
    drawn = drawBody(cfg, style, decor, errors, targets);
  }
  if (drawn.grandStuck) {
    decor = { ...decor, grandTotal: false };
    drawn = drawBody(cfg, style, decor, errors, targets);
  }
  // The growth arrow goes over what is drawn between its ends, which only the drawn chart can say the height of: where it lacks
  // room the chart is drawn once more with it (and once more without the arrow's row where there is no arrow).
  if (decor.cagr && !drawn.skipDecor) {
    const lacks = () => arrowShortfall(cfg, style, decor, drawn.result.anchors, drawn.nodes);
    let given = 0;
    // Asked again of the chart with that room: the axis title may stand elsewhere on it, and a wide one is under both ends.
    for (let pass = 0; pass < 3 && mayGiveRoom; pass++) {
      const more = lacks();
      if (more !== null && (given ? more <= 1 || given >= cfg.height / 5 : more === 0)) break;
      given = Math.min(given + (more ?? 0), cfg.height / 5);
      decor = more ? { ...decor, headroom: topRoom + given } : { ...decor, cagr: undefined };
      drawn = drawBody(cfg, style, decor, errors, targets);
      if (!more) break;
    }
    // A sparkline still too low for the arrow to pass over its line is drawn without it, as without a difference arrow.
    if (decor.sparkline && (lacks() ?? 0) > 1) {
      decor = { ...decor, headroom: topRoom, cagr: undefined };
      drawn = drawBody(cfg, style, decor, errors, targets);
    }
    const arrow = cagrArrowNodes(cfg, style, decor, drawn.result.anchors, drawn.nodes);
    arrow.forEach((n, i) => drawn.nodes.splice(drawn.arrowAt + i, 0, n));
    removeNodes(drawn.nodes, settleGrowthCaption(drawn.nodes, cfg.width, cfg.height));
    if (arrow.length && drawn.tidy && clearGrandTotal(drawn.nodes))
      removeNodes(drawn.nodes, new Set(drawn.nodes.filter((n) => n.name === "grand-total")));
    // The bubbles once more, off the arrow and its caption.
    if (arrow.length && drawn.tidy) clearCallouts(drawn.nodes, cfg.width, cfg.height, titleInkBottom(cfg, style));
  }
  const { result, nodes, tidy } = drawn;

  // A treemap's layout skips a tile a hairline group has no room for, which the config alone cannot say: the tiles it
  // DREW are named for their category, so the description counts those instead of running the layout twice. A tile
  // squeezed to nothing is drawn as an empty rect (the layout takes a point off each side), so it does not count.
  if (cfg.kind === "treemap") a11y.desc = describeChart(collapsed, drawnTiles(result.nodes));

  // A combo's totals and its line's point labels can both want one band on a short frame, where neither can move.
  // Whichever `tightLabelPriority` does not favour is dropped, but only where it is still colliding after every legal
  // move above, so a roomy chart keeps both. Applies sideways too: the pass only removes labels that are still
  // unreadable, and a horizontal combo needs it as much as an upright one.
  if (tidy) removeNodes(nodes, unplaceableComboLabels(nodes, decor.tightLabelPriority ?? "columns"));

  // A band's name is decoration over the data and nothing else moves for it: it takes a place the
  // data, the other text and the arrows leave clear, or goes in front of the data on a plate, or
  // shrinks, or is left out. After the movable labels have settled, so it yields to where they ended up.
  if (tidy) removeNodes(nodes, settleBandLabels(nodes, cfg.width, style.background));
  // A value line's number stands at the left end of its line and, where a column is under it there, takes a gap along the line or a plate.
  if (tidy) settleValueLineLabels(nodes, style.background);
  // A bubble still in the way of one of those numbers moves off it, now that the number stays where it is.
  if (tidy) stepBubblesOffNumbers(nodes, cfg, style);

  // A scatter or bubble point label is allowed into the strip where the tick numbers live (a point's label is data, a
  // tick number is chrome), so where both still collide after de-collision and the combo drop, the tick number goes.
  if (tidy) removeNodes(nodes, tickLabelsUnderPointLabels(nodes));
  // Last, when every number has its place: one under a callout's bubble goes over it, and one on the zero line moves
  // off it into free room.
  if (tidy) liftNumbersFromBubbles(nodes);
  if (tidy) stepNumbersOffLines(nodes, cfg.width, cfg.height);

  if (cfg.labelOffsets) applyLabelOffsets(nodes, cfg.labelOffsets);
  // Last of the labels to move: a callout's tail stops at the label over its anchor, wherever that ended up.
  if (tidy) removeNodes(nodes, trimCalloutTails(nodes));
  // Where every text ended up, in an ink that reads there.
  inkLineNumbers(nodes, style.background);
  if (tidy) inkOverZones(nodes, style);
  flattenPieces(nodes, style.background);
  // Last gate before the scene leaves the engine (`finiteNodes`): a NaN coordinate would make a file PowerPoint may refuse to open.
  return {
    width: cfg.width,
    height: cfg.height,
    nodes: drawSwatches(holdLines(clipTextToFrame(aboveLabelFloor(finiteNodes(nodes), style.fontSize), cfg.width))),
    ...a11y,
  };
}
/** The data's own range, ignoring the anatomy drawn on top of it. */
function dataExtent(cfg: ChartConfig): { min: number; max: number } | null {
  const { data, kind } = cfg;
  const cats = data.categories.map((_, c) => c);
  const vals = data.series.flatMap((s) => s.values.filter((v): v is number => v != null));
  if (!vals.length) return null;
  switch (kind) {
    case "stacked":
      return stackExtent(data.series, cats.length);
    case "clustered":
    case "line":
      return { min: minOf(vals, 0), max: maxOf(vals, 0) };
    case "boxplot":
      return boxplotExtent(cfg);
    case "area": {
      // Areas stack under the baseline too (layout/line.ts dips negatives below zero), so the extent mirrors
      // "stacked"; a hard 0 floor would clip every negative area on the shared-scale paths.
      const pos = cats.map((c) => data.series.reduce((a, s) => a + Math.max(0, s.values[c] ?? 0), 0));
      const neg = cats.map((c) => data.series.reduce((a, s) => a + Math.min(0, s.values[c] ?? 0), 0));
      return { min: minOf(neg, 0), max: maxOf(pos, 0) };
    }
    case "waterfall": {
      // One chain, shared with the layout, so a stacked bridge's extent is the whole chain's.
      return waterfallExtent(cfg);
    }
    case "combo":
      return comboExtent(cfg, dataExtent);
    default:
      return null;
  }
}

/**
 * `logMin`: the foot of a logarithmic axis, which has no zero to start from; absent on every other chart.
 * `low`: the lowest value of a chart whose own axis does not start at zero either (a box plot over zero); absent on every other.
 */
type ValueExtent = { min: number; max: number; logMin?: number; low?: number };

/**
 * Value-axis extent of a chart (for Same Scale): the range the auto scale would cover. Null for charts without a
 * value axis (100%, Mekko, butterfly, scatter, gantt), a combo whose lines have an axis of their own, or with one that `scale` does not set (a bump chart's ranks).
 *
 * It reports what the layout draws, not what the datasheet holds: Error and Target rows are chart anatomy, pulled out
 * first and folded back in as the whiskers and ticks they become. Same Scale writes this back as a hard `scale`, which
 * suppresses the auto-widen, so anything under-reported renders off the shape.
 */
export const valueExtent = (cfg: ChartConfig): ValueExtent | null => extentOf(cfg, sharedRange);

/** The range a pinned end of this chart is judged by, as `buildChart` does: of the chart it draws, so of the combo a Pareto becomes. */
export const pinExtent = (cfg: ChartConfig): ValueExtent | null => extentOf(cfg, pinnedAxisRange);

/** `pinRange` of the axis `scale` pins: lines with an axis of their own leave it to the columns. */
function pinnedAxisRange(...[cfg, errors, targets]: Parameters<typeof drawnExtent>): ValueExtent | null {
  const own = pinRange(cfg, errors, targets);
  return own ?? (cfg.kind === "combo" ? pinRange(comboColumnsChart(cfg), errors, targets) : null);
}

/** Whether the chart is drawn as if no axis end were set: its data cannot live in the ones that are. */
export function scaleUnused(cfg: ChartConfig): boolean {
  const scale = authoredScale(cfg.scale);
  if (scale?.min == null && scale?.max == null) return false;
  // The rows of a table of sparklines each judge the scale for themselves.
  const grid = panelGrid(normalizeConfig(cfg));
  if (grid?.cfg.decorations?.sparkline) {
    // A row without a number draws nothing, and has no say.
    const drawn = panelConfigs(grid).filter((p) => pinExtent(p));
    return drawn.length > 0 && drawn.every((p) => scaleUnused({ ...p, scale }));
  }
  const ext = pinExtent(cfg);
  if (!ext) return false;
  const used = usablePin(scale, ext);
  return used.min == null && used.max == null;
}

function extentOf(cfg: ChartConfig, range: typeof drawnExtent): ValueExtent | null {
  // The same normalisation `buildChart` runs before it lays anything out, in the same order: anything skipped is
  // measured on data the chart does not draw. That includes `collapseOther` (the synthesized "Other" series is the sum
  // of the tail, taller than any series `dataExtent` sees) and `normalizeConfig` (it guarantees `Series.name` is a
  // string, which the passes below call `.trim()` on unguarded).
  const clean = normalizeConfig(cfg);
  // A bump chart's axis is its ranks, whatever `scale` says.
  if (drawsBump(clean)) return null;
  // Small multiples come first, as in `buildChart`: each panel draws one series, so the axis reaches the tallest of them and
  // not the stack of them all. A radar's panels have no extent, and nor has the chart. A table of sparklines has none either: each
  // row scales to itself.
  const grid = panelGrid(clean);
  if (grid) {
    if (grid.cfg.decorations?.sparkline) return null;
    const exts = panelConfigs(grid).map((p) => panelExtent(p, range));
    return unionExtent(exts);
  }
  const extracted = extractErrorRows(sortCategories(applyPareto(applyGanttLanes(clean))));
  return range(collapseOther(extracted.cfg), extracted.errors, extracted.targets);
}

/** The chart with the band rows it draws: the one pair of a line's ribbon, and none on an area. */
function drawnBands(cfg: ChartConfig): ChartConfig {
  const { data, bandLow, bandHigh } = splitBandRows(cfg.data);
  if (cfg.kind === "area" || !bandLow || !bandHigh) return { ...cfg, data };
  const edges = [
    { name: "Band low", values: bandLow },
    { name: "Band high", values: bandHigh },
  ];
  return { ...cfg, data: { ...data, series: [...data.series, ...edges] } };
}

/**
 * valueExtent for a config whose carried rows are already extracted, the state buildChart is in when it needs the
 * scale: re-extracting would find nothing and widen by zero.
 */
function drawnExtent(
  cfg: ChartConfig,
  errors: { plus: (number | null)[]; minus: (number | null)[] } | null,
  targets: (number | null)[] | null,
): ValueExtent | null {
  const clean = cfg.kind === "area" || cfg.kind === "line" ? drawnBands(cfg) : cfg;
  const base = dataExtent(clean);
  // Nothing finite to report (every end overflowed or is not a number): no extent.
  if (!base || !(Number.isFinite(base.min) || Number.isFinite(base.max))) return null;
  return widenForAnatomy(base, clean, errors, targets);
}

/** The rows a sparkline or a slope chart lays its axis from: each series as it stands, never stacked, without band rows. */
const followedRows = (cfg: ChartConfig): (number | null)[][] | null =>
  drawsSparkline(cfg) || drawsSlope(cfg) ? splitBandRows(cfg.data).data.series.map((s) => s.values) : null;

/** The range of an axis that follows its data rather than starting at zero. */
function rowsExtent(rows: readonly (number | null)[][]): ValueExtent | null {
  const values = rows.flatMap((r) => r.filter((v): v is number => v != null));
  return values.length ? { min: minOf(values), low: minOf(values), max: maxOf(values) } : null;
}

/** `drawnExtent` for Same Scale, which must also say where the axis of a sparkline or a slope chart starts. */
function sharedRange(...[cfg, errors, targets]: Parameters<typeof drawnExtent>): ValueExtent | null {
  const rows = followedRows(cfg);
  if (!rows) return drawnExtent(cfg, errors, targets);
  const own = rowsExtent(rows);
  if (!own) return null;
  // The axis also grows to hold value lines, targets and whiskers, and none of these kinds takes in a zero.
  // Without the band rows: a whisker stands on the first series that is drawn.
  const drawn = { ...cfg, data: splitBandRows(cfg.data).data };
  const { min, max } = widenForAnatomy(own, drawn, errors, targets, []);
  return { min, low: min, max };
}

/**
 * The range a pinned end is judged by: the data the axis is laid out from, without the value lines, which it only grows to hold.
 * The kinds whose axis follows their data answer here and not in `drawnExtent`, as Same Scale leaves them out or gives them its own.
 */
function pinRange(...[cfg, errors, targets]: Parameters<typeof drawnExtent>): ValueExtent | null {
  const { kind, data } = cfg;
  if (kind === "radar") {
    if (cfg.radar?.stacked)
      return { min: 0, max: maxOf(data.categories.map((_, c) => columnPositiveTotal(data.series, c))) };
    const values = data.series.flatMap((s) => s.values.filter((v): v is number => v != null));
    return { min: minOf(values, 0), max: maxOf(values, 0) };
  }
  const rows =
    kind === "candlestick"
      ? candleRows(data)
      : kind === "violin"
        ? data.series.map((s) => s.values)
        : followedRows(cfg);
  if (rows) return rowsExtent(rows);
  const decorations = { ...cfg.decorations, valueLines: undefined, valueLine: undefined };
  return drawnExtent({ ...cfg, decorations }, errors, targets);
}

/**
 * Which of a category's numbers stands on its whisker, where the numbers stand by points and not on bars: a line's first
 * series', an area's topmost, and on a dot, lollipop or range chart the one nearest it. Null on bars.
 */
function pointLabelOwner(
  kind: ChartConfig["kind"],
  barStyle: Decorations["barStyle"],
): "first" | "last" | "nearest" | null {
  if (kind === "line") return "first";
  if (kind === "area") return "last";
  return kind === "clustered" && barStyle && barStyle !== "bar" ? "nearest" : null;
}

/**
 * The value each category's error whisker stands on, as `a.columnValue` will publish it; null for a kind whose anchor
 * is not computed here (the caller then reaches conservatively).
 */
function whiskerAnchors(cfg: ChartConfig): number[] | null {
  const { data, kind } = cfg;
  const at = (s: ChartData["series"][number], c: number) => s.values[c] ?? 0;
  const cats = data.categories.map((_, c) => c);
  // A sparkline stacks nothing: its whiskers stand on the first series, filled or not.
  switch (drawsSparkline(cfg) ? "line" : kind) {
    case "clustered":
      return cats.map((c) => clusteredTopValue(data.series.map((s) => at(s, c))));
    case "line":
      return cats.map((c) => (data.series[0] ? at(data.series[0], c) : 0));
    case "area":
      return cats.map((c) => data.series.reduce((a, s) => a + at(s, c), 0));
    case "stacked": {
      const ids = [...new Set(data.series.map((s) => s.stack ?? 0))];
      if (ids.length < 2) return cats.map((c) => data.series.reduce((a, s) => a + at(s, c), 0));
      // Clustered-stacked: the tallest stack's top, the lowest stack's foot when none rises.
      return cats.map((c) => {
        const ups = ids.map((id) =>
          data.series.reduce((a, s) => a + ((s.stack ?? 0) === id ? Math.max(0, at(s, c)) : 0), 0),
        );
        const downs = ids.map((id) =>
          data.series.reduce((a, s) => a + ((s.stack ?? 0) === id ? Math.min(0, at(s, c)) : 0), 0),
        );
        const top = maxOf(ups, 0);
        return top > 0 ? top : minOf(downs, 0);
      });
    }
    default:
      return null;
  }
}

/** The lowest and highest end of any whisker and the lowest above zero (Infinity for none: all a logarithmic axis can show), or null where there is none or the anchors are unknown. */
function whiskerReach(
  cfg: ChartConfig,
  errors: { plus: (number | null)[]; minus: (number | null)[] } | null,
): { min: number; max: number; above: number } | null {
  const anchors = errors ? whiskerAnchors(cfg) : null;
  if (!errors || !anchors) return null;
  let min = Infinity;
  let max = -Infinity;
  let above = Infinity;
  // The categories `errorBarNodes` draws none for: a line's whisker is its first series'.
  const rows = cfg.kind === "line" || drawsSparkline(cfg) ? cfg.data.series.slice(0, 1) : cfg.data.series;
  const blank = (c: number) => rows.every((s) => s.values[c] == null);
  anchors.forEach((v, c) => {
    const plus = errors.plus[c];
    const minus = errors.minus[c];
    if ((plus == null && minus == null) || blank(c)) return;
    const lo = v - Math.max(0, minus ?? 0);
    const hi = v + Math.max(0, plus ?? 0);
    if (Number.isFinite(lo)) min = Math.min(min, lo);
    if (lo > 0) above = Math.min(above, lo);
    if (Number.isFinite(hi)) max = Math.max(max, hi);
  });
  return { min, max, above };
}

/**
 * Grow an extent to cover the decorations drawn beyond the data: error whiskers, target ticks and threshold lines.
 * Deliberately conservative: over-reaching costs a little white space, under-reaching pushes ink off the shape.
 */
function widenForAnatomy(
  base: { min: number; max: number },
  cfg: ChartConfig,
  errors: { plus: (number | null)[]; minus: (number | null)[] } | null,
  targets: (number | null)[] | null,
  // The value every axis holds; none for a kind whose axis follows its data.
  always: number[] = [0],
): ValueExtent {
  // Only finite numbers widen an extent: a NaN or Infinity written through here would poison the scale of every chart Same Scale reads.
  const nums = (xs: (number | null | undefined)[] | null | undefined) =>
    (xs ?? []).filter((v): v is number => typeof v === "number" && Number.isFinite(v));
  const maxPlus = Math.max(0, maxOf(nums(errors?.plus)));
  const maxMinus = Math.max(0, maxOf(nums(errors?.minus)));
  const targetVals = nums(targets);
  // Only an explicit threshold can sit outside the data (a "mean" line never can).
  const decor = cfg.decorations;
  // A sideways chart draws no value line.
  const lineVals = nums(
    (cfg.horizontal ? [] : valueLinesOf(decor))
      .filter((l): l is { mode: "value"; value: number } => l.mode === "value")
      .map((l) => l.value),
  );
  // A data end that is not finite (values that overflow when summed) is dropped like any non-finite contribution; 0 is
  // always in the range. The whiskers' real reach: each stands on its own column's value, not at the extreme. Kinds
  // whose anchor is not known here keep the conservative reach of the extreme against the largest delta.
  const reach = whiskerReach(cfg, errors);
  const low = reach ? Math.min(base.min, reach.min) : base.min - maxMinus;
  const high = reach ? Math.max(base.max, reach.max) : base.max + maxPlus;
  const lowOk = Number.isFinite(low) ? low : 0;
  const highOk = Number.isFinite(high) ? high : 0;
  const extent: ValueExtent = {
    min: Math.min(lowOk, minOf(always), minOf(targetVals), minOf(lineVals)),
    max: Math.max(highOk, maxOf(always), maxOf(targetVals), maxOf(lineVals)),
  };
  if (cfg.kind === "boxplot") {
    const low = Math.min(lowOk, minOf(targetVals), minOf(lineVals));
    if (low > 0) extent.low = low;
  }
  if (drawsLogAxis(cfg)) {
    const values = cfg.data.series.flatMap((s) => nums(s.values));
    extent.logMin = decadeUnder(logFloor([...values, ...targetVals, ...lineVals, reach?.above ?? Infinity], 0));
  }
  return extent;
}

/**
 * What the engine takes each row of a chart of `kind` for, by what it is called, as "error" (error bars), "target" (target marks), "band" (the value
 * band of a line or area), or null where the row is an ordinary series. All null where taking them out would leave no series.
 */
export function carriedRowRoles(kind: ChartKind, names: string[]): ("error" | "target" | "band" | null)[] {
  const rows = names.map((name) => ({ name, values: [] as (number | null)[] }));
  const data = (series: typeof rows): ChartData => ({ categories: [], series });
  const cfgOf = (series: typeof rows) => ({ kind, data: data(series) }) as ChartConfig;
  const extracted = extractErrorRows(cfgOf(rows)).cfg.data.series;
  const drawn = (
    kind === "line" || kind === "area" ? splitBandRows(data(extracted)).data.series : extracted
  ) as typeof rows;
  return rows.map((row) => {
    if (drawn.includes(row)) return null;
    if (extracted.includes(row)) return "band";
    // Taken out by `extractErrorRows`, which takes only these two.
    return ERROR_ROW.test(row.name.trim()) ? "error" : "target";
  });
}

export { layoutColumns, layoutWaterfall, layoutMekko, layoutLine };
