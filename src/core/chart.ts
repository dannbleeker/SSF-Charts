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
import type { Scene } from "./scene";
import { maxOf, minOf, pushAll } from "./agg";
import { MAX_DECORATION_ITEMS } from "./node-estimate";
import { DEFAULT_DECOR, DEFAULT_STYLE, PALETTE, resolveStyle, seriesColor } from "./style";
import { isReadableColor, MAX_COLOUR_CHARS } from "./color";
import { layoutColumns, layoutCombo } from "./layout/column";
import { layoutWaterfall, waterfallExtent } from "./layout/waterfall";
import { clusteredTopValue } from "./layout/column-totals";
import { layoutMekko } from "./layout/mekko";
import { layoutLine } from "./layout/line";
import { BAND_HIGH, BAND_LOW, BAND_ROW, splitBandRows } from "./layout/line-draw";
import { layoutButterfly } from "./layout/butterfly";
import { layoutScatter, spreadCap } from "./layout/scatter";
import { layoutGantt } from "./layout/gantt";
import { layoutPie } from "./layout/pie";
import { boxplotExtent, layoutBoxplot } from "./layout/boxplot";
import { layoutRadar } from "./layout/radar";
import { layoutHeatmap } from "./layout/heatmap";
import {
  asList,
  countNamed,
  drawnCategoryIndices,
  drawnSeries,
  rowsAreObservations,
  spokenCategory,
} from "./describe-series";
import { layoutTilemap } from "./layout/tilemap";
import { layoutCascade } from "./layout/cascade";
import { layoutFunnel } from "./layout/funnel";
import { layoutWaffle } from "./layout/waffle";
import { layoutTreemap } from "./layout/treemap";
import { layoutSunburst } from "./layout/sunburst";
import { layoutViolin } from "./layout/violin";
import { layoutCandlestick } from "./layout/candlestick";
import {
  MIN_LABEL_FS,
  footnoteNode,
  hundredPercentTotal,
  titleHeight,
  titleInkBottom,
  titleNode,
  decadeUnder,
  logFloor,
} from "./layout/frame";
import { settleGrowthCaption } from "./growth-arrow";
import { clearNumbersOfWhiskers } from "./whisker-numbers";
import { barsByCategory, clearTargetGap, clearTargetTicks, targetGapNodes } from "./target-gap";
import { arrowShortfall, bandNodes, cagrArrowNodes, decorationNodes } from "./decor";
import { settleBandLabels } from "./band-labels";
import { inkOverZones } from "./zone-ink";
import { settleValueLineLabels } from "./value-line-labels";
import { settleDifferenceCaption } from "./diff-caption";
import {
  clearCallouts,
  clearComboLines,
  clearWhiskers,
  trimCalloutTails,
  clearGrandTotal,
  liftGrandTotal,
  clearTotalsOfLevelLines,
  resolveLabelCollisions,
  unplaceableComboLabels,
  tickLabelsUnderPointLabels,
} from "./collide";
import {
  formatNumber,
  niceTicks,
  parseDateToken,
  authoredDecimals,
  resolveFormat,
  yearsBetween,
  tickStepFloor,
  GANTT_DATE_ROW,
  MAX_LOCALE_CHARS,
} from "./format";
import type { SceneNode } from "./scene";
import { clipTextToFrame, finiteNodes } from "./scene";
import type { LayoutResult } from "./layout/column";
import { keepInCanvas } from "./multiples-fit";
import { endPassContext } from "./end-pass";
import { checkNodeBudget, nodesHeldBefore, withEndPass, withNodesHeld } from "./node-budget";

export const DEFAULT_SIZE = { width: 480, height: 300 };

/**
 * The kinds whose layout actually reads `horizontal` and rotates. Every other
 * kind draws the same chart either way — see `normalizeConfig`, which drops the
 * flag where it cannot apply so that nothing downstream acts on a rotation that
 * never happened.
 *
 * Kept as a list rather than derived, because there is no way to ask a layout
 * whether it consulted the flag. `test/layouts.test.ts` builds every kind both
 * ways and fails if what `normalizeConfig` keeps of the flag and the layouts disagree, in either direction.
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
 * A slide is 13.33 inches wide. Nothing on one is a hundred.
 *
 * pptxgenjs has a documented rule — "any number >= 100 sure isn't inches,
 * assume it is EMU already" — so the moment a dimension crosses 100 INCHES
 * (7200pt) it writes the value through unrounded: `<a:ext cx="101.388…"/>`.
 * `ST_PositiveCoordinate` is an xsd:long, so that part is schema-invalid and
 * what the user meets is PowerPoint's repair dialog. The renderer reported
 * success, and two of this repo's three gates disagreed about the file.
 *
 * 7200pt is already seven times the widest slide, so the ceiling costs
 * nothing real and turns an unopenable deck into a very large chart.
 *
 * 7199, NOT 7200, and the single point matters: pptxgenjs treats any number
 * `>= 100` as EMU already, and 7200pt is EXACTLY 100 inches — `7200 / 72 === 100`
 * with no float slack at all. So the old ceiling did not avoid the trap, it
 * landed precisely on it, and `Math.min` meant every oversize request was
 * clamped TO the one broken value. A chart at `width: 10000` shipped its title
 * box as `<a:ext cx="100"/>` — 100 EMU, a ten-thousandth of an inch — beside a
 * sibling frame at `cx="91440000"`, with the CLI reporting success and
 * `validate-ooxml` reporting schema-valid.
 */
const MAX_DIM = 7199;

/**
 * A chart dimension the rest of the engine can rely on.
 *
 * Exported because the PANE needs the same rule before `buildChart` ever sees
 * the config. `insert-plan.ts` builds a size for `placeChart` as
 * `cfg.width ?? DEFAULT_SIZE.width`, and `??` catches only null and undefined —
 * so `width: NaN` from a pasted config, a saved template or a shape tag written
 * in another deck went straight to the placer, which shrank it to fit and
 * returned **882** points. Wider than the 720pt slide, finite, and therefore
 * waved through by this very function on the way back in: the user gets a chart
 * running off the edge of the slide with nothing said.
 *
 * One rule, one place. The alternative is two clamps that agree until somebody
 * changes one.
 */
export function clampDim(v: number | undefined, fallback: number): number {
  if (typeof v !== "number" || !Number.isFinite(v) || v <= 0) return fallback;
  return Math.min(v, MAX_DIM);
}

/**
 * The point size a chart's text may be AUTHORED at.
 *
 * This is `clampDim`'s missing twin. The guard below it refused a fontSize that
 * was not a positive finite number and stopped there — no ceiling, no floor —
 * where the dimension rule has `MAX_DIM` and says why. So `fontSize: 1e6` and
 * `fontSize: 0.0001` sailed through, and the pptx renderer wrote them into
 * OOXML: `sz="120000000"` and `sz="0"`, against a `ST_TextFontSize` of
 * 100..400000 (1pt..4000pt in hundredths). Both are files PowerPoint offers to
 * repair, produced by a CLI that reported success.
 *
 * The authored bound has to sit inside the schema's, because the layout scales
 * it before the renderer writes it — by at most 1.2 (a title) and at least 0.85
 * (a small label), measured across every kind. 2..2000 becomes 1.7..2400 by the
 * time it is written, comfortably inside 1..4000, and it is two orders of
 * magnitude either side of the 10-12pt a real chart uses.
 *
 * Clamped rather than replaced with the default, unlike the unreadable case: a
 * caller asking for 5000pt has said something about intent, and the largest
 * size the format can carry honours it better than 12 does.
 */
const MIN_FONT = 2;
const MAX_FONT = 2000;
function clampFontSize(v: unknown): number {
  if (typeof v !== "number" || !Number.isFinite(v) || v <= 0) return DEFAULT_STYLE.fontSize;
  return Math.min(MAX_FONT, Math.max(MIN_FONT, v));
}

/**
 * The longest text any one chart field may hold, in UTF-16 code units. Far above
 * any label, title or note a person writes, so a normal chart never meets it; it
 * is there because every text is measured, clipped and drawn character by
 * character, and a megabyte title took 5 to 12 seconds to lay out. Text past the
 * cap is cut and ends in an ellipsis. Documented in MANUAL.md ("Limits").
 */
const MAX_TEXT_CHARS = 2000;

/** The longest suffix: it is printed on every number, so one of 700 line breaks made a small config a 110 MB picture. */
const MAX_SUFFIX_CHARS = 60;

/** `text` cut to `max` characters with an ellipsis, never through a surrogate pair; anything else is returned as it came. */
export function capText(text: string, max?: number): string;
export function capText(text: unknown, max?: number): unknown;
export function capText(text: unknown, max = MAX_TEXT_CHARS): unknown {
  if (typeof text !== "string" || text.length <= max) return text;
  let end = max - 1;
  const last = text.charCodeAt(end - 1);
  if (last >= 0xd800 && last <= 0xdbff) end--;
  return `${text.slice(0, end)}…`;
}

/**
 * Every free-text field of a config held to `MAX_TEXT_CHARS`. Category and series
 * names are capped where the data is read (`labelText`); these are the rest. The
 * SAME object comes back for each part that needs no change.
 */
function capTexts(cfg: ChartConfig): ChartConfig {
  const top = cleanFields(cfg, ["title", "footnote", "valueAxisTitle"], textField);
  const labels = cleanFields(top.labels, ["other", "cumulative"], textField);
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

const isNamed = (e: { label: string } | null) => typeof e?.label === "string";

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
  const also = Array.isArray(decor.legendAlso) ? entries(decor.legendAlso, ["label"]) : undefined;
  const legendAlso = also?.every(isNamed) ? also : also?.filter(isNamed);
  if (callouts !== decor.callouts) out = { ...decor, callouts };
  if (bands !== decor.bands) out = { ...(out ?? decor), bands };
  if (legendAlso !== decor.legendAlso) out = { ...(out ?? decor), legendAlso };
  const q = decor.quadrants;
  if (q && typeof q === "object" && Array.isArray(q.labels)) {
    const labels = q.labels.map((l) => (l !== null && typeof l === "object" ? "" : capText(l))) as typeof q.labels;
    if (labels.some((l, i) => l !== q.labels![i])) out = { ...(out ?? decor), quadrants: { ...q, labels } };
  }
  return out ?? decor;
}

/** Coerce a data block to trustworthy arrays: every series padded to the
 *  category count, non-finite cells nulled, per-category arrays aligned. */
// Hard ceilings on grid size. buildChart is fed arbitrary authored JSON (the
// skill) and configs round-tripped from shape tags, so a config claiming
// millions of categories × thousands of series would otherwise make normalizeData
// allocate ~10⁹ cells and OOM the headless renderer. These caps sit far above any
// real chart (a multi-year daily calendar heatmap is ~1–4k days, business charts
// rarely exceed a few dozen series), so truncating past them is a no-op for valid
// input and a bound on abusive input.
export const MAX_CATEGORIES = 4096;
export const MAX_SERIES = 256;
/**
 * Unambiguous: every digit run is matched by exactly one quantifier, so a failing
 * match is linear. (`\d+\.?\d*` could split one run of digits two ways at every
 * position, and a long cell ending in a letter cost seconds.)
 */
const PLAIN_NUMBER = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
/** No number anyone writes is longer (a double needs at most ~330 digits); a longer cell is not tested at all (it is a blank). Documented in the manual's Limits. */
const MAX_NUMBER_CHARS = 400;
const isPlainNumber = (t: string) => t.length <= MAX_NUMBER_CHARS && PLAIN_NUMBER.test(t);
/**
 * The most characters a DATA cell's text may have and still be read. A data cell is a number, a date, a percent or a
 * formula the datasheet evaluates, and none of those is a kilobyte long: the longest legal text of a number is
 * under 400 characters, and a formula is read to 1,000 (`MAX_FORMULA_LENGTH`, sheet-formula.ts). A cell may hold 32,767
 * characters of text, and every one of them walks through the European vote and the datasheet reader (about 0.27
 * microseconds a character: a thousand such cells, 6.6 to 14 seconds, in a window that allows 257 x 4,097 cells), so a
 * longer one is a gap, as any other text that is no number is. The Excel companion (`cellText`) and the pane's own
 * sheet reader (`sheetToData`, the paste vote) hold to the same figure. Labels are held to what the engine keeps
 * of one (`capText`), not to this.
 */
export const MAX_DATA_CELL_CHARS = 1024;

/**
 * A label as text, for whatever turned up where a label belongs.
 *
 * Numeric categories are not a hostile input, they are an ordinary one — years,
 * quarters, ids — and `categories: [2023, 2024]` used to throw
 * `raw.trim is not a function` and `c.split is not a function` out of the
 * layout. `String()` gives back the label the author meant; null and undefined
 * become blank, which is what a gap in a category strip should look like.
 */
const labelText = (v: unknown): string =>
  capText(v == null || typeof v === "object" ? "" : typeof v === "string" ? v : String(v));

/** `capText` for a free-text field: an object or a list is no text and is dropped, rather than drawn as "[object Object]". */
const textField = (v: unknown): unknown => (v !== null && typeof v === "object" ? undefined : capText(v));

const SCENARIOS: ReadonlySet<unknown> = new Set<Series["scenario"]>(["AC", "PY", "PL", "BU", "FC"]);

/** The hatches a series can have; the name is written into every mark of the series. */
const PATTERNS: ReadonlySet<unknown> = new Set<Series["pattern"]>(["diagonal", "crosshatch", "dots", "horizontal"]);

function normalizeData(raw: ChartData, locale?: string): ChartData {
  // A config with no data at all is REFUSED, deliberately and by name.
  //
  // It used to be refused by accident: `data?.` on two of four reads meant the
  // other two threw `Cannot read properties of null`, and two tests quietly
  // relied on that TypeError to prove a batch isolates a bad chart. Removing
  // the crash removed the refusal with it, and a chart with nothing in it began
  // rendering as a silent empty frame — which for the batch renderer is worse
  // than an error, because an agent gets back a blank chart instead of a
  // sentence telling it what it got wrong.
  //
  // So: the same outcome, on purpose and with something readable in it. An
  // EMPTY `{}` is still fine — "no series" and "no categories" are legitimate
  // states with their own tests — this is only about there being no data object
  // to speak of.
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) {
    throw new Error("chart config has no `data` object (needs at least `{ categories: [], series: [] }`)");
  }
  const data = fewFields(raw);
  const categories = (Array.isArray(data.categories) ? data.categories : []).slice(0, MAX_CATEGORIES).map(labelText);
  const n = categories.length;
  // A cell is a finite number, or a string that spells one in plain JS number
  // syntax ("10", " 2.5 ", "-4", "1e2") and is read as it: `hundredPercent` and
  // `xExtent` already did, so the same column of figures was a number there and a
  // blank here. Hex ("0x10"), "Infinity", thousands separators and the empty
  // string are no number, so a blank.
  const cell = (v: unknown): number | null => {
    const n = typeof v === "string" && v.length <= MAX_NUMBER_CHARS * 4 && isPlainNumber(v.trim()) ? Number(v) : v;
    return typeof n === "number" && Number.isFinite(n) ? n : null;
  };
  /**
   * DID A GANTT ROW ACTUALLY ARRIVE AS A CALENDAR?
   *
   * The conversion below turns an ISO string into days-since-epoch, and the
   * number that comes out cannot say where it came from. `layoutGantt` gates
   * EVERYTHING calendar on `data.dates` — week and month ticks, the tick label
   * format, the today marker — so without this the axis of a date Gantt was
   * drawn by `niceTicks` and labelled in raw epoch days: "20458", "20486".
   *
   * Only the datasheet (`sheetToData`, now in `sheet-model.ts`) set the flag, so only a PASTE produced a calendar. The
   * skill's own documented config — ISO strings in Start/End rows, which
   * SKILL.md states as a hard rule — came through here, had its dates parsed
   * correctly, and then rendered as a numeric axis. Bars land in the right
   * relative places, which is what made it look deliberate.
   *
   * `|| undefined` rather than `false`, matching `sheetToData`'s own idiom, so
   * a config that never carried dates is byte-identical to before.
   */
  let sawDate = false;
  const series = (Array.isArray(data.series) ? data.series : [])
    .slice(0, MAX_SERIES)
    // A null entry survived as `{ values: [...] }` with no name, and every
    // consumer that reached for `s.name.trim()` died on it. JSON arrays hold
    // nulls; a series that is not an object is not a series.
    .filter((s): s is NonNullable<typeof s> => !!s && typeof s === "object")
    .map((s) => {
      const rawValues = Array.isArray(s.values) ? s.values : [];
      // A Gantt Start/End row may arrive as ISO strings, because that is what
      // the skill tells an agent to write: SKILL.md says "ISO dates supported"
      // and, as a hard Rule, "dates as ISO strings only in Gantt rows". Only the
      // datasheet ever parsed them. Through any other door — the skill, a
      // hand-written JSON, a POWERCHART_CONFIG tag — every string fell to `null`
      // here, so `layoutGantt` saw tasks with no Start and no End, read each as
      // a section header, and drew a plan slide with the task names on grey
      // bands: no bars, no date labels, no timeline. Silently, exit 0, looking
      // deliberate. That is the skill's primary use case.
      const dateRow = GANTT_DATE_ROW.test(labelText(s.name).trim());
      const values = Array.from({ length: n }, (_, c) => {
        const raw = rawValues[c];
        if (!dateRow || typeof raw !== "string") return cell(raw);
        // The chart's own locale is the one thing that can settle `03-01-2026`:
        // day-first for a da-DK or de-DE chart, refused for one that says nothing.
        const day = (raw as string).length > MAX_DATA_CELL_CHARS ? null : parseDateToken(raw, locale);
        if (day != null) sawDate = true;
        return day;
      });
      // ALWAYS a string, including when there was no name at all.
      //
      // This used to read `s.name == null ? s : …`, on the reasoning that an
      // unnamed series is legitimate and coercing `undefined` to `""` would
      // give it a name it never had. The first half is true and the second was
      // wrong twice over. `Series.name` is `string`, not `string | undefined`,
      // and five places in this file act on it unguarded —
      // `ERROR_ROW.test(s.name.trim())` and its siblings — so a series
      // written as `{ values: [1, 2, 3] }`, which is the obvious way to write a
      // single-series chart, crashed SEVENTEEN of the twenty-five kinds on
      // `Cannot read properties of undefined (reading 'trim')`. Not a hostile
      // input; an ordinary one.
      //
      // And `""` does not give it a name: the only consumer that lists names
      // does `series.map((s) => s.name).filter(Boolean)`, which drops an empty
      // name exactly as it dropped an absent one.
      const named = { ...fewFields(s), name: labelText(s.name) };
      // A colour is a string a renderer can read, or it is no colour. A hand-edited
      // `""`, `5` or `{}` was passed straight through as a fill by every kind that
      // reads a series colour; dropped here, the kind draws its palette colour.
      if (named.color != null && !isReadableColor(named.color)) delete named.color;
      if (named.pattern != null && !PATTERNS.has(named.pattern)) delete named.pattern;
      if (named.scenario != null && !SCENARIOS.has(named.scenario)) delete named.scenario;
      if (Array.isArray(named.colors)) {
        const pick = (c: number) => (isReadableColor(named.colors![c]) ? named.colors![c] : null);
        return { ...named, values, colors: Array.from({ length: n }, (_, c) => pick(c)) };
      }
      // A list or nothing, as `style.palette` is (see `dropPaletteThatIsNoList`): a
      // string's characters are not per-category colours.
      if (named.colors != null) delete named.colors;
      return { ...named, values };
    });
  // `Array.isArray`, not truthiness. The guard used to be `arr ? … : arr`,
  // which hands a FALSY non-array straight back: `xExtent: NaN` survived
  // untouched and `data.xExtent?.some(...)` in the mekko layout then died on
  // `some is not a function` — the optional chain does not help, because NaN is
  // not nullish. Truthy non-arrays were already repaired by accident, since
  // `Array.from` reads them by index; this makes the two cases agree.
  //
  // And every CELL goes through the number rule, as the series' cells do through
  // `cell`: a cell that is no finite number is a blank one. The row was padded
  // and nothing more, so `xExtent: [50, 30, "n/a"]` reached the mekko as a NaN
  // extent — every column's share NaN, the segments 12,500pt tall and every label
  // placed off the canvas, and the headless deck written with fractional EMU that
  // the schema refuses (PowerPoint offers to repair the file) — and `Infinity`
  // (JSON `1e999`) made every share NaN the same way. A numeric string stays the
  // number it spells: `["50", "30", "20"]` worked by coercion and keeps working.
  const pad = (arr: (number | null)[] | undefined): (number | null)[] | undefined =>
    Array.isArray(arr)
      ? Array.from({ length: n }, (_, c) => {
          const v = authoredNumber(arr[c]);
          return v !== undefined && Number.isFinite(v) ? v : null;
        })
      : undefined;
  return {
    ...data,
    categories,
    series,
    hundredPercent: pad(data.hundredPercent),
    xExtent: pad(data.xExtent),
    // An author who wrote `dates` keeps what they wrote; otherwise it is set
    // only when a Gantt row really did parse as a calendar. See `sawDate`.
    dates: data.dates ?? (sawDate || undefined),
  };
}

/**
 * Decoration keys whose value is a list of OBJECTS the layout then iterates.
 *
 * Each one is read as `decor.<key>.forEach(...)` and each entry as a record
 * with named fields, with nothing in between. A value of the wrong shape
 * therefore does not mis-render, it CRASHES: `valueLines: "mean"` gives
 * `valueLines.forEach is not a function` on nine of the twenty-five kinds,
 * `callouts` on thirteen and `bands` on fifteen, and a null entry dies one
 * field later on `Cannot read properties of null`.
 *
 * All of them are ordinary things to write. `valueLines` mirrors a checkbox in
 * the pane labelled "mean", so `"valueLines": "mean"` is the obvious guess for
 * anyone hand-editing the JSON box — and a config also arrives from a saved
 * template, from a POWERCHART_CONFIG tag authored in another deck, and from the
 * skill's caller.
 *
 * `labelContent` is deliberately NOT here: it is a list of strings read with
 * `.includes`, which a bare string answers plausibly rather than fatally. It is
 * bounded and put in its one meaning by `cleanLabelContent`, called from
 * `cleanDecorations`, and a value that is not a list is otherwise left as written.
 */
const OBJECT_LIST_DECORATIONS = ["valueLines", "callouts", "bands"] as const;

const LABEL_PARTS = new Set<string>(["value", "percent", "series", "category"]);

/**
 * `decorations.labelContent` as one list of the DISTINCT known parts, first seen first.
 *
 * Every segment label formats the whole list (`segmentLabel`), so a list of fifty thousand
 * entries on a 20 x 5 chart cost thirteen seconds a build, and a part named twice only repeated
 * its text. A part is shown once, so the list is cut to the four there are. A bare string that is
 * one part (`"percent"`) is that part as a list of one: the layouts gate "percent alone" on an
 * array, and the bare string drew no label at all where `["percent"]` drew one. An empty list
 * ("no label") and any other value (read as written, as before) come back as they are, and so
 * does a list that is already as short as it can be: the SAME array, so a normal config renders
 * byte-identically.
 */
function cleanLabelContent(v: unknown): unknown {
  if (typeof v === "string") return LABEL_PARTS.has(v) ? [v] : v;
  if (!Array.isArray(v)) return v;
  const seen = new Set<string>();
  for (const p of v) if (typeof p === "string" && LABEL_PARTS.has(p)) seen.add(p);
  const kept = [...seen];
  return kept.length === v.length && kept.every((p, i) => p === v[i]) ? v : kept;
}

/**
 * Keep only the entries of those lists that the layout can actually read: an
 * array of non-null objects, or nothing at all.
 *
 * Dropping beats repairing here. There is no sensible reading of `"mean"` as a
 * value line — the entry it stands for is `{ mode: "mean" }`, and guessing that
 * would make a typo silently mean something — so a decoration that cannot be
 * understood is simply not drawn, which is what omitting it already does.
 */
function cleanDecorations(decor: Partial<Decorations>): Partial<Decorations> {
  let out: Record<string, unknown> | undefined;
  // `fillBetween` is a pair of series indices, and the line layout DESTRUCTURES
  // it — `const [ai, bi] = decor.fillBetween` — which throws on anything that
  // is not iterable rather than reading undefined. Same class as the lists
  // below, different shape, so it is checked as the pair it is.
  const fb: unknown = decor.fillBetween;
  if (fb !== undefined && !(Array.isArray(fb) && fb.length === 2 && fb.every((v) => Number.isFinite(v)))) {
    out = { ...decor } as Record<string, unknown>;
    delete out.fillBetween;
  }
  const content: unknown = decor.labelContent;
  const cleanContent = cleanLabelContent(content);
  if (cleanContent !== content) {
    out = { ...(out ?? decor), labelContent: cleanContent };
  }
  for (const key of OBJECT_LIST_DECORATIONS) {
    const v: unknown = decor[key];
    if (v === undefined) continue;
    const objects = Array.isArray(v) ? v.filter((e) => !!e && typeof e === "object" && !Array.isArray(e)) : [];
    const kept = objects
      .slice(0, MAX_DECORATION_ITEMS)
      .map((e) => cleanEntryNumbers(key, singleValues(e as object)))
      .filter((e) => e !== null);
    // A no-op unless something was actually wrong, so a valid config keeps its
    // own array object and renders byte-identically.
    if (Array.isArray(v) && kept.length === v.length && kept.every((e, i) => e === v[i])) continue;
    out ??= { ...decor } as Record<string, unknown>;
    if (kept.length) out[key] = kept;
    else delete out[key];
  }
  for (const key of ["cagr", "difference", "variance", "valueLine"] as const) {
    const v: unknown = (out ?? decor)[key];
    if (!v || typeof v !== "object" || Array.isArray(v)) continue;
    const single = singleValues(v);
    if (single === v) continue;
    out ??= { ...decor } as Record<string, unknown>;
    out[key] = single;
  }
  // An opacity is a number: text went into every polygon of a radar.
  if (decor.fillOpacity !== undefined && !Number.isFinite(decor.fillOpacity)) {
    out ??= { ...decor } as Record<string, unknown>;
    delete out.fillOpacity;
  }
  // The legacy single value line is held to the same rule as the list.
  const legacy: unknown = (out ?? decor).valueLine;
  const line = legacy && typeof legacy === "object" ? cleanEntryNumbers("valueLines", legacy) : legacy;
  if (line !== legacy) {
    out ??= { ...decor } as Record<string, unknown>;
    if (line) out.valueLine = line;
    else delete out.valueLine;
  }
  // A CAGR pair reads left to right however it was written (the reverse pair is
  // the same rate), and it is put that way round HERE, before any category sort,
  // so the sort can move its ends without turning the growth into a decline.
  const cg: unknown = (out ?? decor).cagr;
  if (cg && typeof cg === "object" && Number((cg as { from: unknown }).from) > Number((cg as { to: unknown }).to)) {
    const c = cg as { from: number; to: number };
    out ??= { ...decor } as Record<string, unknown>;
    out.cagr = { ...c, from: c.to, to: c.from };
  }
  return (out as Partial<Decorations> | undefined) ?? decor;
}

/** The numbers an entry of each list is placed by. */
const ENTRY_NUMBERS = { valueLines: ["value"], callouts: ["dx", "dy"], bands: ["from", "to"] } as const;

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
 * One decoration entry with the numbers JSON would change put right, or null when
 * the entry cannot be drawn without one.
 *
 * A shape tag stores the config as JSON, where Infinity and NaN become null, so a
 * chart drawn live from `dx: Infinity` and the same chart re-drawn from its tag
 * (`dx: null`) were two different charts. Both spellings are one answer here, and
 * it is the one the stored form always had: a callout nudge that is no number is
 * not applied; a value line with no value and a band with no end have nothing to
 * draw and are dropped. The SAME object comes back when nothing needs changing.
 */
function cleanEntryNumbers(key: (typeof OBJECT_LIST_DECORATIONS)[number], entry: unknown): object | null {
  const e = spelledNumbers(entry as Record<string, unknown>, ENTRY_NUMBERS[key]);
  if (key === "callouts") {
    if (!isLostNumber(e.dx) && !isLostNumber(e.dy)) return e;
    const fixed = { ...e };
    if (isLostNumber(e.dx)) delete fixed.dx;
    if (isLostNumber(e.dy)) delete fixed.dy;
    return fixed;
  }
  if (key === "valueLines") return e.mode === "value" && (e.value === undefined || isLostNumber(e.value)) ? null : e;
  if (isLostNumber(e.from) || isLostNumber(e.to)) return null;
  // A band is drawn in the default grey when its colour is none; text of any length there went into the shape as it was.
  return e.color == null || isReadableColor(e.color) ? e : { ...e, color: undefined };
}

/**
 * A number out of authored JSON, or undefined when what was written is not one.
 *
 * Only what would POISON arithmetic is refused, which is NaN: `Math.floor("abc")`
 * is NaN, and NaN is the one value every `Math.max`/`Math.min` clamp passes
 * straight through — the clamp that was meant to bound it hands it on, and the
 * code after it (`slice(0, NaN)`, `new Array(NaN)`, a displacement of NaN) does
 * something unrelated to the author's intent. A numeric string is read as the
 * number it spells, because that is what those clamps already did with it; an
 * Infinity is a number and the clamps already bound it.
 *
 * Not `typeof v === "number" && isFinite(v)`, the rule `scale` and `fontSize`
 * apply: those are replaced by a default, and this repair has to keep the
 * numeric string and the explicit "no limit" that already worked.
 */
function authoredNumber(v: unknown): number | undefined {
  const n = typeof v === "number" ? v : typeof v === "string" && v.trim() !== "" ? Number(v) : NaN;
  return Number.isNaN(n) ? undefined : n;
}

const NUMBER_FORMAT_FIELDS: readonly string[] = [
  "decimals",
  "suffix",
  "forceSign",
  "locale",
  "grouping",
  "autoFrom",
] satisfies (keyof NumberFormat)[];

/** A `numberFormat` without anything that is no field of it or a locale longer than any, or undefined for what is not an object. */
function knownNumberFormat(v: ChartConfig["numberFormat"]): ChartConfig["numberFormat"] {
  if (v == null) return v;
  if (typeof v !== "object" || Array.isArray(v)) return undefined;
  const rec = v as unknown as Record<string, unknown>;
  const usable = (k: string) =>
    !(rec[k] && typeof rec[k] === "object") && !(k === "locale" && String(rec[k]).length > MAX_LOCALE_CHARS);
  const known = NUMBER_FORMAT_FIELDS.filter((k) => rec[k] !== undefined && usable(k));
  return Object.fromEntries(known.map((k) => [k, rec[k]])) as unknown as NumberFormat;
}

const STYLE_COLOURS = ["text", "mutedText", "axis", "gridline", "negative", "neutral", "background"] as const;
const STYLE_FIELDS = [...STYLE_COLOURS, "fontFamily", "fontSize", "palette"] as const satisfies (keyof ChartStyle)[];

/**
 * A `style` with only the fields a style has, and only text where a colour belongs. The style is copied for every
 * part of a chart and its colours are written into every mark (one past `MAX_COLOUR_CHARS` too), so a million stray fields, or an object in place of
 * `text`, cost ten to twenty seconds on every Update. The SAME object comes back when nothing needs changing.
 */
function knownStyle(style: ChartConfig["style"]): ChartConfig["style"] {
  if (style == null) return style;
  if (typeof style !== "object" || Array.isArray(style)) return undefined;
  const rec = style as Record<string, unknown>;
  const colours: ReadonlySet<string> = new Set(STYLE_COLOURS);
  const usable = (k: string) =>
    !colours.has(k) || (typeof rec[k] === "string" && (rec[k] as string).length <= MAX_COLOUR_CHARS);
  const kept = STYLE_FIELDS.filter((k) => rec[k] !== undefined && usable(k));
  if (kept.length === Object.keys(rec).length) return style;
  return Object.fromEntries(kept.map((k) => [k, rec[k]])) as Partial<ChartStyle>;
}

/** More fields than any part of a chart's settings has (the most is about 40). */
const MAX_FIELDS = 200;

/** More label nudges than a person makes: they are one field a label, and a million of them cost seconds at every build. */
export const MAX_OFFSETS = 10_000;

/**
 * An object of settings with its first `max` fields; the SAME object when it has no more. Settings are copied at
 * every step of a build, so a million stray fields in a deck's chart cost up to fourteen seconds each time it was drawn.
 */
export function fewFields<T>(rec: T, max = MAX_FIELDS): T {
  if (!rec || typeof rec !== "object" || Array.isArray(rec)) return rec;
  const keys = Object.keys(rec);
  if (keys.length <= max) return rec;
  return Object.fromEntries(keys.slice(0, max).map((k) => [k, (rec as Record<string, unknown>)[k]])) as T;
}

/** Is a part of the settings the object it should be? Two million characters of text read as one, field by field, cost seconds a build. */
const isPart = <T>(part: T): part is T & object => !!part && typeof part === "object" && !Array.isArray(part);

/** The decorations that are an object or a list; every other one is a word, a number or a switch. */
const OBJECT_DECORATIONS: ReadonlySet<string> = new Set<keyof Decorations>([
  "legendAlso",
  "variance",
  "labelContent",
  "cagr",
  "difference",
  "valueLines",
  "valueLine",
  "callouts",
  "bands",
  "quadrants",
  "fillBetween",
]);

/** `rec` without the fields that hold an object or a list where a single value belongs: each reader would turn it to text again for every point drawn. */
function singleValues<T extends object>(all: T, mayBeObjects?: ReadonlySet<string>): T {
  const rec = fewFields(all);
  let out: T | undefined;
  for (const k of Object.keys(rec) as (keyof T & string)[]) {
    const v = rec[k];
    if (v !== null && typeof v === "object" && !mayBeObjects?.has(k)) delete (out ??= { ...rec })[k];
  }
  return out ?? rec;
}

/**
 * `numberFormat.decimals` out of authored JSON: a numeric string is the count it
 * spells, and everything else is left exactly as written.
 *
 * Not `authoredNumber`, whose answer for "auto" is to drop the field — `"auto"` is
 * the documented value, not a slip. Nor a rule for the rest: a count that is no
 * number at all has always printed whole numbers (`safeDecimals` answers 0 for
 * it), and a repair is not the place to change which. The numeric string is the
 * plausible slip (`"decimals": "2"`, as `gapWidth` and `overlap` already took) and
 * its reading is not in doubt.
 */
function authoredDecimalsCount(v: unknown): unknown {
  return typeof v === "string" && v.trim() !== "" && v !== "auto" && Number.isFinite(Number(v)) ? Number(v) : v;
}

/**
 * Repair the named numeric fields of a nested option object: a value that is no
 * number is DROPPED, so the consumer's own `??` default applies, and a numeric
 * string becomes the number. A no-op — the same object back — unless something
 * was actually wrong, so a valid config renders byte-identically.
 *
 * For options that are not objects at all (`otherBucket: true`, `scatter: "x"`)
 * there is nothing to repair; those are read as absent by the optional chains
 * downstream, as they always were.
 */
function cleanNumbers<T>(obj: T, keys: readonly string[]): T {
  return cleanFields(obj, keys, authoredNumber);
}

/**
 * `cleanNumbers` for any field `repair` can read: it answers the value the field
 * should hold, the SAME object when nothing needs changing, or undefined when
 * there is no reading of it — and then the field is dropped, so the consumer's
 * own default applies.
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
 * A list of category indices out of authored JSON: the array's finite numbers, a
 * bare number as a list of one, or undefined when what was written is neither.
 *
 * `waterfall.totalIndices`, `spacerIndices`, `pie.explode` and `pie.breakout` are
 * read as lists — `new Set(…)`, `.includes`, `.filter` — and a scalar there did
 * not mis-render, it THREW, with a message ("number 5 is not iterable") that names
 * no field. The scalar is the natural slip (`"totalIndices": 5`, the documented
 * `[5]` with its brackets dropped), and its reading is not in doubt, so it is
 * read as the list of one it means: the same rule `segmentLabel` applies to a bare
 * `"value"`. Dropping it would turn a loud failure into a bridge that silently has
 * no total bar. Anything else that is not an array (`true`, `{}`, a string — a
 * string is iterable, which was the silent version) has no reading and is dropped.
 * A list keeps its finite numbers, so what reaches the layout is a `number[]`.
 */
function authoredIndices(v: unknown): number[] | undefined {
  if (typeof v === "number") return Number.isFinite(v) ? [v] : undefined;
  if (!Array.isArray(v)) return undefined;
  const kept = v.filter((i): i is number => typeof i === "number" && Number.isFinite(i)).slice(0, MAX_DECORATION_ITEMS);
  return kept.length === v.length ? (v as number[]) : kept;
}

/**
 * `waterfall.detailGroups` as the layout can read it: groups that name a parent
 * (`of`, a finite number) and a list of members (`indices`, read as
 * `authoredIndices` does). A bare group is a list of one; a group that names no
 * parent or no members has no reading and is dropped, since a group the layout
 * cannot place is not a decomposition of anything.
 */
function authoredDetailGroups(v: unknown): unknown[] | undefined {
  const list = Array.isArray(v) ? v : v && typeof v === "object" ? [v] : undefined;
  if (!list) return undefined;
  const kept = list.slice(0, MAX_DECORATION_ITEMS).flatMap((g: unknown) => {
    if (!g || typeof g !== "object" || Array.isArray(g)) return [];
    const group = g as { of?: unknown; indices?: unknown };
    const indices = authoredIndices(group.indices);
    if (typeof group.of !== "number" || !Number.isFinite(group.of) || !indices) return [];
    return [indices === group.indices ? g : { ...group, indices }];
  });
  return list === v && kept.length === list.length && kept.every((g, i) => g === list[i]) ? list : kept;
}

/** `scatter.spread` is an axis, "x" or "y"; the layout calls `.toUpperCase()` on it. */
const authoredAxis = (v: unknown): "x" | "y" | undefined => (v === "x" || v === "y" ? v : undefined);

/**
 * `style.palette: null` is a palette that was not given. `null` is what a
 * serialiser writes for an absent field, and `resolveStyle` lays the style over
 * the defaults with a spread — which lets a `null` REPLACE the default palette
 * instead of leaving it, so twenty of the twenty-five kinds died on
 * `Cannot read properties of null (reading 'length')`. Dropped, the default
 * applies.
 *
 * AND SO IS ANY PALETTE THAT IS NOT A LIST. This said a wrong-type palette
 * already survived, `paletteColor` answering grey for it, and a dozen layouts
 * read `palette[i % palette.length]` without it. A string has a length and
 * indexes: `"palette": "Blues"` (the pane's own preset name) painted the series
 * "B", "l", "u", and `"#1c5cab"` (one brand colour) painted them "#", "1", "c".
 */
export function dropPaletteThatIsNoList(style: Partial<ChartStyle> | undefined): Partial<ChartStyle> | undefined {
  if (!style || typeof style !== "object" || !("palette" in style)) return style;
  const pal = style.palette;
  // An entry that is no colour (`""`, `"notacolor"`, a number) takes the default
  // palette's colour for its slot, so the good entries stay where they were. A
  // list with nothing usable in it - `[]` included - is a palette that was not
  // given: every layout that indexed `palette[i % palette.length]` directly
  // answered `undefined` for it (funnel, cascade, waffle, pie, treemap, sunburst,
  // waterfall, the pie gauge), and `undefined` is what the renderers disagree
  // about painting.
  if (Array.isArray(pal) && pal.some((c) => isReadableColor(c))) {
    return pal.every((c) => isReadableColor(c))
      ? style
      : { ...style, palette: pal.map((c, i) => (isReadableColor(c) ? c : PALETTE[i % PALETTE.length])) };
  }
  const rest = { ...style };
  delete rest.palette;
  return rest;
}

/** Points; nobody nudges a label past the largest chart. */
const MAX_NUDGE = 10_000;
const isNudge = (d: unknown) => typeof d === "number" && Math.abs(d) <= MAX_NUDGE;

/** The label nudges `cleanOffsets` has returned, which it does not go over again. */
const cleanedOffsets = new WeakSet<object>();

/**
 * Drop label nudges that are no number or longer than `MAX_NUDGE` (they corrupt a node's coords): the label stays where it was laid.
 *
 * What it returns is remembered, and handed back as it is when it comes in again: small multiples spread the
 * config into every panel and each panel is normalised, so the same entries were gone over once a panel (64
 * panels of 200,000 entries took 72 s, 256 of 300,000 did not finish). The result is not changed after it is
 * returned: it belongs to a config this module built.
 */
function cleanOffsets(offs: Record<string, { dx: number; dy: number }>): Record<string, { dx: number; dy: number }> {
  if (cleanedOffsets.has(offs)) return offs;
  const out: Record<string, { dx: number; dy: number }> = {};
  for (const [k, o] of Object.entries(fewFields(offs, MAX_OFFSETS))) {
    if (o && isNudge(o.dx) && isNudge(o.dy)) out[k] = o;
  }
  cleanedOffsets.add(out);
  return out;
}

/**
 * Did Same scale pin this table of sparklines (`autoMax` marks it), before it left them alone? Nobody chose that scale. With one
 * series there is no table, and the chart takes part in Same scale as any other. Asked of a config nothing has checked yet.
 */
export function pinnedOnTable({ kind, multiples, decorations, scale, data }: ChartConfig): boolean {
  if (!(multiples && decorations?.sparkline && scale?.max) || !MULTIPLES_KINDS.includes(kind)) return false;
  if ((scale as { autoMax?: number }).autoMax !== scale.max) return false;
  const rows: unknown[] = Array.isArray(data?.series) ? data.series : [];
  const names = rows
    .slice(0, MAX_SERIES)
    .filter((s): s is Series => !!s && typeof s === "object")
    .map((s) => labelText(s.name));
  return carriedRowRoles(kind, names).filter((role) => role === null).length > 1;
}

/**
 * Coerce a possibly-malformed ChartConfig into one the layout engine can trust.
 *
 * buildChart is now fed by the Claude skill (arbitrary authored JSON) and by
 * configs round-tripped out of slide shape tags, so it can no longer assume its
 * input is well-formed. This REPAIRS rather than throws — a chart with a clamped
 * size beats a stack trace in a headless render — and every branch is a no-op
 * unless the field is actually out of range, so valid configs render identically.
 */
export function normalizeConfig(given: ChartConfig): ChartConfig {
  const cfg = fewFields(given);
  const width = clampDim(cfg.width, DEFAULT_SIZE.width);
  const height = clampDim(cfg.height, DEFAULT_SIZE.height);

  // `horizontal` is a request to rotate, and only these kinds have a layout
  // that can honour it. On every other kind the layout ignores the flag — but
  // the decoration stage did not: `skipDecor` and the value-axis map keyed off
  // the raw flag, so setting it on a treemap, sunburst, violin or candlestick
  // drew a byte-identical chart with its CAGR arrow, difference arrow, value
  // lines, callouts and Error/Target marks silently removed. The pane's
  // "Horizontal (bar)" toggle is offered for every kind and its state survives
  // a kind change, so that is one click away.
  //
  // Dropped here rather than at each reader, so the layouts, the decoration
  // gate and the accessible description all see the same world. `test/
  // layouts.test.ts` pins the set against what the layouts actually do.
  const horizontal = cfg.horizontal && ROTATABLE_KINDS.has(cfg.kind) ? cfg.horizontal : undefined;

  // Order a reversed manual scale and drop non-finite ends — a NaN or inverted
  // bound reaches niceTicks and blanks the whole value axis.
  let scale = pinnedOnTable(cfg) ? undefined : cfg.scale;
  if (scale) {
    let min = typeof scale.min === "number" && Number.isFinite(scale.min) ? scale.min : undefined;
    let max = typeof scale.max === "number" && Number.isFinite(scale.max) ? scale.max : undefined;
    if (min != null && max != null && min > max) [min, max] = [max, min];
    scale = { ...(min != null ? { min } : {}), ...(max != null ? { max } : {}) };
  }

  // `style.fontSize` is arithmetic, not decoration: every label box, every
  // decoration lift and half the axis geometry is derived from it. A string
  // there — and a config arrives from JSON import, from a template, from a
  // POWERCHART_CONFIG tag authored in another deck — turns those into NaN and
  // poisons the LAYOUT, not just the label. The renderers can each defend
  // their own attributes (SVG does); none of them can put the chart back
  // where it belonged. Repaired here, once, on the way in, exactly as the
  // dimensions and the manual scale already are.
  const own = knownStyle(cfg.style);
  const style = dropPaletteThatIsNoList(
    own && clampFontSize(own.fontSize) !== own.fontSize ? { ...own, fontSize: clampFontSize(own.fontSize) } : own,
  );

  // The authored counts and limits are arithmetic too, and every one of them
  // reaches a clamp that passes NaN straight through — see `authoredNumber`.
  // Measured, with a non-numeric string (an agent writing "auto", "quadratic" or
  // "50%" for a documented number is the plausible mistake):
  //   - `otherBucket.max`      every series folded into one "Other" bar;
  //   - `scatter.spreadLimit`  a NaN cap, so EVERY marker's position was NaN and
  //                            a scatter drew no points, under a footnote that
  //                            promised "spread by up to ±" and named no number;
  //   - `scatter.trendDegree`  `new Array(NaN)` threw "Invalid array length" out
  //                            of buildChart, and the chart was lost;
  //   - `gapWidth`, `overlap`  NaN column thickness: a column chart with NO
  //                            columns, 0 of 8 segments drawn;
  //   - `butterfly.split`      `slice(0, NaN)`: no left flank, every series piled
  //                            onto the right;
  //   - `boxplot.iqrMultiplier` NaN fences: every outlier silently dropped (2 of
  //                            2 on a raw-sample box), which is data the chart
  //                            then fails to show;
  //   - `multiples.columns`    `Math.floor("auto")` is NaN, so the panel width was
  //                            NaN and `buildMultiples` declined: the small-multiples
  //                            grid silently became one combined chart.
  // Dropped here, once, so each falls back to the default it already had.
  const authored = cleanNumbers(cfg, ["gapWidth", "overlap"]);
  const otherBucket = cleanNumbers(cfg.otherBucket, ["max"]);
  const scatter = cleanFields(cleanNumbers(cfg.scatter, ["spreadLimit", "trendDegree"]), ["spread"], authoredAxis);
  const butterfly = cleanNumbers(cfg.butterfly, ["split"]);
  const boxplot = cleanNumbers(cfg.boxplot, ["iqrMultiplier"]);
  const multiples = cleanNumbers(cfg.multiples, ["columns"]);
  // The documented LISTS are arithmetic of a different kind: the layouts iterate
  // them, so a scalar did not misplace anything, it threw out of `buildChart`.
  // See `authoredIndices`, which says how a bare index is read.
  const waterfall = cleanFields(
    cleanFields(cfg.waterfall, ["totalIndices", "spacerIndices"], authoredIndices),
    ["detailGroups"],
    authoredDetailGroups,
  );
  const pie = cleanFields(cfg.pie, ["explode", "breakout"], authoredIndices);
  // The break's ends are numbers too, and the layout's `to > from` compares two
  // strings as text: { from: "50", to: "100" } drew no break, because "100"
  // sorts before "50". Read both as numbers; a break without two is no break.
  const breakFrom = authoredNumber(cfg.axisBreak?.from);
  const breakTo = authoredNumber(cfg.axisBreak?.to);
  const axisBreak =
    cfg.axisBreak == null
      ? cfg.axisBreak
      : breakFrom !== undefined && breakTo !== undefined
        ? { from: breakFrom, to: breakTo }
        : undefined;
  // `numberFormat.decimals` is the one documented number that stayed out of that
  // sweep (`number | "auto"`): the string "2" printed no decimals at all while the
  // pane, which writes `Number()`, previewed two. See `authoredDecimalsCount`.
  // Only the fields it has: the format is copied for every number drawn, and a list of 100,000 items in its place took 14 s.
  const numberFormat = cleanFields(knownNumberFormat(cfg.numberFormat), ["decimals"], authoredDecimalsCount);
  const locale = typeof numberFormat?.locale === "string" ? numberFormat.locale : undefined;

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
    data: normalizeData(cfg.data, locale),
    decorations: isPart(cfg.decorations)
      ? cleanDecorations(singleValues(cfg.decorations, OBJECT_DECORATIONS))
      : undefined,
    labelOffsets: isPart(cfg.labelOffsets) ? cleanOffsets(cfg.labelOffsets) : undefined,
  });
}

const SORTABLE: ChartKind[] = ["stacked", "clustered", "stacked100", "mekko", "pie", "doughnut", "butterfly"];

/** Old category index → new one, after `order` has been applied. */
function positionMap(order: number[]): (i: number) => number {
  const pos = new Map(order.map((oldIdx, newIdx) => [oldIdx, newIdx]));
  return (i: number) => pos.get(i) ?? i;
}

/**
 * Move every per-category decoration through a category permutation.
 *
 * `order[newPosition] = oldIndex`. Sorting and Pareto already carry `colors`
 * along for the stated reason that a highlight belongs to a data point, not to
 * a screen position — but the decorations were copied through untouched, so a
 * callout, a CAGR arrow or a difference arrow stayed on the slot the category
 * used to occupy. That is worse than misplaced ink: `decorationNodes` reads
 * `columnValue[from]`/`[to]` at those indices, so the arrows also PRINTED a
 * growth rate for a pair of categories the author never named.
 *
 * An x-band spans a range, and an arbitrary permutation does not keep a range
 * contiguous; its endpoints are moved and re-ordered, which is the best a
 * span can do.
 */
function remapDecorations<T extends Partial<Decorations> | undefined>(
  decor: T,
  order: number[],
  categories: readonly string[],
  byDate: boolean,
): T {
  if (!decor) return decor;
  const at = positionMap(order);
  // The CAGR period is read from the categories as the author ordered them: once
  // the sort has moved them the years no longer rise, and the step-count fallback
  // would count the distance between the SORTED slots instead.
  const withPeriods = (c: NonNullable<Decorations["cagr"]>): NonNullable<Decorations["cagr"]> => {
    if (c.periods != null) return c; // an earlier transform (pareto) already fixed it
    const [lo, hi] = [Math.min(c.from, c.to), Math.max(c.from, c.to)];
    if (!Number.isInteger(lo) || !Number.isInteger(hi) || lo < 0 || hi >= categories.length) return c;
    return { ...c, periods: yearsBetween(categories, lo, hi, byDate) ?? hi - lo };
  };
  // A band is a span, so its ends are put back in order. An arrow is a reading,
  // not a span: `from -> to` is the direction the number went, and re-sorting the
  // moved ends turned "2022 -> 2025" into "2025 -> 2022" whenever the sort
  // reversed the two (a descending sort printed +60% as -38%). Arrows keep the
  // orientation they were authored with; only where they stand is ordered, and
  // the layout does that itself.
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
 * A series index that no longer names a series. Out of range on purpose: every
 * reader of a series index (`decor.ts`, the variance tier) already treats an
 * index off the end as "no such series" — the arrows and callouts keep their
 * category-wide anchor and the variance tier has nothing to compare — which is
 * the honest answer for a series that was folded into Other, taken out as a
 * carried row, or dropped by a pareto. Negative rather than `length`, so a later
 * transform that GROWS the list cannot make it name something again.
 */
const NO_SERIES = -1;

/**
 * Carry the SERIES indices a decoration holds through a transform that removed
 * or reordered series, the way `remapDecorations` carries the category ones.
 *
 * `cagr.series`, `difference.series`, `callouts[].series` and `variance.actual`
 * / `.reference` are indices into `data.series` AS AUTHORED (types.ts), and
 * three transforms rewrite that list before any layout reads them:
 * `extractErrorRows` takes Error and Target rows out wherever they sit,
 * `collapseOther` keeps the largest few and appends "Other", `applyPareto` keeps
 * only `[bar, Cumulative %]`. Nothing remapped the indices, so with a Target row
 * typed ABOVE the series a decoration named, the pane's own series spinner
 * printed "+150%" for a level that grew 75%: the index now named the NEXT series
 * down. Out of range it fell back to the totals without a word, and the variance
 * tier lost both its series and vanished.
 *
 * `kept[newIndex]` is the OLD index of the series now at `newIndex`, or null for
 * one the transform made up (the Other bucket, the cumulative line) — which
 * nothing authored can have named. A series that did not survive maps to
 * `NO_SERIES`.
 */
function remapSeriesDecorations<T extends Partial<Decorations> | undefined>(decor: T, kept: (number | null)[]): T {
  if (!decor) return decor;
  const at = (old: number) => {
    const i = kept.indexOf(old);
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
  if (!cfg.categorySort || !SORTABLE.includes(cfg.kind)) return cfg;
  const { data } = cfg;
  // Sort runs before error/target rows are extracted; those carried rows are
  // not real stack contributors, so exclude them from the ranking totals.
  //
  // A pie or doughnut is the exception to "every row": `layoutPie` draws the
  // slices from `series[0]` ALONE and reads any other row as a radius, so ranking
  // by the sum of all of them ordered the slices by a quantity nobody could see.
  // A second year left over from a column chart, or the documented `Radius` row
  // for a variable-radius pie, decided the order — always, for the latter — and
  // "descending" came out A 11% | B 56% | C 33%. Rank by what is drawn: of a butterfly without `split`, the first two.
  const roles = carriedRowRoles(
    cfg.kind,
    data.series.map((s) => s.name),
  );
  const ranked =
    cfg.kind === "pie" || cfg.kind === "doughnut"
      ? data.series.slice(0, 1)
      : cfg.kind === "butterfly" && cfg.butterfly?.split == null
        ? data.series.slice(0, 2)
        : data.series.filter((_, i) => roles[i] == null);
  // A Marimekko's columns are as wide as their positive cells, so those rank them. A butterfly's negative is a bar of its size.
  const size = cfg.kind === "mekko" ? (v: number) => Math.max(0, v) : cfg.kind === "butterfly" ? Math.abs : Number;
  const totals = data.categories.map((_, c) => ranked.reduce((a, s) => a + size(s.values[c] ?? 0), 0));
  const sign = cfg.categorySort === "ascending" ? 1 : -1;
  const order = data.categories.map((_, c) => c).sort((a, b) => sign * (totals[a] - totals[b]));
  const pick = <T>(arr: T[] | undefined) => (arr ? order.map((c) => arr[c]) : undefined);
  return {
    ...cfg,
    data: {
      ...data,
      categories: order.map((c) => data.categories[c]),
      // colors is per-category too: leaving it in pre-sort order pins a
      // highlight to a screen position instead of to its data point.
      series: data.series.map((s) => ({
        ...s,
        values: order.map((c) => s.values[c]),
        ...(s.colors ? { colors: pick(s.colors) } : {}),
      })),
      hundredPercent: pick(data.hundredPercent),
      xExtent: pick(data.xExtent),
    },
    decorations: remapDecorations(cfg.decorations, order, data.categories, cfg.kind === "line"),
    // `pie.explode` and `pie.breakout` are category indices too — they just
    // live on the top-level config rather than under `decorations`, so
    // `remapDecorations` never saw them. Unpermuted, `explode: [0]` offset
    // whichever category the SORT put in slot 0 and `breakout: [0, 2]`
    // collapsed whichever two landed there: a different set of data points
    // than the author named. That is the exact failure `remapDecorations`'
    // docstring exists for — a highlight belongs to a data point, not to a
    // screen position — and pie/doughnut are in `SORTABLE`.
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
 * result has at most `max` series. No-op when already within budget.
 */
function collapseOther(cfg: ChartConfig): ChartConfig {
  const ob = cfg.otherBucket;
  if (!ob || !OTHER_KINDS.includes(cfg.kind)) return cfg;
  const max = Math.max(2, Math.floor(ob.max ?? 5));
  const series = cfg.data.series;
  if (series.length <= max) return cfg;
  const totals = series.map((s) => s.values.reduce((a: number, v) => a + Math.abs(v ?? 0), 0));
  const rank = series.map((_, i) => i).sort((a, b) => totals[b] - totals[a]);
  const keep = new Set(rank.slice(0, max - 1));
  const kept = series.filter((_, i) => keep.has(i)); // original order preserved
  // A SUM OF NOTHING IS BLANK, NOT ZERO. The reduce this replaces was seeded with
  // 0 and coalesced every cell with `?? 0`, so a category that is empty in every
  // folded series came out as a MEASURED 0 — and `columnHasData` counts any
  // finite number as data, so a column nobody had filled in (a quarter not
  // reported yet, pasted as an empty column) printed a total of "0" and dragged a
  // mean line down with it ("Ø 76" for "Ø 101": the three real totals averaged
  // with a fourth that was never measured). Only the synthesized series can make
  // this mistake — an authored blank is already null — so it is made here once.
  const otherVals = cfg.data.categories.map((_, c) => {
    const cells = series.flatMap((s, i) => (keep.has(i) ? [] : [s.values[c]])).filter((v): v is number => v != null);
    return cells.length ? cells.reduce((a, v) => a + v, 0) : null;
  });
  return {
    ...cfg,
    data: { ...cfg.data, series: [...kept, { name: cfg.labels?.other ?? "Other", values: otherVals }] },
    // The folded series have no index of their own any more, and the survivors
    // moved up past them — see `remapSeriesDecorations`. Null is the bucket.
    decorations: remapSeriesDecorations(cfg.decorations, [...series.flatMap((_, i) => (keep.has(i) ? [i] : [])), null]),
  };
}

/**
 * Pareto helper: sort categories by the first (non-line) series descending and
 * overlay a computed cumulative-% line on a secondary axis — the classic 80/20
 * view. Rewrites the config into a combo.
 */
function applyPareto(cfg: ChartConfig): ChartConfig {
  if (!cfg.pareto) return cfg;
  // The bars are the first series that is neither overlay kind. Testing only
  // against "line" would rank the chart by a marker series when one is written
  // first — sorting the columns by their own benchmark.
  //
  // Nor a SPECIAL row. A Target row typed above the measure is a benchmark by its
  // name, and this runs before `extractErrorRows` takes the special rows out, so
  // it became the bar: the categories were ranked by the target, the cumulative
  // share was computed from it, and the real measure was dropped with no warning.
  // The same rows (`carriedRowRoles`) that `sortCategories` and the small-multiples path already skip, and the band rows, which
  // are a line's and are left over here: a bound is no measure to rank by.
  const roles = carriedRowRoles(
    cfg.kind,
    cfg.data.series.map((s) => s.name),
  );
  const bar = cfg.data.series.find(
    (s, i) => s.type !== "line" && s.type !== "marker" && roles[i] == null && !BAND_ROW.test(s.name.trim()),
  );
  if (!bar) return cfg;
  const order = cfg.data.categories.map((_, c) => c).sort((a, b) => (bar.values[b] ?? 0) - (bar.values[a] ?? 0));
  const pick = <T>(arr: T[] | undefined) => (arr ? order.map((c) => arr[c]) : undefined);
  // The bar keeps its blanks: coalescing them to 0 here handed `columnHasData` a
  // finite number, and a category nobody filled in printed a total of "0" (the
  // same fabricated zero `collapseOther` used to make). Only the running share
  // below treats a blank as nothing to add, which is what it is.
  const barVals = order.map((c) => bar.values[c] ?? null);
  const total = barVals.reduce((a: number, v) => a + Math.max(0, v ?? 0), 0) || 1;
  let run = 0;
  const cum = barVals.map((v) => {
    run += Math.max(0, v ?? 0);
    // Unrounded: the label formatter rounds to the authored decimals. Only float
    // noise is trimmed, so 120/215 keeps 55.81% and 99.996% never reads 100.0%.
    return Math.round((run / total) * 100 * 1e9) / 1e9;
  });
  return {
    ...cfg,
    kind: "combo",
    secondaryAxis: true,
    data: {
      ...cfg.data,
      categories: order.map((c) => cfg.data.categories[c]),
      series: [
        // colors follows the permutation, like values — Pareto's whole point is
        // that the ranked order changes, and a highlight has to travel with it.
        { ...bar, values: barVals, ...(bar.colors ? { colors: pick(bar.colors) } : {}) },
        { name: cfg.labels?.cumulative ?? "Cumulative %", type: "line", values: cum },
      ],
      hundredPercent: pick(cfg.data.hundredPercent),
    },
    // Two series survive and only the bar was authored: every other index is
    // gone, and 1 must not come to name the cumulative line the transform added.
    decorations: remapSeriesDecorations(remapDecorations(cfg.decorations, order, cfg.data.categories, false), [
      cfg.data.series.indexOf(bar),
      null,
    ]),
  };
}

/** "After" / "Dep" row: a 1-based predecessor index, so it moves with the rows. */
const AFTER_ROW = /^(after|dep(endency)?)$/i;

/**
 * Gantt lanes: regroup task rows under one synthesized header per owner.
 *
 * A stable partition, not a sort — inside a lane the rows keep the order they
 * were written in, because that order is the plan. (categorySort refuses to
 * touch a Gantt for exactly that reason; this reorders only on request.) Tasks
 * with no owner keep to themselves at the end, under a header of their own.
 *
 * The subtle part is `After`: its values are 1-based ROW INDICES, so moving
 * rows without renumbering them would silently point every dependency arrow at
 * the wrong task.
 */
function applyGanttLanes(cfg: ChartConfig): ChartConfig {
  if (cfg.kind !== "gantt" || cfg.gantt?.lanes !== "owner") return cfg;
  const { data } = cfg;
  const part = (c: string, i: number) => (c.split("|")[i] ?? "").trim();
  const ownerOf = (c: string) => part(c, 1);
  const lanes: string[] = [];
  for (const c of data.categories) {
    const o = ownerOf(c);
    if (o && !lanes.includes(o)) lanes.push(o);
  }
  if (!lanes.length) return cfg;

  /** New row order: -1 marks a synthesized header. */
  const perm: number[] = [];
  const labels: string[] = [];
  const push = (i: number) => {
    const c = data.categories[i];
    const act = part(c, 0).replace(/^>+\s*/, "");
    const remark = part(c, 2);
    // Drop the owner from the row — the lane header carries it now.
    labels.push(remark ? `> ${act} |  | ${remark}` : `> ${act}`);
    perm.push(i);
  };
  for (const lane of lanes) {
    labels.push(lane);
    perm.push(-1);
    data.categories.forEach((c, i) => {
      if (ownerOf(c) === lane) push(i);
    });
  }
  // Unassigned rows keep their own order, after the lanes — UNDER A HEADER OF
  // THEIR OWN. They were pushed through the same `push` as a lane's members and
  // given no header, so they followed the last owner's tasks at the same "> "
  // indent with nothing between them: drawn as that owner's work, and, because
  // the layout's summary scan runs "from this header to the next one", spanned by
  // that owner's summary bar. In the shipped showcase plan Ben's lane read as
  // ending on 5 Feb, at an unowned Handover, rather than on 2 Feb, at his Ship.
  //
  // Named with the caller's word for "Other" (`labels.other`): the engine stays
  // language-agnostic and that is the one seam it has for a word it injects.
  const unowned = data.categories.flatMap((c, i) => (ownerOf(c) ? [] : [i]));
  if (unowned.length) {
    labels.push(cfg.labels?.other ?? "Other");
    perm.push(-1);
    for (const i of unowned) push(i);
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
  // The rows that stay, by their position in the list as authored: the rows
  // taken out leave a gap, and every series below it moves up. Only the rows really taken as marks (a waterfall draws no
  // error bars, so its "Error" row is a series).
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
        // A new SceneNode kind that reaches here would be silently left at the
        // origin panel's coordinates — a misplaced shape, with nothing failing.
        // This turns that into a compile error at the point of adding the kind.
        const unreached: never = n;
        return unreached;
      }
    }
    return n;
  });
}

/**
 * The number format of each panel. "auto" decimals are read from the data, so a panel of 5 and 7 would print "5.0" beside
 * its neighbour's "10": every panel reads the whole chart's magnitude (an authored count is left alone, and so is a table
 * of sparklines, whose rows are unlike units).
 */
function panelNumberFormat(cfg: ChartConfig, dataSeries: ChartConfig["data"]["series"]): ChartConfig["numberFormat"] {
  if (authoredDecimals(cfg.numberFormat) !== undefined || cfg.decorations?.sparkline) return cfg.numberFormat;
  const seen = dataSeries.flatMap((s) => s.values.filter((v): v is number => v != null && Number.isFinite(v)));
  return { ...cfg.numberFormat, autoFrom: maxOf(seen.map(Math.abs), 0) };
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
 * The rows every panel carries, one of each: what several Error rows add up to is worked out here once. 200 of them read
 * again in each of 56 panels took 20 seconds.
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
  if (!multiples || !MULTIPLES_KINDS.includes(rawCfg.kind)) return null;
  // Sort categories ONCE, ranked across the full data, so every panel shares one
  // x-axis. (Letting each panel sort itself — it inherits categorySort — ranked
  // each panel by its own single series and gave the panels contradictory axes.)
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
  // WHOLE columns. A fraction survived `Math.max`/`Math.min` untouched and went
  // into `si % cols`, so columns 2.5 on five series put THREE 186pt panels in
  // the first row (the third at x = 392, its bars running to 563 on a 480pt
  // chart) and started the second row half a column in. Floored, as every other
  // authored count in this file is; 0.5 and below were already held to one.
  const cols = Math.max(1, Math.min(n, Math.floor(multiples.columns ?? (n <= 3 ? n : Math.ceil(Math.sqrt(n))))));
  const rows = Math.ceil(n / cols);
  const gap = 10;
  const titleH = titleHeight(cfg, style);
  const footH = cfg.footnote ? style.fontSize * 1.3 : 0;
  const panelW = (cfg.width - gap * (cols - 1)) / cols;
  const panelH = (cfg.height - titleH - footH - gap * (rows - 1)) / rows;
  /**
   * A GRID THAT CANNOT EXIST IS NOT DRAWN, and the alternative was worse than
   * "a bit cramped".
   *
   * The subtraction above goes NEGATIVE easily: ten series in two columns is
   * five rows, and on a 300x60 chart with a title and four 10-point gaps it
   * comes out at −0.4. Handing that on as a panel's `height` looks harmless
   * because something downstream will surely clamp it — and something does.
   * `normalizeConfig` calls `clampDim`, which treats any size `<= 0` as a
   * malformed config and substitutes `DEFAULT_SIZE.height`, 300. So each panel
   * was laid out as a FULL 300-POINT CHART and the composition stacked ten of
   * them 9.6 points apart inside a box 60 points tall: 129 of the scene's 139
   * text nodes below the bottom of the chart, and 2,683 overlapping text pairs
   * in the sweep.
   *
   * Proof it was that and not a squeezed panel: a standalone 155x300 chart and
   * one of these panels both place `category-0` at y = 285.0, to the point.
   *
   * `clampDim` is right and stays as it is — `width: NaN` really does arrive
   * from pasted configs and shape tags written in other decks, and repairing it
   * beats a stack trace in a headless render. What was wrong is that an
   * INTERNAL arithmetic error reached a repair meant for external input, which
   * turned "this cannot be drawn" into a plausible-looking wrong answer.
   *
   * `> 0` and no more. Every positive size passes `clampDim` untouched, so this
   * cannot alter a chart that renders today; it only refuses the case that was
   * being silently rewritten. Declining the grid renders the chart whole, which
   * is what this engine does with every other reservation it cannot pay for.
   */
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

/** The chart each panel is, one per data series. */
function panelConfigs(grid: PanelGrid): ChartConfig[] {
  const { cfg, style, dataSeries, carried, panelW, panelH } = grid;
  const panelFormat = panelNumberFormat(cfg, dataSeries);
  return dataSeries.map((s, si) => ({
    ...cfg,
    multiples: undefined,
    categorySort: undefined, // already applied above, on the full data
    // Pareto reorders categories too, and each panel holds ONE series — so left
    // on, every panel sorted itself by its own values and the small multiples
    // ended up with different category orders (A,B,C became B,C,A beside A,C,B),
    // which is exactly the contradictory-axes failure categorySort is cleared to
    // avoid. Each panel also silently grew its own cumulative-% line.
    pareto: undefined,
    title: s.name,
    footnote: undefined,
    width: panelW,
    height: panelH,
    data: { ...cfg.data, series: [{ ...s, color: seriesColor(style, si, s.color) }, ...carried] },
    decorations: panelDecorations(cfg, dataSeries, si).decorations,
    numberFormat: panelFormat,
  }));
}

/**
 * Per-panel extent that also covers the carried Error whiskers (base ± delta)
 * and Target rows — `valueExtent` alone treats an error row as a standalone
 * series, so a whisker or high target could render past the panel edge.
 */
function panelExtent(panel: ChartConfig): ValueExtent | null {
  const { cfg: baseCfg, errors, targets } = extractErrorRows(panel);
  const base = valueExtent(baseCfg);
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
  return {
    min: minOf(exts.map((e) => e.min)),
    max: maxOf(exts.map((e) => e.max)),
    ...(feet.length ? { logMin: minOf(feet) } : {}),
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

  // Shared scale across panels; radar (no valueExtent) pins the global data range.
  //
  // NOT FOR A TABLE OF SPARKLINES, where each row is one KPI and the rows are
  // routinely unlike units — the shipped "KPI sparklines" slide sets signups in
  // the tens beside churn in single digits, and on one scale the churn row is
  // all but a flat line. A sparkline scales to its own values, as it always has,
  // and only a scale the author pinned reaches it (`layoutSparkline` used to
  // ignore even that). A pinned `scale` still puts every row on one.
  let scale = cfg.scale;
  // The panels with a logarithmic axis share its foot too, a decade each of them would take from its own lowest value.
  let logPanels: { min: number; max?: number } | undefined;
  if (!cfg.decorations?.sparkline && (scale?.min == null || scale?.max == null)) {
    const exts = panels.map(panelExtent);
    // The fallback range (a radar has no `valueExtent`) is the data's own, not 0..max
    // floored at 1: that clamped any multiples radar of fractions onto a 0..1 web
    // (rings 0.5 / 1.0 for data of 0.2-0.4, against 20 / 40 for the same numbers
    // x100; the single radar lost the floor in 47aa582). `|| 1` is the all-zero guard
    // the floor was taken for — a pinned 0..0 would divide by zero in every panel's
    // `toR`. The min is the data minimum (0 for non-negative data), so a negative
    // value is not clamped onto the centre of its panel as the single radar's was
    // before r1-11.
    const allVals = dataSeries.flatMap((s) => s.values.filter((v): v is number => v != null));
    const global = unionExtent(exts) ?? { min: minOf(allVals, 0), max: maxOf(allVals, 0) || 1 };
    const max = scale?.max ?? global.max;
    if (global.logMin !== undefined && scale?.min == null) logPanels = { min: global.logMin, max };
    scale = { min: scale?.min ?? global.min, max };
  }

  // The canvas passes the whole composition goes through, run on each part as it is placed so the node budget
  // knows how many nodes the panels so far will leave (every one of them is per node or per panel group).
  const fitToCanvas = (part: SceneNode[]) =>
    clipTextToFrame(aboveLabelFloor(keepInCanvas(part, cfg.width, cfg.height), style.fontSize), cfg.width);
  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) pushAll(nodes, fitToCanvas([titleN]));
  panels.forEach((pcfg, si) => {
    // Built as a build that already holds the panels before it: one panel is a small part of a scene the
    // budget bounds as a whole (750 panels of a 100-series chart was 140,751 nodes before the render layer said no).
    const own = logPanels && drawsLogAxis(pcfg) ? logPanels : scale;
    const panel = withNodesHeld(nodes.length, () => buildChart({ ...pcfg, scale: own }));
    const { notHere } = panelDecorations(cfg, dataSeries, si);
    const kept = notHere.length ? panel.nodes.filter((n) => !notHere.some((p) => n.name?.startsWith(p))) : panel.nodes;
    const dx = (si % cols) * (panelW + gap);
    const dy = titleH + Math.floor(si / cols) * (panelH + gap);
    pushAll(nodes, fitToCanvas(translateNodes(kept, dx, dy, `p${si}-`)));
    // The panel's own labels and rectangles were not counted while it was built (the canvas passes may still cut
    // them); now they have been, so the count is exact, and a build past the bound stops here and not at the next
    // panel's first category.
    checkNodeBudget(nodes.length);
  });
  const foot = footnoteNode(cfg, style, String(cfg.footnote ?? ""));
  if (foot) pushAll(nodes, fitToCanvas([foot]));
  return {
    width: cfg.width,
    height: cfg.height,
    nodes,
    // Described from what the panels DRAW, as `buildChart` describes a single
    // chart (see the comment there): the categories in the order the panels plot
    // them, and the series that became panels — the Error, Target and Band rows
    // carried into every panel are marks on a panel, not data series of their own.
    // `buildChart` used to describe the config as it arrived, so a screen reader
    // announced "3 data series: North, South, Error" over two panels and read the
    // categories in an order no panel uses.
    // A row with no number in it has its panel and its title too.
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
 * categories (scatter/bubble rows and points read as series/categories, which
 * is what the data model calls them). Deliberately concise; it is a summary,
 * not a data table.
 */
export function describeChart(
  cfg: ChartConfig,
  drawnIndices?: ReadonlySet<number>,
  series: ChartData["series"] = drawnSeries(cfg),
): string {
  // hasOwnProperty, not a bare lookup: `kind: "constructor"` otherwise reaches
  // Object.prototype and `??` does not catch it, because a function is not
  // nullish. The chart's accessible description then opened with
  // "function Object() { [native code] }" — which is what a screen reader
  // announces, and what the .pptx carries as the shape's alt text.
  const label = (Object.prototype.hasOwnProperty.call(KIND_LABEL, cfg.kind) && KIND_LABEL[cfg.kind]) || "chart";
  // What is DRAWN, counted: a nameless series or category is still one (a list of names alone said
  // "1 data series: B" over two bars). A waterfall's blank spacer columns are gaps, not categories.
  const spacers = new Set(cfg.kind === "waterfall" ? asList(cfg.waterfall?.spacerIndices) : []);
  const drawn = drawnIndices ?? new Set(drawnCategoryIndices(cfg));
  const allCats = (cfg.data?.categories ?? [])
    .filter((c, i) => drawn.has(i) && !(spacers.has(i) && !c))
    .map((c) => spokenCategory(cfg.kind, c));
  const cats = allCats.filter(Boolean);
  const seriesNames = series.map((s) => s.name).filter(Boolean);
  const list = (xs: string[], n = 4) =>
    xs.length <= n ? xs.join(", ") : `${xs.slice(0, n).join(", ")} and ${xs.length - n} more`;
  const bits: string[] = [`${label}${cfg.horizontal ? " (horizontal)" : ""}`];
  if (series.length && rowsAreObservations(cfg))
    bits.push(`${series.length} observation${series.length === 1 ? "" : "s"}`);
  else if (series.length) bits.push(countNamed(series.length, "data series", seriesNames, list));
  if (allCats.length)
    bits.push(countNamed(allCats.length, allCats.length === 1 ? "category" : "categories", cats, list));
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
 * The kinds that take no decoration stage (cagr and difference arrows, value
 * lines, callouts, label de-collision) and no background bands.
 *
 * Two different reasons to skip, and they were one flag. Most decorations really
 * do assume a vertical value axis. The Error and Target marks do not — they
 * follow whichever axis carries the value, and the anchors already publish both
 * maps. Folding "this kind has no decorations" together with "this chart is on
 * its side" meant a `Target` row on a bar chart was extracted from the data and
 * then never drawn back: the numbers the user typed vanished from the chart
 * entirely, which is worse than undecorated, because the row would at least have
 * rendered as a bar. That is the documented bullet-chart recipe, and a bullet
 * graph is conventionally horizontal.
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
 * Widen the auto scale so error bars and target ticks stay inside the plot.
 * valueExtent already folds the whiskers and ticks in — it has to, since Same
 * Scale reads it — so this only has to round the result to nice ticks.
 *
 * The `!cfg.horizontal` this carried was the THIRD place that assumption was
 * written down, and the last one to bite: with the marks now drawn on a bar
 * chart, an unwidened axis put a whisker for 34 at x = 530.9 on a 480-wide
 * canvas. The widening was never orientation-specific — it is arithmetic on
 * the value domain — it was only unreachable while nothing drew there.
 */
function widenScaleForMarks(
  cfg: ChartConfig,
  errors: ErrorDeltas | null,
  targets: (number | null)[] | null,
): ChartConfig {
  if (!(errors || targets) || (cfg.scale?.max != null && cfg.scale?.min != null)) return cfg;
  const ext = drawnExtent(cfg, errors, targets);
  if (!ext) return cfg;
  const ticks = niceTicks(ext.min, ext.max, 5, tickStepFloor(cfg.numberFormat));
  return {
    ...cfg,
    scale: {
      ...cfg.scale,
      min: cfg.scale?.min ?? ext.logMin ?? ticks[0],
      max: cfg.scale?.max ?? ticks[ticks.length - 1],
    },
  };
}

/** Is the value axis drawn logarithmic? The setting stays with a chart whose kind changes, and most kinds take no notice of it. */
function drawsLogAxis(cfg: ChartConfig): boolean {
  if (!cfg.logScale || cfg.horizontal) return false;
  if (cfg.kind !== "clustered" && cfg.kind !== "line" && !(cfg.kind === "combo" && cfg.combo?.columns === "clustered"))
    return false;
  return cfg.data.series.some((s) => s.values.some((v) => v != null && v > 0));
}

/**
 * The scale that also holds the value lines, or undefined where the drawn one does (or the author pinned it). A target of 800
 * over columns of 610 was drawn on the top edge of an axis that ends at 700, labelled "800". Read off the drawn chart, whose
 * map of values to heights stops at the plot's edge: a line past it stands where a slightly smaller one would.
 */
function scaleForValueLines(cfg: ChartConfig, decor: Decorations, a: LayoutAnchors): ChartConfig["scale"] | undefined {
  const toY = a.valueToY;
  const log = drawsLogAxis(cfg);
  const at = (decor.valueLines ?? (decor.valueLine ? [decor.valueLine] : []))
    .map((l) => (l.mode === "value" ? l.value : NaN))
    .filter((v) => Number.isFinite(v) && !(log && v <= 0));
  if (!toY || !at.length) return undefined;
  const upper = (v: number) => toY(v) < a.plot.y + a.plot.h / 2;
  const past = (v: number, inward: number) => v !== 0 && toY(v) === toY(v + inward * Math.abs(v) * 1e-6);
  const [lo, hi] = [minOf(at), maxOf(at)];
  const over = cfg.scale?.max == null && upper(hi) && past(hi, -1);
  const under = cfg.scale?.min == null && !upper(lo) && past(lo, 1);
  if (!over && !under) return undefined;
  // An axis that follows its data (or is logarithmic) has no zero to count its round steps from: it ends at the line itself.
  const exact = log || cfg.kind === "candlestick" || cfg.kind === "boxplot" || cfg.kind === "violin";
  const ext = drawnExtent(cfg, null, null);
  const ticks = niceTicks(
    Math.min(0, lo, ext?.min ?? 0),
    Math.max(0, hi, ext?.max ?? 0),
    5,
    tickStepFloor(cfg.numberFormat),
  );
  return {
    ...cfg.scale,
    ...(over ? { max: exact ? hi : ticks[ticks.length - 1] } : {}),
    ...(under ? { min: exact ? lo : ticks[0] } : {}),
  };
}

/**
 * Error bars from Error / Error+ / Error− rows: a whisker with caps at the
 * column total (or line point), on the shared value scale.
 *
 * Added to the scene `nodes` as they are built, and counted against the node budget once a category: they are
 * nodes of the scene like any other (a chart just under the bound with an Error row and a Target row built
 * whole and was refused only after).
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
    // A blank category has no value to be uncertain about: its whisker stood on the baseline.
    if ((plus == null && minus == null) || a.columnHasData?.[c] === false) return;
    const base = a.columnValue[c];
    // `categoryX` is the category's centre on the CROSS axis — its x on a
    // column chart, its y on a bar. `types.ts` says so where it is declared.
    // On a cluster the whisker belongs to the bar whose value it stands at, not to the gap beside it.
    const mid = a.columnTopX?.[c] ?? a.categoryX[c];
    const capW = Math.min(a.categoryWidth[c] * 0.35, 10);
    const hi = valueToPos(base + (plus ?? 0));
    const lo = valueToPos(base - (minus ?? 0));
    /** A line along the VALUE axis, at `mid` on the cross axis. */
    const along = (v1: number, v2: number) =>
      H ? { x1: v1, y1: mid, x2: v2, y2: mid } : { x1: mid, y1: v1, x2: mid, y2: v2 };
    /** A cap ACROSS the value axis, at value `v`. */
    const across = (v: number) =>
      H
        ? { x1: v, y1: mid - capW / 2, x2: v, y2: mid + capW / 2 }
        : { x1: mid - capW / 2, y1: v, x2: mid + capW / 2, y2: v };
    nodes.push({ kind: "line", ...along(hi, lo), stroke: style.axis, strokeWidth: 1, name: `error-${c}` });
    if (plus != null)
      nodes.push({ kind: "line", ...across(hi), stroke: style.axis, strokeWidth: 1, name: `error-cap-hi-${c}` });
    if (minus != null)
      nodes.push({ kind: "line", ...across(lo), stroke: style.axis, strokeWidth: 1, name: `error-cap-lo-${c}` });
  });
}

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
  const names =
    drawn && !H ? nodes.flatMap((n) => (n.kind === "text" && /^category-/.test(n.name ?? "") ? [n.y] : [])) : [];
  const canvas = H
    ? { from: a.plot?.x ?? 0, to: cfg.width }
    : { from: titleInkBottom(cfg, style), to: Math.min(cfg.height, minOf(names)) };
  cfg.data.categories.forEach((_, c) => {
    checkNodeBudget(nodes.length, nodes);
    const t = targets[c];
    if (t == null) return;
    const mid = a.categoryX[c];
    // A line's first and last point stand nearer the edge than the tick is long: shorten it, evenly, to stay on the canvas.
    const room = Math.min(mid, (H ? cfg.height : cfg.width) - mid) - TARGET_TICK_WIDTH / 2;
    const half = Math.max(0, Math.min(a.categoryWidth[c] * 0.62, 26, room));
    const v = valueToPos(t);
    // ACROSS the bar at the target value: a horizontal rule on a column
    // chart, a vertical one on a bar. Same mark, same meaning, turned.
    const tick = H
      ? { x1: v, y1: mid - half, x2: v, y2: mid + half }
      : { x1: mid - half, y1: v, x2: mid + half, y2: v };
    nodes.push({ kind: "line", ...tick, stroke: style.text, strokeWidth: TARGET_TICK_WIDTH, name: `target-${c}` });
    if (!drawn) return;
    const gap = targetGapNodes(cfg, style, a, c, t, valueToPos);
    clearTargetGap(gap, drawn.get(c) ?? { bars: [], numbers: [] }, H, style.text, canvas);
    pushAll(nodes, gap);
  });
}

/** The footnote line's parts: the "100% = N" note, the author's source, the spread disclosure. */
function footnoteParts(cfg: ChartConfig, decor: Decorations): string[] {
  const parts: string[] = [];
  if (decor.hundredPercentNote) {
    const total = hundredPercentTotal(cfg);
    if (total != null) parts.push(`100% = ${formatNumber(total, resolveFormat([total], cfg.numberFormat))}`);
  }
  if (cfg.footnote) parts.push(cfg.footnote);
  // Overlap relief is an approximation, so the chart discloses it — quoting
  // the cap the layout actually enforces, not a restatement of it.
  const sc = spreadCap(cfg);
  if (sc) {
    parts.push(
      `${sc.axis.toUpperCase()} positions approximate: markers spread by up to ±${formatNumber(sc.limit, resolveFormat([sc.limit], cfg.numberFormat))} to reduce overlap`,
    );
  }
  return parts;
}

/**
 * The last gate on label size: text smaller than `MIN_LABEL_FS` is not drawn.
 *
 * Every layout that shrinks a label to fit steps down in half points, and a loop
 * written `while (f > 5 && !fits(f)) f -= 0.5` walks from 5.3 to 4.8 and draws
 * there — below the documented floor, as ink no reader can resolve. There are
 * dozens of those loops (footnote, series and category names, segment labels,
 * sunburst rings, butterfly ticks, small-multiples titles), so the floor is
 * enforced once, here, where every scene passes, and not loop by loop. Ordinary
 * charts never draw below it, so this drops nothing from them.
 *
 * Only for a chart whose own font is above the floor to begin with. A font the
 * author set at 1pt or 5pt is a request for tiny text, not a label that shrank,
 * and dropping every label of it would leave no chart at all.
 */
function aboveLabelFloor(nodes: SceneNode[], baseFontSize: number): SceneNode[] {
  if (baseFontSize < MIN_LABEL_FS + 1) return nodes;
  return nodes.some((n) => n.kind === "text" && !!n.text && n.fontSize < MIN_LABEL_FS - 1e-9)
    ? nodes.filter((n) => n.kind !== "text" || !n.text || n.fontSize >= MIN_LABEL_FS - 1e-9)
    : nodes;
}

/**
 * Take `drop` out of the scene in place. Spliced rather than reassigned:
 * `nodes` is the scene array the whole builder has been appending to, and later
 * passes hold the same reference.
 */
function removeNodes(nodes: SceneNode[], drop: ReadonlySet<SceneNode>): void {
  if (drop.size) for (let i = nodes.length - 1; i >= 0; i--) if (drop.has(nodes[i])) nodes.splice(i, 1);
}

/** Manual label nudges (think-cell's label dragging, config-driven). */
function applyLabelOffsets(nodes: SceneNode[], offsets: NonNullable<ChartConfig["labelOffsets"]>): void {
  for (const n of nodes) {
    const off = n.name && offsets[n.name];
    if (off && n.kind === "text") {
      n.x += off.dx;
      n.y += off.dy;
      // A callout's sentence takes its box and the start of its tail along: the bubble moves as one, the tail's tip stays on the mark.
      const bubble = /^callout-text-(\d+)$/.exec(n.name ?? "");
      if (bubble) {
        for (const m of nodes) {
          if (m.kind === "rect" && m.name === "callout-box-" + bubble[1]) {
            m.x += off.dx;
            m.y += off.dy;
          } else if (m.kind === "line" && m.name === "callout-tail-" + bubble[1]) {
            m.x1 += off.dx;
            m.y1 += off.dy;
          }
        }
      }
    }
  }
}

/**
 * A scene of more nodes than this keeps its labels where the layout put them: the passes that move labels apart look at every pair of
 * neighbours, and nothing in it can be read anyway (a slide takes 5,000 shapes). A line chart of 256 series, every label and 256
 * callouts took 40 to 70 s before it was refused as too large. The panels of small multiples count together.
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
  const markPos = decorless ? undefined : valueToPos;
  // Background bands go BEFORE the layout's nodes so they render behind the
  // data (scatter/bubble draw their own, in value units).
  // Bands are the other half of the bullet recipe and follow the same rule:
  // `bandNodes` reads the orientation itself now, so only the kind gates them.
  const bands =
    !decorless && !BANDLESS_KINDS.has(cfg.kind) && decor.bands?.length
      ? bandNodes(cfg, style, decor, result.anchors)
      : [];
  const nodes = skipDecor
    ? [...bands, ...result.nodes]
    : [...bands, ...result.nodes, ...decorationNodes(cfg, style, decor, result.anchors)];

  // Counted against the node budget with the end passes in view, as the layouts' nodes are.
  withEndPass(
    () => endPassContext(cfg, style, decor),
    () => {
      if (errors && markPos) errorBarNodes(nodes, cfg, style, result.anchors, errors, markPos);
      if (targets && markPos) targetTickNodes(nodes, cfg, style, result.anchors, targets, markPos);
    },
  );

  const tidy = nodesHeldBefore() + nodes.length <= MAX_TIDY_NODES;
  if (tidy && (errors || targets) && markPos)
    clearWhiskers(
      nodes,
      cfg.kind === "line" ? "first" : cfg.kind === "area" ? "last" : null,
      !!cfg.horizontal,
      cfg.width,
      titleInkBottom(cfg, style),
    );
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
    liftGrandTotal(nodes, titleInkBottom(cfg, style));
    resolveLabelCollisions(nodes, cfg.height);
    // A total a value line or a difference level crosses stands just over the line instead.
    clearTotalsOfLevelLines(nodes);
    // The one fixed label the passes above cannot move: see `clearGrandTotal`.
    liftGrandTotal(nodes, titleInkBottom(cfg, style));
    clearGrandTotal(nodes);
    // And the bubble that no label can dodge: see `clearCallouts`.
    clearCallouts(nodes, cfg.width, cfg.height, titleInkBottom(cfg, style));
  }
  // The difference caption takes a place the data, the text and its own arrow leave clear.
  if (tidy) settleDifferenceCaption(nodes, cfg.width, cfg.height);
  return { result, nodes, skipDecor, tidy, arrowAt: bands.length + result.nodes.length };
}

/** Build a renderer-agnostic scene from a chart config. Pure and synchronous. */
export function buildChart(rawCfg: ChartConfig): Scene {
  const cfg0 = normalizeConfig(rawCfg);
  const multiples = buildMultiples(cfg0);
  if (multiples) return { ...multiples, title: cfg0.title };
  const extracted = extractErrorRows(sortCategories(applyPareto(applyGanttLanes(cfg0))));
  const collapsed = collapseOther(extracted.cfg);
  // Described from the config the chart is DRAWN from, not the one it arrived
  // as. Every transform above changes what a reader sees: `sortCategories` and
  // `applyPareto` reorder the categories, `applyPareto` also turns a clustered
  // chart into a combo and adds the cumulative line, and `collapseOther` buckets
  // the tail into "Other". Described from `cfg0`, a pareto announced itself as a
  // "clustered column chart. 1 data series: V. 4 categories: C0, C1, C2, C3"
  // while drawing a combo with two series and the categories in the order
  // C1, C2, C0, C3 — so the one reader who cannot check it against the picture
  // got the wrong chart, the wrong series count and the wrong order.
  const a11y = { title: collapsed.title, desc: describeChart(collapsed) };
  const { errors, targets } = extracted;
  let cfg = widenScaleForMarks(collapsed, errors, targets);
  // `resolveStyle` reads every spelling of "no canvas" as one answer for the maths
  // in the layouts below; the SVG and the slide still take their canvas from
  // `cfg.style.background` itself.
  const style: ChartStyle = resolveStyle(cfg.style);
  // A waterfall's highest gap to a target has its label over it, and over that the total's number where its bar is too narrow for
  // it. A pinned scale (a panel's) leaves no air of its own for the second.
  const gapRoom =
    cfg.kind === "waterfall" && targets && !cfg.horizontal
      ? style.fontSize * (collapsed.scale?.max != null ? 2.2 : 0.8)
      : 0;
  let decor: Decorations = { ...DEFAULT_DECOR, ...cfg.decorations, headroom: gapRoom };

  let drawn = drawBody(cfg, style, decor, errors, targets);
  const wider = drawn.skipDecor ? undefined : scaleForValueLines(cfg, decor, drawn.result.anchors);
  if (wider) {
    cfg = { ...cfg, scale: wider };
    drawn = drawBody(cfg, style, decor, errors, targets);
  }
  // The growth arrow goes over what is drawn between its ends, which only the drawn chart can say the height of: where it lacks
  // room the chart is drawn once more with it (and once more without the arrow's row where there is no arrow). Not on a pinned
  // scale, whose charts are compared by height (Same Scale, panels).
  if (decor.cagr && !drawn.skipDecor) {
    const arrowRoom = arrowShortfall(cfg, style, decor, drawn.result.anchors, drawn.nodes);
    if (arrowRoom !== 0 && collapsed.scale?.max == null) {
      decor = arrowRoom ? { ...decor, headroom: gapRoom + arrowRoom } : { ...decor, cagr: undefined };
      drawn = drawBody(cfg, style, decor, errors, targets);
    }
    const arrow = cagrArrowNodes(cfg, style, decor, drawn.result.anchors, drawn.nodes);
    arrow.forEach((n, i) => drawn.nodes.splice(drawn.arrowAt + i, 0, n));
    removeNodes(drawn.nodes, settleGrowthCaption(drawn.nodes, cfg.width, cfg.height));
    // The bubbles once more, off the arrow and its caption.
    if (arrow.length && drawn.tidy) clearCallouts(drawn.nodes, cfg.width, cfg.height, titleInkBottom(cfg, style));
  }
  const { result, nodes, tidy } = drawn;

  // A treemap's layout skips a tile a hairline group has no room for, which the config alone cannot say: the tiles it
  // DREW are named for their category, so the description counts those instead of running the layout twice. A tile
  // squeezed to nothing is drawn as an empty rect (the layout takes a point off each side), so it does not count.
  if (cfg.kind === "treemap") {
    const tiles = new Set<number>();
    for (const n of result.nodes) {
      const m = n.kind === "rect" && n.w > 0 && n.h > 0 ? /^tile-(\d+)$/.exec(n.name ?? "") : null;
      if (m) tiles.add(Number(m[1]));
    }
    a11y.desc = describeChart(collapsed, tiles);
  }

  // A combo's totals and its line's point labels can both want one band on a
  // short frame, where neither can move (the flip below the point lands off the
  // bottom of the canvas). Whichever `tightLabelPriority` does not favour is
  // dropped — but only where it is STILL colliding after every legal move above,
  // so a roomy chart keeps both.
  // Sideways too, which `skipDecor` used to exclude along with the rest of the
  // decoration stage. This pass adds nothing to a scene — it only removes labels
  // that are still unreadable after every legal move — and a horizontal combo
  // needs it as much as an upright one: its line name sits at the line's last
  // point, in the same few points of canvas the last point labels want.
  if (tidy) removeNodes(nodes, unplaceableComboLabels(nodes, decor.tightLabelPriority ?? "columns"));

  // A band's name is decoration over the data and nothing else moves for it: it takes a place the
  // data, the other text and the arrows leave clear, or goes in front of the data on a plate, or
  // shrinks, or is left out. After the movable labels have settled, so it yields to where they ended up.
  if (tidy) removeNodes(nodes, settleBandLabels(nodes, cfg.width, style.background));
  // A value line's number stands at the left end of its line and, where a column is under it there, takes a gap along the line or a plate.
  if (tidy) settleValueLineLabels(nodes, style.background);

  // The other half of a trade this engine had already decided but not carried
  // out: a scatter or bubble point label is allowed into the strip where the
  // tick numbers live, because a point's label is data and a tick number is
  // chrome. Both were drawn anyway, through each other. The chrome yields now.
  //
  // After de-collision and after the combo drop, for the same reason those run
  // in that order: only a tick number still covered once every legal move has
  // been made is worth removing.
  if (tidy) removeNodes(nodes, tickLabelsUnderPointLabels(nodes));

  if (cfg.labelOffsets) applyLabelOffsets(nodes, cfg.labelOffsets);
  // Last of the labels to move: a callout's tail stops at the label over its anchor, wherever that ended up.
  if (tidy) trimCalloutTails(nodes);
  // Where every text ended up, in an ink that reads there.
  if (tidy) inkOverZones(nodes, style);
  // Last gate before the scene leaves the engine — see `finiteNodes`. The
  // PowerPoint renderers write a file, and a NaN coordinate makes it one
  // PowerPoint may refuse to open.
  return {
    width: cfg.width,
    height: cfg.height,
    nodes: clipTextToFrame(aboveLabelFloor(finiteNodes(nodes), style.fontSize), cfg.width),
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
    case "stacked": {
      // Each stack of a clustered-stacked chart on its own: the axis reaches the tallest of them, not their sum.
      const stacks = new Map<number, ChartConfig["data"]["series"]>();
      for (const s of data.series) stacks.set(s.stack ?? 0, [...(stacks.get(s.stack ?? 0) ?? []), s]);
      const sums = (part: (v: number) => number) =>
        [...stacks.values()].flatMap((list) => cats.map((c) => list.reduce((a, s) => a + part(s.values[c] ?? 0), 0)));
      return {
        min: minOf(
          sums((v) => Math.min(0, v)),
          0,
        ),
        max: maxOf(
          sums((v) => Math.max(0, v)),
          0,
        ),
      };
    }
    case "clustered":
    case "line":
      return { min: minOf(vals, 0), max: maxOf(vals, 0) };
    case "boxplot":
      return boxplotExtent(cfg);
    case "area": {
      // Areas stack under the baseline too (layout/line.ts dips negatives below
      // zero), so the extent must mirror "stacked" — a hard 0 floor here clipped
      // every negative area on the shared-scale paths (small multiples, Same Scale).
      const pos = cats.map((c) => data.series.reduce((a, s) => a + Math.max(0, s.values[c] ?? 0), 0));
      const neg = cats.map((c) => data.series.reduce((a, s) => a + Math.min(0, s.values[c] ?? 0), 0));
      return { min: minOf(neg, 0), max: maxOf(pos, 0) };
    }
    case "waterfall": {
      // One chain, shared with the layout. This used to be a second walk that
      // added only series[0] and skipped spacerIndices, so a stacked bridge
      // reported the first series' total as the whole chart's — 63 instead of
      // 114 — and Same scale then clipped the bars off the shape.
      return waterfallExtent(cfg);
    }
    default:
      return null;
  }
}

/** `logMin`: the foot of a logarithmic axis, which has no zero to start from; absent on every other chart. */
type ValueExtent = { min: number; max: number; logMin?: number };

/**
 * Value-axis extent of a chart (for think-cell's Same Scale): the range the
 * auto scale would cover. Null for charts without a value axis (100%, Mekko,
 * butterfly, scatter, gantt).
 *
 * This reports what the layout DRAWS, not what the datasheet holds. Error and
 * Target rows are chart anatomy rather than data — counting an Error row's
 * magnitude as a data point gave a range that was neither — so they are pulled
 * out first and then folded back in as the whiskers and ticks they become.
 * Same Scale writes this straight back as a hard `scale` override, which
 * suppresses the auto-widen below, so anything this under-reports renders off
 * the shape.
 */
export function valueExtent(cfg: ChartConfig): ValueExtent | null {
  // The SAME normalisation `buildChart` runs before it lays anything out, in the
  // same order. Anything this skips is measured on data the chart does not draw.
  //
  // `collapseOther` is the one that changes VALUES rather than order, and it was
  // missing: on a clustered chart the synthesized "Other" series is the SUM of
  // the collapsed tail, which is taller than any single series `dataExtent` can
  // see. Same Scale writes this answer straight back as a hard `cfg.scale`,
  // which suppresses every auto-widen downstream — precisely the failure this
  // function's own docstring names. Measured: an `otherBucket:{max:3}` chart
  // whose Other bar reaches 120 reported max 50, and Same Scale then drew that
  // bar at y = -375.6 with h = 657.6 on a 300pt canvas.
  //
  // `normalizeConfig` was the OTHER one missing, and it is the first thing
  // `buildChart` does. It is what guarantees `Series.name` is a string and drops
  // a null series entry, and the three passes below all call `s.name.trim()`
  // unguarded — so a series written as `{ values: [...] }` with no name, which
  // the skill will happily write into a POWERCHART_CONFIG tag, rendered fine
  // through `buildChart` and threw a TypeError here. `doSameScale` maps this
  // over the deck without a guard, so one such chart aborted the whole
  // Same-Scale operation and nothing was rescaled.
  const clean = normalizeConfig(cfg);
  // Small multiples come first, as in `buildChart`: each panel draws one series, so the axis reaches the tallest of them and
  // not the stack of them all. A radar's panels have no extent, and nor has the chart. A table of sparklines has none either: each
  // row scales to itself.
  const grid = panelGrid(clean);
  if (grid) {
    if (grid.cfg.decorations?.sparkline) return null;
    const exts = panelConfigs(grid).map(panelExtent);
    return unionExtent(exts);
  }
  const extracted = extractErrorRows(sortCategories(applyPareto(applyGanttLanes(clean))));
  return drawnExtent(collapseOther(extracted.cfg), extracted.errors, extracted.targets);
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
 * valueExtent for a config whose carried rows are already extracted — the state
 * buildChart is in by the time it needs the scale. Re-extracting there would
 * find nothing left to extract and silently widen by zero.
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

/**
 * The value each category's error whisker stands on, as `a.columnValue` will publish it; null for a kind whose anchor
 * is not computed here (the caller then reaches conservatively).
 */
function whiskerAnchors(cfg: ChartConfig): number[] | null {
  const { data, kind } = cfg;
  const at = (s: ChartData["series"][number], c: number) => s.values[c] ?? 0;
  const cats = data.categories.map((_, c) => c);
  switch (kind) {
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
  const rows = cfg.kind === "line" ? cfg.data.series.slice(0, 1) : cfg.data.series;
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
 * Grow an extent to cover the decorations drawn beyond the data: error whiskers,
 * target ticks and threshold lines. Deliberately conservative — whiskers are
 * anchored per category, but taking the largest delta against the extreme value
 * can only over-reach, and over-reaching costs a little white space where
 * under-reaching pushes ink off the shape.
 */
function widenForAnatomy(
  base: { min: number; max: number },
  cfg: ChartConfig,
  errors: { plus: (number | null)[]; minus: (number | null)[] } | null,
  targets: (number | null)[] | null,
): ValueExtent {
  // Only FINITE numbers widen an extent. A value line with no number is NaN to
  // `Math.min`/`Math.max`, and an overflowing sum is Infinity; Same Scale takes
  // the min and max of every chart's extent, so either one written through here
  // would poison the scale of every chart on the slide.
  const nums = (xs: (number | null | undefined)[] | null | undefined) =>
    (xs ?? []).filter((v): v is number => typeof v === "number" && Number.isFinite(v));
  const maxPlus = Math.max(0, maxOf(nums(errors?.plus)));
  const maxMinus = Math.max(0, maxOf(nums(errors?.minus)));
  const targetVals = nums(targets);
  // Same normalization decor.ts applies to the legacy single valueLine. Only an
  // explicit threshold can sit outside the data — a "mean" line never can.
  const decor = cfg.decorations;
  // Nor does a sideways chart, which draws no value line.
  const lineVals = nums(
    (cfg.horizontal ? [] : (decor?.valueLines ?? (decor?.valueLine ? [decor.valueLine] : [])))
      .filter((l): l is { mode: "value"; value: number } => l.mode === "value")
      .map((l) => l.value),
  );
  // A data end that is itself not finite (values that overflow when summed) is
  // dropped like any other non-finite contribution; 0 is always in the range.
  // What the whiskers REALLY reach: each stands on its own column's value, so a column of 100 with a minus of 10 reaches 90 and
  // not (0 - 10). Kinds whose anchor is not known here keep the conservative reach of the extreme against the largest delta.
  const reach = whiskerReach(cfg, errors);
  const low = reach ? Math.min(base.min, reach.min) : base.min - maxMinus;
  const high = reach ? Math.max(base.max, reach.max) : base.max + maxPlus;
  const lowOk = Number.isFinite(low) ? low : 0;
  const highOk = Number.isFinite(high) ? high : 0;
  const extent: ValueExtent = {
    min: Math.min(lowOk, 0, minOf(targetVals), minOf(lineVals)),
    max: Math.max(highOk, 0, maxOf(targetVals), maxOf(lineVals)),
  };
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
