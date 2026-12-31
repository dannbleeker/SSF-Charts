import {
  authoredDecimalsCount,
  carriedRowRoles,
  clampDim,
  DEFAULT_SIZE,
  pinnedOnTable,
  withReadCells,
} from "../core/chart";
import { labelText } from "../core/authored-text";
import { withReadIndices } from "../core/authored-indices";
import { finiteNumber } from "../core/authored-number";
import { fewFields } from "../core/config-parts";
import { PALETTES } from "../core/style";
import type { ChartConfig, ChartData, ChartKind, Decorations, Series } from "../core/types";
import { resolveStyleFile, type DeckStyle, type StylePreference } from "../core/deck-style";
import { sampleConfig } from "../core/samples";
import type { EditTarget } from "../render/powerpoint";
import { formatNumber } from "../core/format";
import { isTotalToken, openingTotal, waterfallChain } from "../core/layout/waterfall";
import { t } from "./i18n";
import { repairStoredStyle } from "./style-check";
import { dataToSheet, sheetSaysStacks, fractionalDays, restoreFractionalDays, type SheetModel } from "./sheet-model";
import { formulaReader } from "./sheet-formula";
import { clipChartData } from "./sheet-budget";
import { sheetData } from "./sheet-data-memo";

/**
 * The pane's state, and the two translations between it and a `ChartConfig`: `stateFromConfig` fills it (load,
 * template, JSON) and `currentConfig` reads it back (preview, insert, export). Nothing here touches the DOM, so it
 * can sit under every other pane module without an import cycle.
 */

export interface AppState {
  kind: ChartKind;
  sheet: SheetModel;
  decorations: Partial<Decorations>;
  /**
   * Whether `decorations.valueAxis` was a plain `true` before "Datamark axis" replaced it: two boxes write one
   * three-valued field (false, true, "datamarks"), and unticking the datamark box must restore what it was. Per
   * loaded chart, not part of a chart; starts false.
   */
  axisUnderDatamarks: boolean;
  horizontal: boolean;
  title: string;
  /** Frame size in points. The single source of truth: the size inputs write here and `currentConfig()` reads here. */
  width: number;
  height: number;
  segmentOrder: NonNullable<ChartConfig["segmentOrder"]>;
  scaleMin: string;
  scaleMax: string;
  /** The minimum Same scale wrote into the chart (`StoredScale.autoMin`), while the box still holds it. */
  scaleAutoMin: number | undefined;
  /** The maximum Same scale wrote into the chart (`StoredScale.autoMax`), while the box still holds it. */
  scaleAutoMax: number | undefined;
  /** The Same scale pin the pane let go of when this sparkline became a table (`dropTablePin`), for when it is one row again. */
  tablePin?: Pick<AppState, "scaleMin" | "scaleMax" | "scaleAutoMin" | "scaleAutoMax">;
  breakFrom: string;
  breakTo: string;
  decimals: string; // "auto" | "0" | "1" | "2"
  suffix: string;
  locale: string;
  /** `numberFormat.grouping`, ticked unless the chart says `false`: the same read the engine makes (`!== false`). */
  grouping: boolean;
  labelContent: string; // comma-joined parts, "" = default
  paletteName: string;
  /**
   * Style carried in from a loaded chart (fonts, negative/neutral, a palette matching no preset). Overrides the
   * corporate style file; `paletteName` still wins over `style.palette` once the user picks one.
   */
  style?: NonNullable<ChartConfig["style"]>;
  /** Per-series color overrides, by ROW INDEX (see seriesMeta). */
  seriesColors: (string | undefined)[];
  /**
   * Series fields the datasheet can't carry (combo `type`, hatch `pattern`, per-point `colors`, `scenario`, and a `stack` where
   * `sheetSaysStacks` is false),
   * re-attached by `currentConfig`. Indexed by ROW, not series name: the datasheet preserves the row index, and a
   * name key loses its entry when a series is renamed or two series share a name.
   */
  seriesMeta: (
    | (Pick<Series, "type" | "pattern" | "colors" | "scenario" | "stack"> & {
        /**
         * The fractional epoch days of a Gantt date row, by CATEGORY (null where the day is whole): the grid shows
         * each as its ISO day and reads it back floored. Spliced with the columns, like `colors`. See `fractionalDays`.
         */
        days?: (number | null)[];
        /** A waterfall's opening-total mark, parked here when the sheet was transposed, for the next transpose to give back. See `transposeSideChannels`. */
        opening?: boolean;
        /**
         * What a transpose parked here: the series-level colour, type, pattern, scenario and stack of the series that are now
         * categories, by CATEGORY. Spliced with the columns, like `colors`. See `transposeSideChannels`.
         */
        carry?: ({
          color?: string;
          type?: Series["type"];
          pattern?: Series["pattern"];
          scenario?: Series["scenario"];
          stack?: number;
        } | null)[];
      })
    | undefined
  )[];
  axisTitle: string;
  logScale: boolean;
  /** `render: "image"`: insert one raster picture instead of native shapes. */
  renderImage: boolean;
  /** Footnote / source line ("Kilde: …"). */
  footnote: string;
  /** Comma-separated slice indices to explode (pie/doughnut), 1-based in the UI. */
  pieExplode: string;
  /**
   * Kind-specific / advanced config with no pane control, preserved verbatim across load, edit and export (and the
   * shape-tag re-save). pie / waterfall / numberFormat are MERGED with their pane-driven parts in `currentConfig`, so
   * the control still wins for the fields it owns.
   */
  extras: Pick<
    ChartConfig,
    | "boxplot"
    | "heatmap"
    | "map"
    | "combo"
    | "gapWidth"
    | "overlap"
    | "multiples"
    | "scatter"
    | "radar"
    | "gantt"
    | "butterfly"
    | "tilemap"
    | "otherBucket"
    | "pareto"
    | "categorySort"
    | "secondaryAxis"
    | "labelOffsets"
    | "pie"
    | "waterfall"
    | "numberFormat"
    | "labels"
  >;
  /** When set, "Update chart" replaces this shape in place. */
  editTarget: EditTarget | null;
}

/**
 * Whether NEW charts default to a picture. A default, not an override: it seeds a new chart's state only, and an
 * existing chart's own `render` still wins, so the preference never rewrites work already on a slide. Default OFF,
 * because a picture is not editable in PowerPoint.
 *
 * Declared above its first use: `rememberedPicturePref` runs at module init while building `state`, and a `const`
 * declared further down is in its temporal dead zone then, so the `catch` would swallow the ReferenceError and the
 * preference would silently never load.
 */
export const PICTURE_PREF_KEY = "ssf-charts-render-image";

/** What a list of exploded slices may be separated by: a comma, a semicolon or spaces (`1, 3`, `1;3`, `1 3`). */
export const EXPLODE_SEPARATORS = /[,;\s]+/;

/**
 * The remembered "insert as picture" default, for a NEW chart only. Read here, not in `stateFromConfig`, which also
 * runs on LOAD and would rewrite an existing shapes chart into a picture. Storage can throw (a private window,
 * blocked site data) and the pane must open regardless: an unreadable preference is the default, off.
 */
function rememberedPicturePref(): boolean {
  try {
    return localStorage.getItem(PICTURE_PREF_KEY) === "1";
  } catch {
    return false;
  }
}

/**
 * The preference as the pane holds it NOW: read from storage once, then set by the checkbox. It seeds every NEW chart
 * (`applyConfig`'s `fresh`) and is kept apart from the checkbox, which shows the chart in front of the user (a loaded
 * chart's own `render`). Not re-read from storage, which may be blocked.
 */
let picturePref = rememberedPicturePref();

/** The "insert as picture" default a NEW chart is seeded from. */
export const newChartPicturePref = (): boolean => picturePref;

/** Record the checkbox's current state as the default for the next new chart. */
export function setNewChartPicturePref(on: boolean): void {
  picturePref = on;
}

export const state: AppState = {
  ...stateFromConfig(sampleConfig("stacked")),
  renderImage: picturePref,
  editTarget: null,
};

/** The fields of each series the sheet cannot carry, in the sheet's series order. */
function seriesMetaOf(data: ChartData): AppState["seriesMeta"] {
  const days = fractionalDays(data);
  const kept = !sheetSaysStacks(data);
  return data.series.map((s, i) => {
    const colors = Array.isArray(s.colors) ? s.colors : undefined;
    const stack = kept ? (s.stack ?? 0) : undefined;
    return s.type || s.pattern || colors || s.scenario || days[i] || kept
      ? { type: s.type, pattern: s.pattern, colors, scenario: s.scenario, stack, days: days[i] }
      : undefined;
  });
}

/** A number's text for a box, or "" for anything that is not a finite number (or the text of one). */
function finiteText(v: unknown): string {
  if (typeof v === "number") return Number.isFinite(v) ? String(v) : "";
  return typeof v === "string" && finiteNumber(v) !== undefined ? v : "";
}

/** A text field as the box shows it: text and numbers as themselves, anything else (an object) as nothing. */
function plainText(v: unknown): string {
  return typeof v === "string" ? v : typeof v === "number" && Number.isFinite(v) ? String(v) : "";
}

function localeOf({ numberFormat }: ChartConfig): string | undefined {
  return typeof numberFormat?.locale === "string" ? numberFormat.locale : undefined;
}

/**
 * The data with its stacks as a sheet can give them: numbered from 0, which is what a row added later has, and a row that is no column
 * (a target, an error, a line) in the stack of the one above it, or it would seem to open another. The chart drawn is the same.
 */
function withStacksOfASheet(data: ChartData, kind: ChartKind): ChartData {
  if (data.series.every((s) => s.stack == null)) return data;
  const names = data.series.map((s) => (typeof s.name === "string" ? s.name : ""));
  const roles = carriedRowRoles(kind, names);
  // Only a combo draws a series as a line; on another kind the mark says nothing and the series is a column.
  const overlay = (s: Series) => kind === "combo" && (s.type === "line" || s.type === "marker");
  // With no line marked, the last series of a combo is it.
  const line = kind === "combo" && !data.series.some(overlay) ? data.series.length - 1 : -1;
  const stacks: number[] = [];
  data.series.forEach((s, i) => {
    const rider = s.stack == null && (roles[i] !== null || overlay(s) || i === line);
    stacks.push((rider ? stacks[i - 1] : s.stack) ?? 0);
  });
  const numbered = [...new Set(stacks)].sort((a, b) => a - b);
  return { ...data, series: data.series.map((s, i) => ({ ...s, stack: numbered.indexOf(stacks[i]) })) };
}

export function stateFromConfig(given: ChartConfig): Omit<AppState, "editTarget"> {
  const cfg = withReadIndices(given);
  // Cut first to what a chart holds (`clipChartData`: 256 series, 4096 categories), the same first series and
  // categories `dataToSheet` keeps. NOT to what the grid mounts: the pane keeps the whole sheet and the grid shows a
  // window of it (sheet-budget.ts), so Update and the export write the chart's data back whole.
  const read = withReadCells(clipChartData(cfg.data), cfg.kind, localeOf(cfg));
  const data = withStacksOfASheet(read, cfg.kind ?? "stacked");
  const sheet = dataToSheet(data);
  let opening = false;
  let waterfall = cfg.waterfall;
  if (cfg.kind === "waterfall") {
    // Show "e" tokens in the sheet where totals are computed.
    // Bounded: an out-of-range index would write past the row's end and leave a sparse row, which the grid renders
    // as a stray cell under no header. Such an index is dropped in silence.
    const cols = sheet.cells[0]?.length ?? 0;
    // The first series row, which is not always row 1: `dataToSheet` writes the "100%=" and "X extent" rows ahead of
    // every series when the data carries them, and a token written at row 1 would land in one of those and be read
    // as a blank.
    const firstSeries = 1 + (data.hundredPercent ? 1 : 0) + (data.xExtent ? 1 : 0);
    const opens = openingTotal(dataOnly({ ...cfg, data }));
    // The row an "e" goes in: the first of the data's own that has a number, and of those one with nothing in that
    // column, or the "e" would stand where a typed number was. A blank row above would gain a number, and with it a
    // legend entry the chart did not have; a "Target" row would lose the number in that cell.
    const rows = dataRows(data);
    const marks = sheet.cells[firstSeries + (rows.find((i) => hasNumber(data.series[i])) ?? rows[0] ?? 0)];
    for (const i of asArray<number>(cfg.waterfall?.totalIndices)) {
      if (!Number.isInteger(i) || i < 0 || i + 1 >= cols) continue;
      // The opening total sums nothing, so a value typed there is the opening level and an "e" would erase it: the
      // sheet keeps the value and the pane carries the mark (its index alone in `extras.waterfall.totalIndices`, see currentConfig).
      if (i === opens && (marks?.[i + 1] ?? "") !== "") {
        opening = true;
        continue;
      }
      const free = rows.find((r) => hasNumber(data.series[r]) && !data.series[r].values[i]);
      const row = free === undefined ? marks : sheet.cells[firstSeries + free];
      if (row) row[i + 1] = "e";
    }
    // The rest of the list lives in the sheet's "e" cells; only the opening column's mark is carried beside them.
    if (cfg.waterfall && typeof cfg.waterfall === "object" && !Array.isArray(cfg.waterfall)) {
      waterfall = { ...cfg.waterfall };
      if (opening) waterfall.totalIndices = [opens];
      else delete waterfall.totalIndices;
    }
  }
  // A pin the drawing leaves out is not one to show, or to write back.
  const scale = pinnedOnTable(cfg)
    ? undefined
    : (cfg.scale as (ChartConfig["scale"] & { autoMin?: number; autoMax?: number }) | undefined);
  return {
    // A config with no kind is drawn as a stacked column (`layoutColumns`): the pane shows, offers and exports it as one.
    kind: cfg.kind ?? "stacked",
    sheet,
    decorations: ingestDecorations(cfg.decorations),
    axisUnderDatamarks: false,
    horizontal: !!cfg.horizontal,
    title: plainText(cfg.title),
    // Same clamp as the engine: these fields are written back into a config, so a NaN would end up in a saved template.
    width: clampDim(cfg.width, DEFAULT_SIZE.width),
    height: clampDim(cfg.height, DEFAULT_SIZE.height),
    segmentOrder: cfg.segmentOrder ?? "sheet",
    scaleMin: finiteText(scale?.min),
    scaleMax: finiteText(scale?.max),
    scaleAutoMin: scale?.autoMin,
    scaleAutoMax: scale?.autoMax,
    // Written out: this is copied over the state, and another chart's held pin would stay in it.
    tablePin: undefined,
    // A partial break ({from: 100}) must not print "undefined"/"null" into the box.
    breakFrom: finiteText(cfg.axisBreak?.from),
    breakTo: finiteText(cfg.axisBreak?.to),
    decimals: plainText(authoredDecimalsCount(cfg.numberFormat?.decimals)) || "auto",
    suffix: plainText(cfg.numberFormat?.suffix),
    locale: localeOf(cfg) ?? "en-US",
    grouping: cfg.numberFormat?.grouping !== false,
    labelContent: labelContentList(cfg.decorations?.labelContent).join(","),
    paletteName: paletteNameFor(cfg.style?.palette),
    style: cfg.style ? { ...fewFields(cfg.style) } : undefined,
    seriesColors: data.series.map((s) => s.color),
    // `colors` only as a LIST: it is spliced per category when a column is added or removed, and a string there
    // would throw from `splice` after the grid had already spliced its cells.
    seriesMeta: seriesMetaOf(data),
    axisTitle: plainText(cfg.valueAxisTitle),
    logScale: !!cfg.logScale,
    renderImage: cfg.render === "image",
    footnote: plainText(cfg.footnote),
    pieExplode: asArray<number>(cfg.pie?.explode)
      .map((i) => i + 1)
      .join(","),
    extras: {
      boxplot: cfg.boxplot,
      heatmap: cfg.heatmap,
      map: cfg.map,
      combo: cfg.combo,
      gapWidth: cfg.gapWidth,
      overlap: cfg.overlap,
      multiples: cfg.multiples,
      scatter: cfg.scatter,
      radar: cfg.radar,
      gantt: cfg.gantt,
      butterfly: cfg.butterfly,
      tilemap: cfg.tilemap,
      otherBucket: cfg.otherBucket,
      pareto: cfg.pareto,
      categorySort: cfg.categorySort,
      secondaryAxis: cfg.secondaryAxis,
      labelOffsets: cfg.labelOffsets,
      pie: cfg.pie,
      waterfall,
      numberFormat: cfg.numberFormat,
      labels: cfg.labels,
    },
  };
}

/**
 * Corporate style file: persisted defaults merged into every chart. The same shape the DECK carries, so the pane's
 * exported file, the browser's copy and the deck's part are one format.
 */
export type StyleFile = DeckStyle;

/** What the palette box says of a chart in colours of its own (`state.style.palette`). */
export const OWN_PALETTE = "Custom";

/** The browser-storage key for the corporate style file (the pre-rename key is read through as a fallback). */
export const STYLE_KEY = "ssf-charts-style";

/**
 * The style inputs the pane merges into every chart, held as ONE object because three modules write them and an
 * imported `let` cannot be assigned from outside its module.
 *
 * - `file`: the corporate style file, read once from the browser's storage. A corrupted copy starts fresh.
 * - `deck`: the style THIS DECK carries, read once on load from its custom XML part. `file` follows the browser;
 *   this follows the presentation.
 * - `prefer`: which of the two is in force. The deck by default; importing a style in the pane flips it to "mine"
 *   for the session and "Use deck style" flips it back. The reasoning is in `resolveStyleFile`.
 * - `theme`: deck theme accents loaded via "Use deck theme" (session-scoped).
 */
export const styleSources: {
  file: StyleFile;
  deck: DeckStyle | null;
  prefer: StylePreference;
  theme: string[] | null;
} = { file: {}, deck: null, prefer: "deck", theme: null };
try {
  const stored: unknown = JSON.parse(
    localStorage.getItem(STYLE_KEY) ?? localStorage.getItem("powerchart-style") ?? "{}",
  );
  // A style is one object: stored text, a list or a number would be spread into every chart, key by index.
  // Repaired the way the engine reads a style (`repairStoredStyle`), not judged like an import: an older build stored
  // what it was given.
  if (stored && typeof stored === "object" && !Array.isArray(stored))
    styleSources.file = repairStoredStyle(stored as Record<string, unknown>) as StyleFile;
} catch {
  /* corrupted style file — start fresh */
}

/** The style in force right now: the deck's or the browser's, per `styleSources.prefer`. */
export function styleInForce(): StyleFile {
  return resolveStyleFile(styleSources.deck, styleSources.file, styleSources.prefer).style;
}

/** The palette the box in the pane stands on, or undefined where it leaves the colours to the chart and the style in force. */
export function pickedPalette(): string[] | undefined {
  if (state.paletteName === "Theme") return styleSources.theme ?? undefined;
  return ["Default", OWN_PALETTE].includes(state.paletteName) ? undefined : namedPalette(state.paletteName);
}

/** A chart under the style in force: what its own style says wins. */
export function underStyleInForce<T extends ChartConfig>(cfg: T, inForce = styleInForce()): T {
  const style = { ...inForce, ...cfg.style };
  return Object.keys(style).length ? { ...cfg, style } : cfg;
}

/** Style-file defaults + the palette preset chosen in the pane. */
export function mergedStyle(): ChartConfig["style"] {
  // The loaded chart's own style beats the corporate defaults; an explicit
  // palette pick beats both.
  const style = {
    ...styleInForce(),
    ...state.style,
  } as NonNullable<ChartConfig["style"]>;
  const picked = pickedPalette();
  if (picked) style.palette = picked;
  return Object.keys(style).length ? style : undefined;
}

/**
 * A palette by name, or the default. `PALETTES[name]` alone reaches Object.prototype, and the name may come from a
 * template or an imported style file (user JSON): `PALETTES["constructor"]` is a function, so a `??` fallback would
 * not fire.
 */
function namedPalette(name: string): string[] {
  return Object.prototype.hasOwnProperty.call(PALETTES, name)
    ? PALETTES[name as keyof typeof PALETTES]
    : PALETTES.Default;
}

/**
 * Whatever arrived where an array belongs, as an array. The pane's ingest boundary must accept every config the
 * engine draws, hand-written JSON included, and the pane writes it on to every export, template and shape tag.
 */
export function asArray<T>(v: unknown): T[] {
  return Array.isArray(v) ? (v as T[]) : [];
}

/**
 * `decorations.labelContent` as the engine reads it: a list, where a bare string is a list of one (`segmentLabel`
 * accepts `"value"` for `["value"]` on purpose). `asArray` alone would turn the string into `[]`, and the next Update
 * would push the kind's default labels onto a slide that had not asked for them. An empty list is NOT repaired here:
 * `currentConfig` carries it.
 */
function labelContentList(v: unknown): string[] {
  return typeof v === "string" ? [v] : asArray<string>(v);
}

/**
 * The entries of a list of OBJECTS that something can actually read: non-null objects, in order, or nothing when `v`
 * is not an array. The pane's reading of `decorations.valueLines`; the engine's own (`cleanDecorations` in
 * `core/chart.ts`) is private to it, so the two rules are kept in step by hand.
 */
function objectList<T>(v: unknown): T[] {
  return Array.isArray(v) ? (v.filter((e) => !!e && typeof e === "object" && !Array.isArray(e)) as T[]) : [];
}

/**
 * `decorations` as the pane keeps it: a copy, with `valueLines` repaired the way the engine repairs it
 * (`cleanDecorations`). The engine draws `"valueLines": "mean"` as no lines; kept raw, it would make `renderOptions`
 * throw and leave a half-loaded pane. An entry that is not an object is dropped, a list with none left is dropped,
 * and a list that was fine is left as it was.
 */
function ingestDecorations(raw: Partial<Decorations> | undefined): Partial<Decorations> {
  const out = { ...raw };
  const lines: unknown = out.valueLines;
  if (lines !== undefined) {
    const kept = objectList<ValueLine>(lines);
    if (!(Array.isArray(lines) && kept.length === lines.length)) {
      if (kept.length) out.valueLines = kept;
      else delete out.valueLines;
    }
  }
  return out;
}

/** The value lines a decorations object describes: `valueLines`, else the legacy single `valueLine` as a list of one. */
export function valueLinesOf(d: Partial<Decorations>): ValueLine[] {
  return objectList<ValueLine>(d.valueLines ?? (d.valueLine ? [d.valueLine] : []));
}

/** The preset name for a palette: "Default" for none, `OWN_PALETTE` for one that is no preset. */
function paletteNameFor(palette?: string[]): string {
  const list = asArray<string>(palette);
  if (!list.length) return "Default";
  return Object.entries(PALETTES).find(([, p]) => p.join() === list.join())?.[0] ?? OWN_PALETTE;
}

/** The series of a waterfall that are its data, by index: not a target or an error row. */
function dataRows(data: ChartData): number[] {
  const roles = carriedRowRoles(
    "waterfall",
    data.series.map((s) => labelText(s.name)),
  );
  return data.series.map((_, i) => i).filter((i) => roles[i] === null);
}

/**
 * A waterfall's chart without its "Target", "Error" and "Band" rows, as `buildChart` hands it to the waterfall's own
 * arithmetic: whatever the pane asks that arithmetic goes through here, or a target is added into a total.
 */
function dataOnly(cfg: ChartConfig): ChartConfig {
  return { ...cfg, data: { ...cfg.data, series: dataRows(cfg.data).map((i) => cfg.data.series[i]) } };
}

const hasNumber = (s: Series): boolean => s.values.some((v) => v != null);

/**
 * The waterfall's totals: the sheet's "e" cells, and the first column when the pane carries its mark
 * (`extras.waterfall.totalIndices` holds `0`) and the cell still has a value. That column sums nothing, so its value
 * is the opening level and cannot be an "e"; the mark stays with the column (`index-shift`) and is idle while the cell is blank.
 */
function withOpeningTotal(totals: Set<number>, data: ChartData): number[] {
  const out = [...totals];
  const mark = asArray<number>(state.extras.waterfall?.totalIndices)[0];
  // Idle while no row of the data has a value there, whichever row that is.
  const typed = dataRows(data).some((i) => data.series[i].values[mark] != null);
  if (mark === undefined || totals.has(mark) || !typed) return out;
  const all = [...out, mark].sort((a, b) => a - b);
  const opens = openingTotal(
    dataOnly({
      ...state.extras,
      data,
      waterfall: { ...state.extras.waterfall, totalIndices: all },
    } as ChartConfig),
  );
  return opens === mark ? all : out;
}

export function currentConfig(): ChartConfig {
  const { data, totals } = sheetData(state.sheet, state.kind === "waterfall");
  const size = { width: state.width, height: state.height };
  const [min, max] = [finiteNumber(state.scaleMin), finiteNumber(state.scaleMax)];
  const [bFrom, bTo] = [finiteNumber(state.breakFrom), finiteNumber(state.breakTo)];
  const axisBreak = bFrom !== undefined && bTo !== undefined && bTo > bFrom ? { from: bFrom, to: bTo } : undefined;
  data.series.forEach((s, i) => {
    const c = state.seriesColors[i];
    if (c) s.color = c;
    // Re-attach the fields the datasheet can't carry so an imported chart survives the sheet round-trip.
    const m = state.seriesMeta[i];
    if (m) {
      if (m.type) s.type = m.type;
      if (m.pattern) s.pattern = m.pattern;
      if (m.colors) s.colors = m.colors;
      if (m.scenario) s.scenario = m.scenario;
      // Blank rows in the sheet are the person's own word on the stacks, and stand over what the chart came with.
      if (m.stack !== undefined && s.stack === undefined) s.stack = m.stack;
    }
  });
  restoreFractionalDays(data, state.sheet, state.seriesMeta);
  // An EMPTY list is a statement ("no label parts"), where `undefined` is "the kind's default", and the string
  // `state.labelContent` cannot say it: "" already means the default. The loaded list stays on `decorations` and is
  // carried back out until the select is touched.
  const noLabelParts = Array.isArray(state.decorations.labelContent) && state.decorations.labelContent.length === 0;
  const labelParts = state.labelContent
    ? (state.labelContent.split(",") as NonNullable<Decorations["labelContent"]>)
    : noLabelParts
      ? []
      : undefined;
  const explode = state.pieExplode
    .split(EXPLODE_SEPARATORS)
    .map((v) => (finiteNumber(v) ?? NaN) - 1)
    .filter((v) => Number.isInteger(v) && v >= 0);
  // pie / waterfall / numberFormat are half pane-driven, half carried in extras: merged, so the pane wins its own
  // fields (explode, total "e" tokens, decimals/suffix/locale/grouping) and the rest of an imported chart survives.
  const pieBase = { ...(state.extras.pie ?? {}) };
  delete pieBase.explode;
  const pie =
    explode.length || Object.keys(pieBase).length ? { ...pieBase, ...(explode.length ? { explode } : {}) } : undefined;
  const numberFormat: ChartConfig["numberFormat"] =
    state.decimals !== "auto" ||
    state.suffix ||
    state.locale !== "en-US" ||
    !state.grouping ||
    state.extras.numberFormat
      ? {
          ...(state.extras.numberFormat ?? {}),
          decimals: state.decimals === "auto" ? "auto" : Number(state.decimals),
          suffix: state.suffix || undefined,
          locale: state.locale !== "en-US" ? state.locale : undefined,
          // Written only when OFF, like `render: "image"`, so a chart nobody touched exports byte-identically. Over
          // the spread above, so ticking the box again also clears a loaded `false`.
          grouping: state.grouping ? undefined : false,
        }
      : undefined;
  // The engine's one injected word ("Other"); pass a localized override only when
  // a non-English pane is active, so English configs stay byte-identical.
  const otherLabel = t("Other");
  const labels =
    otherLabel !== "Other" || state.extras.labels
      ? { ...state.extras.labels, ...(otherLabel !== "Other" ? { other: otherLabel } : {}) }
      : undefined;
  return {
    kind: state.kind,
    data,
    ...state.extras,
    labels,
    horizontal: state.horizontal || undefined,
    footnote: state.footnote || undefined,
    pie,
    valueAxisTitle: state.axisTitle || undefined,
    logScale: state.logScale || undefined,
    // Omitted rather than "shapes": the engine treats undefined as shapes, and spelling out the default would add
    // noise to every exported config.
    render: state.renderImage ? "image" : undefined,
    style: mergedStyle(),
    ...size,
    title: state.title || undefined,
    decorations: { ...state.decorations, labelContent: labelParts },
    // Only the WATERFALL kind owns this field, because only its grid encodes the totals (the sheet's "e" tokens,
    // seeded only for that kind). For any other kind it is carried as it came: `combo` with `combo.columns:
    // "waterfall"` reads it.
    waterfall:
      state.kind === "waterfall"
        ? { ...(state.extras.waterfall ?? {}), totalIndices: withOpeningTotal(totals, data) }
        : state.extras.waterfall,
    segmentOrder: state.segmentOrder === "sheet" ? undefined : state.segmentOrder,
    axisBreak,
    scale:
      (min != null && Number.isFinite(min)) || (max != null && Number.isFinite(max))
        ? {
            min: Number.isFinite(min!) ? min : undefined,
            max: Number.isFinite(max!) ? max : undefined,
            // Still the minimum Same scale wrote: not one the user has set.
            ...(min === state.scaleAutoMin ? { autoMin: min } : {}),
            // And the maximum, the same way.
            ...(max !== undefined && max === state.scaleAutoMax ? { autoMax: max } : {}),
          }
        : undefined,
    numberFormat,
  };
}

/**
 * The datasheet as the TABLE element prints it: every cell as typed, except the two kinds the chart COMPUTES: a
 * formula cell is printed as its value, and a waterfall's total cell ("e") as the bar's value.
 *
 * A pass over the cells rather than `sheetToData`, because a table cell is TEXT: `[up] +14%`, a label or a year must
 * reach `buildTableScene` as typed for its effect tokens to be read.
 * A formula the evaluator cannot read stays as typed: a cell that silently vanished would hide the typo. Row names
 * and the header are never evaluated.
 * The "100%=" and "X extent" rows and the blank stack separators still go in as cells: they are ordinary rows in a table.
 * Numbers are printed the way the chart prints them (its decimals, locale and grouping, through `formatNumber`),
 * without the suffix or forced sign.
 */
export function tableCells(): string[][] {
  const { cells } = state.sheet;
  const cfg = currentConfig();
  const fmt = {
    decimals: cfg.numberFormat?.decimals ?? "auto",
    locale: cfg.numberFormat?.locale,
    grouping: cfg.numberFormat?.grouping,
  };
  const bars = state.kind === "waterfall" ? waterfallChain(dataOnly(cfg)) : [];
  const formula = formulaReader(cells);
  return cells.map((row, r) =>
    row.map((raw, c) => {
      if (r === 0 || c === 0) return raw;
      const text = (raw ?? "").trim();
      const bar = bars[c - 1];
      if (bar?.isTotal && isTotalToken(text)) return formatNumber(bar.value, fmt);
      if (text.startsWith("=") && text.length > 1) {
        const v = formula(text.slice(1));
        if (v != null && Number.isFinite(v)) return formatNumber(v, fmt);
      }
      return raw;
    }),
  );
}

/** One entry of `decorations.valueLines`. */
export type ValueLine = NonNullable<Decorations["valueLines"]>[number];

/** Two edit targets name the same chart. BOTH halves are the identity: shape ids are per slide on a real host (Duplicate Slide keeps every one), so a shape id alone names a chart only within one slide. */
export function sameChart(a: EditTarget | null | undefined, b: EditTarget | null | undefined): boolean {
  return !!a && !!b && a.slideId === b.slideId && a.shapeId === b.shapeId;
}
