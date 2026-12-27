import { clampDim, DEFAULT_SIZE, pinnedOnTable } from "../core/chart";
import { fewFields } from "../core/config-parts";
import { PALETTES } from "../core/style";
import type { ChartConfig, ChartData, ChartKind, Decorations, Series } from "../core/types";
import { resolveStyleFile, type DeckStyle, type StylePreference } from "../core/deck-style";
import { sampleConfig } from "../core/samples";
import type { EditTarget } from "../render/powerpoint";
import { formatNumber } from "../core/format";
import { isTotalToken, waterfallChain } from "../core/layout/waterfall";
import { t } from "./i18n";
import { repairStoredStyle } from "./style-check";
import { contiguousStacks, dataToSheet, fractionalDays, restoreFractionalDays, type SheetModel } from "./sheet-model";
import { formulaReader } from "./sheet-formula";
import { clipChartData } from "./sheet-budget";
import { sheetData } from "./sheet-data-memo";

/**
 * The pane's state, and the two translations between it and a `ChartConfig`.
 *
 * Everything the user has set up in the pane — the sheet, the options, the loaded
 * chart's identity — lives in the ONE `state` object below. `stateFromConfig`
 * fills it from a config (load, template, JSON); `currentConfig` reads it back
 * into one (preview, insert, export). Nothing in here touches the DOM, which is
 * why it can sit under every other pane module without an import cycle.
 */

export interface AppState {
  kind: ChartKind;
  sheet: SheetModel;
  decorations: Partial<Decorations>;
  /**
   * Whether `decorations.valueAxis` was a plain `true` before "Datamark axis"
   * replaced it. Two boxes write one three-valued field (false, true, "datamarks"),
   * and unticking the datamark box wrote `false` whatever it had been, so the
   * built-in Line and Area samples lost their axis to a tick and an untick. Not
   * part of a chart: it is per loaded chart and starts false with each one.
   */
  axisUnderDatamarks: boolean;
  horizontal: boolean;
  title: string;
  /**
   * Frame size in points. The single source of truth — the size inputs write
   * here and currentConfig() reads here. It used to be read straight off the DOM
   * inputs while every other field lived in state, and that split silently
   * resized loaded charts to the previous chart's dimensions.
   */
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
  /**
   * `numberFormat.grouping`, ticked unless the chart says `false`. The same read
   * the engine makes (`!== false`), so a hand-written `"no"` is a ticked box over
   * a chart that groups, and the box never describes a chart other than the one
   * in front of the user.
   */
  grouping: boolean;
  labelContent: string; // comma-joined parts, "" = default
  paletteName: string;
  /**
   * Style carried in from a loaded chart — fonts, negative/neutral, and a
   * palette matching no preset. Overrides the corporate style file's defaults;
   * `paletteName` still wins over `style.palette` once the user picks one.
   */
  style?: NonNullable<ChartConfig["style"]>;
  /** Per-series color overrides, by ROW INDEX (see seriesMeta). */
  seriesColors: (string | undefined)[];
  /**
   * Series fields the datasheet can't carry (combo `type`, hatch `pattern`,
   * per-point `colors`). The pane rebuilds ChartConfig from the sheet on every
   * preview/insert — without this these fields would be silently dropped from an
   * imported chart and destroyed on re-save.
   *
   * Indexed by ROW, not by series NAME: renaming a series in the datasheet is the
   * sheet's core edit, and a name key meant the rename found no entry, so the
   * overlay line collapsed back into a column and lost its colour/pattern/
   * scenario. (Two series sharing a name collapsed onto one entry for the same
   * reason.) The row index is what the datasheet actually preserves.
   */
  seriesMeta: (
    | (Pick<Series, "type" | "pattern" | "colors" | "scenario"> & {
        /**
         * The fractional epoch days of a Gantt date row, by CATEGORY (null where the
         * day is whole): the grid shows each as its ISO day and reads it back
         * floored, so they are kept here and given back to a cell that still shows
         * that day. Spliced with the columns, like `colors`. See `fractionalDays`.
         */
        days?: (number | null)[];
        /**
         * A waterfall's opening-total mark, parked on the series that was its first category when the sheet was
         * transposed (a transposed sheet has none), for the next transpose to give back. See `transposeSideChannels`.
         */
        opening?: boolean;
        /**
         * What a ⇄ Transpose parked here: the series-level colour, type, pattern and
         * scenario of the series that are now categories, by CATEGORY, for the next
         * transpose to give back. Spliced with the columns, like `colors`. See
         * `transposeSideChannels`.
         */
        carry?: ({
          color?: string;
          type?: Series["type"];
          pattern?: Series["pattern"];
          scenario?: Series["scenario"];
        } | null)[];
      })
    | undefined
  )[];
  axisTitle: string;
  logScale: boolean;
  /** `render: "image"` — insert one raster picture instead of native shapes.
   *  Owns the key outright now that #render-image exists, so it leaves `extras`. */
  renderImage: boolean;
  /** Footnote / source line ("Kilde: …"). */
  footnote: string;
  /** Comma-separated slice indices to explode (pie/doughnut), 1-based in the UI. */
  pieExplode: string;
  /**
   * Kind-specific / advanced config that has no pane control, preserved verbatim
   * across a load→edit→export (and the shape-tag re-save). Without this, importing
   * an authored chart and re-saving it silently strips these shipped features.
   * pie / waterfall / numberFormat are carried here too but MERGED with their
   * pane-driven parts (explode, total "e" tokens, decimals/suffix/locale) in
   * currentConfig, so the control still wins for the fields it owns.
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
 * Whether NEW charts default to a picture — the standing half of the choice.
 *
 * `Insert as picture` has always existed as a per-chart tick, and it still is
 * one: loading a chart that went in as a picture shows it ticked, because that
 * is a fact about that chart rather than a preference. What was missing was
 * anywhere to say "I always want this", so the box reset on every new chart and
 * anyone who wanted pictures had to remember, every time.
 *
 * A DEFAULT, NOT AN OVERRIDE, and that distinction is the design. It seeds a new
 * chart's state and nothing else: open an existing chart and that chart's own
 * `render` still wins, because otherwise the preference would silently rewrite
 * work already sitting on a slide.
 *
 * Default OFF, because a picture is not editable in PowerPoint and a preference
 * that quietly turns every chart into a flat image is not one to acquire by
 * accident.
 *
 * DECLARED HERE, ABOVE ITS FIRST USE, and not down with the other storage keys.
 * `rememberedPicturePref` runs at module init while building `state`; a `const`
 * defined 2,400 lines lower is in its temporal dead zone at that moment, and the
 * `catch` below would have swallowed the ReferenceError and returned `false`
 * every time — a preference that silently never loaded, which is worse than one
 * that never existed.
 */
export const PICTURE_PREF_KEY = "ssf-charts-render-image";

/** What a list of exploded slices may be separated by: a comma, a semicolon or spaces (`1, 3`, `1;3`, `1 3`). */
export const EXPLODE_SEPARATORS = /[,;\s]+/;

/**
 * The remembered "insert as picture" default, for a NEW chart only.
 *
 * Read here rather than inside `stateFromConfig`, and that placement is the
 * whole point: `stateFromConfig` also runs when a chart is LOADED off a slide or
 * out of a JSON config, and seeding the preference there would silently rewrite
 * an existing shapes chart into a picture the moment its owner opened it.
 *
 * Storage can throw outright — a private window, or a browser set to block site
 * data — and the pane must open regardless. An unreadable preference is simply
 * the default, which is off.
 */
function rememberedPicturePref(): boolean {
  try {
    return localStorage.getItem(PICTURE_PREF_KEY) === "1";
  } catch {
    return false;
  }
}

/**
 * The preference as the pane holds it NOW: read from storage once, here, and set
 * by the checkbox from then on.
 *
 * It is what every NEW chart is seeded from (`applyConfig`'s `fresh`), and kept
 * apart from the checkbox on purpose. The box shows the chart in front of the
 * user — a chart loaded off a slide shows that chart's own `render` — so reading
 * the preference back from it would hand the next new chart whatever the last
 * LOADED one happened to be. And it is not re-read from storage, which may be
 * blocked: a tick the pane could not store would then be forgotten on the very
 * next chart type.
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
  return data.series.map((s, i) => {
    const colors = Array.isArray(s.colors) ? s.colors : undefined;
    return s.type || s.pattern || colors || s.scenario || days[i]
      ? { type: s.type, pattern: s.pattern, colors, scenario: s.scenario, days: days[i] }
      : undefined;
  });
}

/** A number's text for a box, or "" for anything that is not a finite number (or the text of one). */
function finiteText(v: unknown): string {
  if (typeof v === "number") return Number.isFinite(v) ? String(v) : "";
  return typeof v === "string" && v.trim() !== "" && Number.isFinite(Number(v)) ? v : "";
}

/** A text field as the box shows it: text and numbers as themselves, anything else (an object) as nothing. */
function plainText(v: unknown): string {
  return typeof v === "string" ? v : typeof v === "number" && Number.isFinite(v) ? String(v) : "";
}

export function stateFromConfig(cfg: ChartConfig): Omit<AppState, "editTarget"> {
  // ONE ordering for the sheet and for the two positional side-channels below.
  // `dataToSheet` regroups a non-contiguous stack so the grid can express it at
  // all; deriving `seriesColors`/`seriesMeta` from the ORIGINAL order would put
  // them out of step with the rows the user sees, which is the same class of
  // bug the undo history had.
  //
  // CUT FIRST, to what a chart holds (`clipChartData`: 256 series, 4096 categories), the same first series and
  // categories `dataToSheet` keeps, so the two side-channels stay in step with the rows the sheet holds. NOT to
  // what the grid mounts: the pane keeps the whole sheet and the grid shows a window of it (sheet-budget.ts), so
  // Update and the export write the chart's data back whole.
  const data = contiguousStacks(clipChartData(cfg.data));
  const sheet = dataToSheet(data);
  let opening = false;
  let waterfall = cfg.waterfall;
  if (cfg.kind === "waterfall") {
    // Show "e" tokens in the sheet where totals are computed.
    // Bounded as well as coerced. The write had no bound on `i`, so an
    // out-of-range index wrote past the row's end and left `cells[1]` SPARSE —
    // `mountDatasheet`'s `row.forEach` skips holes, so the grid rendered one
    // stray cell under no column header while every other row was short. The
    // index is also dropped in silence, which is the honest outcome for an
    // index naming a category that is not there.
    const cols = sheet.cells[0]?.length ?? 0;
    // THE FIRST SERIES ROW, which is not always row 1. `dataToSheet` writes the
    // "100%=" row and then the "X extent" row ahead of every series whenever the
    // data carries them, so a token written at a fixed row 1 landed in one of
    // those: `sheetToData` reads that row without the totals set, took the "e"
    // for a blank, and exported `totalIndices: []` — the closing total bar and
    // its label gone from a chart that had drawn them a moment before. A
    // "100%=" row on a waterfall is inert to the engine (nothing in the waterfall
    // layouts reads it), which is why it takes a paste from elsewhere to meet it.
    const firstSeries = 1 + (data.hundredPercent ? 1 : 0) + (data.xExtent ? 1 : 0);
    for (const i of asArray<number>(cfg.waterfall?.totalIndices)) {
      if (!Number.isInteger(i) || i < 0 || i + 1 >= cols) continue;
      // The first column sums nothing, so a value typed there is the opening level and an "e" would erase it:
      // the sheet keeps the value and the pane carries the mark (`extras.waterfall.totalIndices: [0]`, see currentConfig).
      if (i === 0 && (sheet.cells[firstSeries]?.[1] ?? "") !== "") {
        opening = true;
        continue;
      }
      if (sheet.cells[firstSeries]) sheet.cells[firstSeries][i + 1] = "e";
    }
    // The rest of the list lives in the sheet's "e" cells; only the first column's mark is carried beside them.
    if (cfg.waterfall && typeof cfg.waterfall === "object" && !Array.isArray(cfg.waterfall)) {
      waterfall = { ...cfg.waterfall };
      if (opening) waterfall.totalIndices = [0];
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
    // Same clamp as the engine — the state these fields hold is written back
    // into a config, so a NaN here becomes a NaN in the user's saved template.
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
    decimals: cfg.numberFormat?.decimals != null ? String(cfg.numberFormat.decimals) : "auto",
    suffix: plainText(cfg.numberFormat?.suffix),
    locale: typeof cfg.numberFormat?.locale === "string" ? cfg.numberFormat.locale : "en-US",
    grouping: cfg.numberFormat?.grouping !== false,
    labelContent: labelContentList(cfg.decorations?.labelContent).join(","),
    paletteName: paletteNameFor(cfg.style?.palette),
    style: cfg.style ? { ...fewFields(cfg.style) } : undefined,
    seriesColors: data.series.map((s) => s.color),
    // `colors` only as a LIST: it is spliced per category when a column is
    // added or removed, and a string there (`"colors": "#ff0000"`, a slip for
    // `color`) threw from `splice` after the grid had already spliced its
    // cells, leaving a category the grid did not show.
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
 * Corporate style file: persisted defaults merged into every chart.
 *
 * The same shape the DECK carries, deliberately — the pane's exported style
 * file, the browser's copy and the deck's part are one format, so a user can
 * paste between them and a second spelling cannot drift from the first.
 */
export type StyleFile = DeckStyle;

/** The browser-storage key for the corporate style file (the pre-rename key is read through as a fallback). */
export const STYLE_KEY = "ssf-charts-style";

/**
 * The style inputs the pane merges into every chart, held as ONE object because
 * three modules write them (the style buttons, the deck read at boot, the
 * "Use deck theme" button) and an imported `let` cannot be assigned from outside
 * its module.
 *
 * - `file`: the corporate style file — persisted defaults merged into every
 *   chart, read once from the browser's storage. The same shape the DECK carries,
 *   deliberately: the pane's exported style file, the browser's copy and the
 *   deck's part are one format, so a user can paste between them and a second
 *   spelling cannot drift from the first. A corrupted copy starts fresh.
 * - `deck`: the style THIS DECK carries, read once on load from its custom XML
 *   part. `file` follows the browser; this follows the presentation. A deck sent
 *   to a colleague used to arrive with no style at all, so their charts drew with
 *   their defaults and every chart they added drifted further — the sharing gap
 *   `src/core/deck-style.ts` exists to close.
 * - `prefer`: which of the two is in force. The deck by default, and the pane
 *   says so. Importing a style in the pane is an explicit act, so it flips this
 *   to "mine" for the session; "Use deck style" flips it back. The reasoning
 *   behind the default is in `resolveStyleFile`, which is where the decision
 *   belongs.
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
  // REPAIRED THE WAY THE ENGINE READS A STYLE (`repairStoredStyle`, style-check.ts), not judged like an import: an older build stored what it was given,
  // and a 200,000-colour palette or a font size of 1e9 read back here would reach every chart's config and its tag.
  if (stored && typeof stored === "object" && !Array.isArray(stored))
    styleSources.file = repairStoredStyle(stored as Record<string, unknown>) as StyleFile;
} catch {
  /* corrupted style file — start fresh */
}

/** The style in force right now: the deck's or the browser's, per `styleSources.prefer`. */
export function styleInForce(): StyleFile {
  return resolveStyleFile(styleSources.deck, styleSources.file, styleSources.prefer).style;
}

/** Style-file defaults + the palette preset chosen in the pane. */
export function mergedStyle(): ChartConfig["style"] {
  // The loaded chart's own style beats the corporate defaults; an explicit
  // palette pick beats both.
  const style = {
    ...styleInForce(),
    ...state.style,
  } as NonNullable<ChartConfig["style"]>;
  if (state.paletteName === "Theme" && styleSources.theme) style.palette = styleSources.theme;
  else if (state.paletteName !== "Default") style.palette = namedPalette(state.paletteName);
  return Object.keys(style).length ? style : undefined;
}

/**
 * A palette by name, or the default.
 *
 * `PALETTES[name]` alone reaches Object.prototype — and the name is not always
 * one of the dropdown's options: a template or an imported style file supplies
 * it, and both are user JSON. `PALETTES["constructor"]` is a function, so the
 * `??` fallback does not fire, and every colour lookup then indexes a function
 * by number and gets `undefined`.
 */
export function namedPalette(name: string): string[] {
  return Object.prototype.hasOwnProperty.call(PALETTES, name)
    ? PALETTES[name as keyof typeof PALETTES]
    : PALETTES.Default;
}

/**
 * Whatever arrived where an array belongs, as an array.
 *
 * `stateFromConfig` is the pane's ingest boundary and it trusted its own types.
 * The engine does not — `test/chart-hostile-input.test.ts` pins that
 * `{ palette: "red" }` renders fine everywhere — so a config that draws
 * correctly in the preview, in the deck and in the skill's .pptx could not be
 * OPENED in the pane that has to edit it. The JSON box reported the user's
 * perfectly valid JSON as "Invalid JSON: palette.join is not a function",
 * sending them to hunt a syntax error that is not there, and through the
 * template picker and "Edit selected chart" the same throw is uncaught and
 * silent — no message at all.
 *
 * The pane WRITES these configs, which is what makes it more than a hostile-
 * input case: `style-import` accepts a colleague's style file with no shape
 * check and persists it to localStorage, after which every export, every saved
 * template and every POWERCHART_CONFIG shape tag carries it.
 */
export function asArray<T>(v: unknown): T[] {
  return Array.isArray(v) ? (v as T[]) : [];
}

/**
 * `decorations.labelContent` as the engine reads it: a list, where a bare
 * string is a list of one.
 *
 * `segmentLabel` accepts `"value"` for `["value"]` on purpose — "an easy thing to
 * write by hand or to generate" — and the skill's callers do write it. The
 * ingest boundary coerced every array field with `asArray` (1fc21b9, to stop
 * `palette.join is not a function`), which answers `[]` for anything that is not
 * an array, so the same config the engine
 * draws with value labels opened in the pane as "Default", and the next Update
 * pushed the kind's default labels onto a slide that had not asked for them.
 * An empty list is NOT repaired here: `currentConfig` carries it, see there.
 */
function labelContentList(v: unknown): string[] {
  return typeof v === "string" ? [v] : asArray<string>(v);
}

/**
 * The entries of a list of OBJECTS that something can actually read: non-null
 * objects, in order, or nothing at all when `v` is not an array. The pane's
 * reading of `decorations.valueLines` — the engine's own (`cleanDecorations` in
 * `core/chart.ts`) is private to it, so the two rules are kept in step by hand.
 */
function objectList<T>(v: unknown): T[] {
  return Array.isArray(v) ? (v.filter((e) => !!e && typeof e === "object" && !Array.isArray(e)) as T[]) : [];
}

/**
 * `decorations` as the pane keeps it: a copy, with `valueLines` repaired the way
 * the engine repairs it.
 *
 * The engine draws `"valueLines": "mean"` — the obvious guess for anyone writing
 * the JSON by hand, since the pane's checkbox is labelled "mean" — by not drawing
 * the lines at all (`cleanDecorations`, 117c0d5). This boundary kept the raw
 * value, so `renderOptions` threw `existing.some is not a function` on it (and
 * `Cannot read properties of null` on `[null]`): the new title and sheet were
 * already in place and the options panel, emptied first, stayed empty — a
 * half-loaded pane, on a config the preview next to it would have drawn. A saved
 * template, a share link, "Edit selected chart" on a skill-built deck, and the
 * JSON box all come through here. An entry that is not an object is dropped, a
 * list with none left is dropped, and a list that was fine is left as it was.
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

/**
 * The preset name for a palette, or "Default" when it matches none — including
 * a chart's own custom palette, which `state.style` carries instead.
 */
export function paletteNameFor(palette?: string[]): string {
  const list = asArray<string>(palette);
  if (!list.length) return "Default";
  return Object.entries(PALETTES).find(([, p]) => p.join() === list.join())?.[0] ?? "Default";
}

/**
 * The waterfall's totals: the sheet's "e" cells, and the first column when the pane carries its mark
 * (`extras.waterfall.totalIndices` holds `0`) and the cell still has a value. That column sums nothing, so its value
 * is the opening level and cannot be an "e"; the mark stays with the column (`index-shift`) and is idle while the cell is blank.
 */
function withOpeningTotal(totals: Set<number>, data: ChartData): number[] {
  const out = [...totals];
  if (
    !totals.has(0) &&
    asArray<number>(state.extras.waterfall?.totalIndices).includes(0) &&
    data.series[0]?.values[0] != null
  )
    out.unshift(0);
  return out;
}

export function currentConfig(): ChartConfig {
  const { data, totals } = sheetData(state.sheet, state.kind === "waterfall");
  // Size is state now, not a DOM read — the inputs write state on edit.
  const size = { width: state.width, height: state.height };
  const min = state.scaleMin.trim() === "" ? undefined : Number(state.scaleMin);
  const max = state.scaleMax.trim() === "" ? undefined : Number(state.scaleMax);
  const bFrom = Number(state.breakFrom);
  const bTo = Number(state.breakTo);
  const axisBreak =
    state.breakFrom.trim() && state.breakTo.trim() && Number.isFinite(bFrom) && Number.isFinite(bTo) && bTo > bFrom
      ? { from: bFrom, to: bTo }
      : undefined;
  data.series.forEach((s, i) => {
    const c = state.seriesColors[i];
    if (c) s.color = c;
    // Re-attach the fields the datasheet can't carry (combo type, pattern,
    // per-point colors) so an imported chart survives the sheet round-trip.
    const m = state.seriesMeta[i];
    if (m) {
      if (m.type) s.type = m.type;
      if (m.pattern) s.pattern = m.pattern;
      if (m.colors) s.colors = m.colors;
      if (m.scenario) s.scenario = m.scenario;
    }
  });
  restoreFractionalDays(data, state.sheet, state.seriesMeta);
  // An EMPTY list is a statement — "no label parts" — where `undefined` is "the
  // kind's default", and the one string `state.labelContent` holds cannot say it:
  // "" already means the default. The loaded list stays on `decorations`, where
  // `stateFromConfig` left it, and is carried back out while the select has not
  // been touched; the select drops it the moment the user picks anything.
  const noLabelParts = Array.isArray(state.decorations.labelContent) && state.decorations.labelContent.length === 0;
  const labelParts = state.labelContent
    ? (state.labelContent.split(",") as NonNullable<Decorations["labelContent"]>)
    : noLabelParts
      ? []
      : undefined;
  const explode = state.pieExplode
    .split(EXPLODE_SEPARATORS)
    .map((v) => Number(v.trim()) - 1)
    .filter((v) => Number.isInteger(v) && v >= 0);
  // pie / waterfall / numberFormat are half pane-driven, half carried in extras:
  // the control owns explode / total "e" tokens / decimals+suffix+locale+grouping,
  // but an imported chart's semi, breakout, variableRadius, detailGroups,
  // spacerIndices and forceSign live only in extras and would be lost if the
  // control overwrote the whole object. Merge so the pane wins its own fields and
  // the rest survives.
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
          // Written only when OFF, like `render: "image"`: the default is spelled by
          // omission, so a chart nobody touched exports byte-identically. Over the
          // spread above, so ticking the box again also clears a loaded `false`.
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
    // Omitted rather than written as "shapes": the key is optional and the
    // engine treats undefined as shapes, so spelling out the default would add
    // noise to every exported config.
    render: state.renderImage ? "image" : undefined,
    style: mergedStyle(),
    ...size,
    title: state.title || undefined,
    decorations: { ...state.decorations, labelContent: labelParts },
    // Only the WATERFALL kind owns this field, because only its grid encodes the
    // totals: `sheetToData` fills `totals` from the sheet's "e" tokens, and those
    // are seeded only when `state.kind === "waterfall"`. Writing it
    // unconditionally therefore replaced the author's list with an EMPTY one for
    // every other kind — and `combo` with `combo.columns: "waterfall"` is a
    // documented recipe that reads it (`src/core/layout/column.ts` uses it for
    // the bridge's column bases). Slide 90 of the committed showcase is exactly
    // that chart, and opening it in the pane and re-inserting dropped its
    // closing total column and the label on it. It was the only one of the 123
    // showcase configs that did not round-trip through the pane.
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
 * The datasheet as the TABLE element prints it: every cell as typed, except the
 * two kinds the chart COMPUTES.
 *
 * "Table from datasheet" was handed `state.sheet.cells` — the raw input text —
 * and only `sheetToData` evaluates anything, so the two documented features that
 * meet in a totals row met badly: `=SUM(B2:B3)` went onto the slide as the
 * formula, where the chart beside it draws 40, and a waterfall's total cell
 * went on as a lone "e", where the chart draws 93. The "e" needs no typing at
 * all: `stateFromConfig` seeds it for every total, so the built-in EBITDA bridge
 * made a table whose closing cell read "e".
 *
 * The raw text has to stay the default, and that is why this is a pass over the
 * cells rather than `sheetToData`: a table cell is TEXT, and `[up] +14%`, a
 * label or a year must reach `buildTableScene` as typed for its effect tokens to
 * be read. `sheetToData` would turn all of those into blanks.
 *
 * A formula the evaluator cannot read stays as typed — the chart takes it for a
 * blank, but a table is the user's words, and a cell that silently vanished
 * would hide the typo that caused it. Row names and the header are never
 * evaluated, as in `sheetToData`.
 *
 * NOT DROPPED: the "100%=" and "X extent" rows and the blank stack separators
 * still go in as cells. They are chart annotations in a chart and ordinary rows
 * in a table. A plain "100%" row label is not one of them (only "100%=" is), and
 * is a perfectly good thing to label a row of text.
 *
 * Numbers are printed the way the chart prints them (its decimals, locale and
 * thousands separator, through the same `formatNumber`), without the suffix or
 * forced sign that the typed cells beside them do not carry.
 */
export function tableCells(): string[][] {
  const { cells } = state.sheet;
  const cfg = currentConfig();
  const fmt = {
    decimals: cfg.numberFormat?.decimals ?? "auto",
    locale: cfg.numberFormat?.locale,
    grouping: cfg.numberFormat?.grouping,
  };
  const bars = state.kind === "waterfall" ? waterfallChain(cfg) : [];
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
