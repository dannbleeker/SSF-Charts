import { buildChart, clampDim, DEFAULT_SIZE, valueExtent } from "../core/chart";
import { worthOwnSlide, offerSentence, insertOutcomeSentence } from "../core/insert-cost";
import { DEFAULT_DECOR, PALETTES } from "../core/style";
import type { ChartConfig, ChartData, ChartKind, Decorations, Series } from "../core/types";
import {
  resolveStyleFile,
  isEmptyStyle,
  normalizeDeckStyle,
  type DeckStyle,
  type StylePreference,
} from "../core/deck-style";
import { CHART_KINDS, sampleConfig } from "../core/samples";
import { sceneToSvg } from "../render/svg";
import {
  canInsertPicture,
  readInsertSelection,
  addSlideForChart,
  getSlideShapeBounds,
  insertAgendaSlides,
  insertSceneIntoSlide,
  isPowerPointHost,
  canInsertSlidesFromBase64,
  chartOnItsOwnSlideAsFile,
  OFFSCREEN_BATCH,
  replaceSlideWithDeck,
  slideHoldsOnlyChart,
  withSlideDeselected,
  wantsAutoPicture,
  marksThisHostWillDrop,
  listChartsInDeck,
  listChartsInSelection,
  scanIsComplete,
  scanGap,
  loadChartFromSelection,
  loadThemePalette,
  readDeckStyle,
  readDeckStyleWithReason,
  warmCustomXmlSurface,
  writeDeckStyle,
  updateChartInSlide,
  updateChartsInSlides,
  onLateSync,
  errorText,
  wreckageOf,
  deleteShapesById,
  requestStop,
  resetStop,
  isStopRequested,
  isStopped,
  slideSize,
  dropShapeSelection,
  type EditTarget,
  type InsertPhase,
  type UpdatedTargets,
  type UpdateWreckage,
} from "../render/powerpoint";
import { placeChart, type Placement } from "../core/placement";
import { buildAgendaScene } from "../core/agenda";
import type { Scene } from "../core/scene";
import { estimateOfficeShapes } from "../core/scene";
import { setTracing, trace } from "../core/trace";
import { buildDeckBase64 } from "../render/pptx-deck";
import { buildTableScene } from "../core/elements";
import { formatNumber, localeTag } from "../core/format";
import { isTotalToken, waterfallChain } from "../core/layout/waterfall";
// The Testing panel is NOT imported here — it is loaded on demand, and that is
// what keeps ~13,400 lines of harness out of every user's bundle. See the
// `import("./harness-ui")` in `wireInsert`.
import { lazy } from "../render/lazy";
import { localizePane, localizeTree, t } from "./i18n";
import { note, onStopRequested, setProgress, settledNotes, showStop, startElapsed, stopElapsed } from "./status";
import {
  contiguousStacks,
  dataToSheet,
  decimalMark,
  formulaReader,
  fractionalDays,
  mountDatasheet,
  restoreFractionalDays,
  seriesNamesOf,
  sheetToData,
  spellNumber,
  splitValueList,
  typedNumber,
  type SheetModel,
} from "./datasheet";
import { BUILTIN_TEMPLATES } from "./templates";
import { harveyScene, checkScene, flowScene, kpiScene, wireElementPreviews } from "./elements-ui";
import { agendaChapters, wireAgendaPreview } from "./agenda-ui";

interface AppState {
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
const PICTURE_PREF_KEY = "ssf-charts-render-image";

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

const state: AppState = {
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

function stateFromConfig(cfg: ChartConfig): Omit<AppState, "editTarget"> {
  // ONE ordering for the sheet and for the two positional side-channels below.
  // `dataToSheet` regroups a non-contiguous stack so the grid can express it at
  // all; deriving `seriesColors`/`seriesMeta` from the ORIGINAL order would put
  // them out of step with the rows the user sees, which is the same class of
  // bug the undo history had.
  const data = contiguousStacks(cfg.data);
  const sheet = dataToSheet(data);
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
      if (sheet.cells[firstSeries]) sheet.cells[firstSeries][i + 1] = "e";
    }
  }
  return {
    kind: cfg.kind,
    sheet,
    decorations: ingestDecorations(cfg.decorations),
    axisUnderDatamarks: false,
    horizontal: !!cfg.horizontal,
    title: cfg.title ?? "",
    // Same clamp as the engine — the state these fields hold is written back
    // into a config, so a NaN here becomes a NaN in the user's saved template.
    width: clampDim(cfg.width, DEFAULT_SIZE.width),
    height: clampDim(cfg.height, DEFAULT_SIZE.height),
    segmentOrder: cfg.segmentOrder ?? "sheet",
    scaleMin: cfg.scale?.min != null ? String(cfg.scale.min) : "",
    scaleMax: cfg.scale?.max != null ? String(cfg.scale.max) : "",
    breakFrom: cfg.axisBreak ? String(cfg.axisBreak.from) : "",
    breakTo: cfg.axisBreak ? String(cfg.axisBreak.to) : "",
    decimals: cfg.numberFormat?.decimals != null ? String(cfg.numberFormat.decimals) : "auto",
    suffix: cfg.numberFormat?.suffix ?? "",
    locale: cfg.numberFormat?.locale ?? "en-US",
    grouping: cfg.numberFormat?.grouping !== false,
    labelContent: labelContentList(cfg.decorations?.labelContent).join(","),
    paletteName: paletteNameFor(cfg.style?.palette),
    style: cfg.style ? { ...cfg.style } : undefined,
    seriesColors: data.series.map((s) => s.color),
    // `colors` only as a LIST: it is spliced per category when a column is
    // added or removed, and a string there (`"colors": "#ff0000"`, a slip for
    // `color`) threw from `splice` after the grid had already spliced its
    // cells, leaving a category the grid did not show.
    seriesMeta: seriesMetaOf(data),
    axisTitle: cfg.valueAxisTitle ?? "",
    logScale: !!cfg.logScale,
    renderImage: cfg.render === "image",
    footnote: cfg.footnote ?? "",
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
      waterfall: cfg.waterfall,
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
type StyleFile = DeckStyle;
let styleFile: StyleFile = {};
try {
  styleFile = JSON.parse(localStorage.getItem("ssf-charts-style") ?? localStorage.getItem("powerchart-style") ?? "{}");
} catch {
  /* corrupted style file — start fresh */
}

/**
 * The style THIS DECK carries, read once on load from its custom XML part.
 *
 * `styleFile` above follows the browser; this follows the presentation. A deck
 * sent to a colleague used to arrive with no style at all, so their charts drew
 * with their defaults and every chart they added drifted further — the sharing
 * gap `src/core/deck-style.ts` exists to close.
 */
let deckStyle: DeckStyle | null = null;
/**
 * Which of the two is in force. The deck by default, and the pane says so.
 *
 * Importing a style in the pane is an explicit act, so it flips this to "mine"
 * for the session; "Use deck style" flips it back. The reasoning behind the
 * default is in `resolveStyleFile`, which is where the decision belongs.
 */
let stylePrefer: StylePreference = "deck";

/** Deck theme accents loaded via "Use deck theme" (session-scoped). */
let themePalette: string[] | null = null;

/** Style-file defaults + the palette preset chosen in the pane. */
function mergedStyle(): ChartConfig["style"] {
  // The loaded chart's own style beats the corporate defaults; an explicit
  // palette pick beats both.
  const style = {
    ...resolveStyleFile(deckStyle, styleFile, stylePrefer).style,
    ...state.style,
  } as NonNullable<ChartConfig["style"]>;
  if (state.paletteName === "Theme" && themePalette) style.palette = themePalette;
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
function namedPalette(name: string): string[] {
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
function asArray<T>(v: unknown): T[] {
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
function valueLinesOf(d: Partial<Decorations>): ValueLine[] {
  return objectList<ValueLine>(d.valueLines ?? (d.valueLine ? [d.valueLine] : []));
}

/**
 * The preset name for a palette, or "Default" when it matches none — including
 * a chart's own custom palette, which `state.style` carries instead.
 */
function paletteNameFor(palette?: string[]): string {
  const list = asArray<string>(palette);
  if (!list.length) return "Default";
  return Object.entries(PALETTES).find(([, p]) => p.join() === list.join())?.[0] ?? "Default";
}

function currentConfig(): ChartConfig {
  const totals = new Set<number>();
  const data = sheetToData(state.sheet, state.kind === "waterfall" ? totals : undefined);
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
    .split(",")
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
        ? { ...(state.extras.waterfall ?? {}), totalIndices: [...totals] }
        : state.extras.waterfall,
    segmentOrder: state.segmentOrder === "sheet" ? undefined : state.segmentOrder,
    axisBreak,
    scale:
      (min != null && Number.isFinite(min)) || (max != null && Number.isFinite(max))
        ? { min: Number.isFinite(min!) ? min : undefined, max: Number.isFinite(max!) ? max : undefined }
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
function tableCells(): string[][] {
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

// --- UI wiring ------------------------------------------------------------

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

/**
 * Ask whether to put this chart on its own slide, and wait for the answer.
 *
 * Only reached when the estimate crosses `SLOW_INSERT_MS`. Resolves to
 * `"own-slide"` or `"here"`; there is no third answer, because the user pressed
 * Insert and something has to happen.
 *
 * A PROMISE ROUND A PAIR OF BUTTONS rather than `confirm()`. The pane runs in an
 * Office iframe where a native modal blocks the host as well as the pane, and
 * this is a speed hint — it does not deserve to freeze PowerPoint. Both handlers
 * are removed on the way out so a second slow insert cannot resolve the first
 * one's promise.
 */
function offerOwnSlide(
  present: number,
  /**
   * Whether to show the third button.
   *
   * FALSE means "not available", never "not worth it". Two reasons it is
   * withheld: a host that cannot rasterise has no picture to offer, and a chart
   * ALREADY going in as a picture has nothing to switch to — offering it there
   * would be a button that does nothing, on the one screen where the user is
   * being asked to make a decision under time pressure.
   */
  canPicture = false,
): Promise<"own-slide" | "here" | "picture"> {
  const box = $("slow-offer");
  const text = $("slow-offer-text");
  const own = $<HTMLButtonElement>("slow-offer-own");
  const here = $<HTMLButtonElement>("slow-offer-here");
  const picture = $<HTMLButtonElement>("slow-offer-picture");
  // REVEAL, THEN WRITE — `#slow-offer` carries `aria-live="polite"`, and a live
  // region mutated while its own `hidden` still applies is not announced as a
  // change. Same ordering, same reason, as `note()`; the full argument is there.
  picture.hidden = !canPicture;
  box.hidden = false;
  // The wording lives in `insert-cost.ts`, where a test can read what it
  // actually says rather than grep for what it must not. It USED to be fed two
  // durations from `estimateInsertMs` as well; those came out on 2026-09-05
  // because the curve behind them fails out of sample. See BACKLOG item 20.
  text.textContent = offerSentence(present);
  return new Promise((resolve) => {
    const done = (choice: "own-slide" | "here" | "picture") => () => {
      own.removeEventListener("click", onOwn);
      here.removeEventListener("click", onHere);
      picture.removeEventListener("click", onPicture);
      box.hidden = true;
      resolve(choice);
    };
    const onOwn = done("own-slide");
    const onHere = done("here");
    const onPicture = done("picture");
    own.addEventListener("click", onOwn);
    here.addEventListener("click", onHere);
    picture.addEventListener("click", onPicture);
  });
}

/**
 * The question a too-dense chart never got asked.
 *
 * A chart over the web shape budget was rasterised BEFORE anything was put to
 * the user: `chartPicture` runs first, `pricedShapes` collapses to 1, and the
 * own-slide offer then prices a PICTURE — so it does not fire. Explode refuses
 * on the same host and the same predicate. The picture was not the fallback,
 * it was the only reachable outcome, and nobody was asked.
 *
 * There is a real alternative, and it is measured. The same chart built as a
 * one-slide .pptx and handed over in ONE call takes ~280ms, against 46.4s of
 * shape-by-shape drawing whose per-shape cost CLIMBS as the slide fills — 161ms
 * to 784ms across a single 103-shape chart. It keeps `POWERCHART_CONFIG`, so
 * the pane can still edit it, and it draws filled polygons and exact arcs that
 * Office.js cannot. Round 379 settled the one risk that would have killed it:
 * four inserts on a ONE-master deck, `mastersAfter: 1` every time, so a
 * generated slide does not drag its own master into someone's template.
 *
 * WHY THIS ASKS RATHER THAN JUST DOING IT. The user pointed at a slide, and
 * `insertSlidesFromBase64` can only add slides — it can never place shapes on
 * one that already exists. So whatever is chosen, the chart cannot land where
 * they pointed. Moving someone's content to a different slide unasked is a
 * worse surprise than a flat picture, so the choice is theirs.
 *
 * The picture stays the floor: it is what "here" means, what a refusal means,
 * and what every failure below falls back to. That also matches the field —
 * every web-capable competitor ships a picture on purpose, and every
 * native-shapes product is desktop-only.
 *
 * Reuses the slow-offer box. `here` is hidden because for this chart there is
 * no "here, as shapes" — that is the premise — and it is restored on the way
 * out so the other offer is not left with a missing button.
 */
function offerNativeInsteadOfPicture(shapes: number): Promise<"own-slide" | "picture"> {
  const box = $("slow-offer");
  const text = $("slow-offer-text");
  const own = $<HTMLButtonElement>("slow-offer-own");
  const here = $<HTMLButtonElement>("slow-offer-here");
  const picture = $<HTMLButtonElement>("slow-offer-picture");
  // Reveal, then write — see `offerOwnSlide`, and `note()` for why.
  here.hidden = true;
  picture.hidden = false;
  box.hidden = false;
  text.textContent = t(
    "That chart is {shapes} shapes — too many for PowerPoint on the web to draw onto this slide. It can go on a slide of its own as editable shapes, or stay on this one as a picture.",
    { shapes },
  );
  return new Promise((resolve) => {
    const done = (choice: "own-slide" | "picture") => () => {
      own.removeEventListener("click", onOwn);
      picture.removeEventListener("click", onPicture);
      here.hidden = false;
      box.hidden = true;
      resolve(choice);
    };
    const onOwn = done("own-slide");
    const onPicture = done("picture");
    own.addEventListener("click", onOwn);
    picture.addEventListener("click", onPicture);
  });
}

const gallery = $("gallery");
const preview = $("preview");
const optionsHost = $("options");

// eslint-disable-next-line prefer-const -- forward-declared; assigned once after wiring
let sheetApi: { setSheet(next: SheetModel): void };

/**
 * Pending auto-update push. Declared up here because the boot render calls
 * maybeAutoUpdate() long before the wiring below runs, and that now clears the
 * timer before its guard — a `let` further down would be in its dead zone.
 */
let autoUpdateTimer: ReturnType<typeof setTimeout> | undefined;

/**
 * Cancel the pending push, and say so: `autoUpdateTimer` is undefined exactly when
 * nothing is armed, which is how Explode's note knows whether an edit is really on
 * its way (see `runExplode`). Every cancel goes through here for that reason.
 */
function cancelAutoUpdate(): void {
  clearTimeout(autoUpdateTimer);
  autoUpdateTimer = undefined;
}

/**
 * Whether Auto-update is going to push the pane's edit without the person doing
 * anything more: the box is ticked and either the push is armed, or the edit's
 * render is still waiting out its debounce and arms it when it runs
 * (`renderPreviewNow`). Ticking the box on its own arms nothing, so an edit typed
 * with the box clear is not on its way however the box reads now.
 */
function autoUpdateOnItsWay(): boolean {
  if (!($("auto-update") as HTMLInputElement | null)?.checked) return false;
  return autoUpdateTimer !== undefined || renderTimer !== undefined;
}

/**
 * Writes that rewrite a chart on the slide — Update, Insert, Same Scale,
 * Explode — running now or waiting for their turn. See `inWriteTurn`.
 *
 * `guard()` disables the buttons a CLICK comes from, but the auto-update timer
 * calls `doInsert` directly and never sees that. See `maybeAutoUpdate`.
 */
let writesPending = 0;

/** The write at the back of the queue; the next one starts when it settles. */
let writeTail: Promise<void> = Promise.resolve();

const writeInFlight = (): boolean => writesPending > 0;

/**
 * Run `write` once every write started before it has settled — NEVER TWO WRITES
 * TO ONE CHART AT ONCE, enforced where the writes start rather than by whoever
 * remembers to ask.
 *
 * The rule used to be a boolean, set by `doInsert` alone and read by the
 * auto-update timer alone, so it held in one direction only: the timer waited
 * for a clicked Update, and nothing waited for anything else. Same Scale and
 * Explode never set it; a click on Update never read it; and the timer is not a
 * guarded action, so the Insert button stays live while an auto-update writes.
 * Measured against the real renderer on the fake host, two updates to one target
 * started together both succeed and leave TWO tagged copies of the chart on the
 * slide (18 shapes where one chart has 9), and one started a few microtasks
 * after the other resolves the shape id the first has just replaced, gets
 * nothing back, and makes the pane say "That chart is no longer on the slide"
 * about a chart that was written fine.
 *
 * A QUEUE, NOT A REFUSAL. A click on Update during an auto-update is an edit the
 * user wants on the slide; dropping it loses it and refusing it makes the button
 * look broken. The write that waited reads the pane — config AND edit target —
 * only when its turn comes, so it writes to the target the write before it
 * returned and not to the one that write had just replaced.
 *
 * A counter rather than a flag, for the same reason `hostWork` is one: a flag
 * cleared by whichever write finishes first declares the slide idle while a
 * second is still waiting on it.
 */
async function inWriteTurn<T>(write: () => Promise<T>): Promise<T> {
  const queued = writesPending > 0;
  writesPending++;
  const turn = writeTail;
  let pass!: () => void;
  writeTail = new Promise<void>((resolve) => (pass = resolve));
  try {
    // Not awaited when nothing is ahead: an uncontended write starts in the same
    // tick it always did, so only a write that actually has to wait pays for it.
    if (queued) await turn;
    return await write();
  } finally {
    writesPending--;
    pass();
  }
}

/**
 * How many pane actions are talking to PowerPoint right now.
 *
 * Broader than `writeInFlight`, which only covers writes and exists to stop
 * two updates racing on the same chart. This one covers EVERY host action —
 * every `guard()`ed click plus the auto-update timer — because one background
 * listener needs to know not to add work of its own while the host is busy.
 * See `onSelectionChanged`.
 *
 * A counter rather than a flag: an action can nest (the demo run drives the
 * same helpers a click does), and a nested `finally` clearing a boolean would
 * declare the host idle while the outer action is still mid-flight.
 */
let hostWork = 0;

/** A selection change arrived while the host was busy and was not acted on. */
let selectionMissed = false;

const hostBusy = (): boolean => hostWork > 0 || writeInFlight();

function hostWorkStarted(): void {
  hostWork++;
}

function hostWorkFinished(): void {
  hostWork = Math.max(0, hostWork - 1);
  // Catch up on the selection changes that were dropped while this ran. The
  // banner is the only thing the watcher touches, so dropping events costs
  // nothing as long as the LAST one is honoured — and one read after the run
  // is far cheaper than the dozens the run itself provoked.
  if (!hostBusy() && selectionMissed) {
    selectionMissed = false;
    void refreshSelectionBanner();
  }
}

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
 */
function applyConfig(cfg: ChartConfig, editTarget: EditTarget | null, fresh = false) {
  Object.assign(state, stateFromConfig(cfg), { editTarget });
  if (fresh && cfg.render == null) state.renderImage = picturePref;
  sheetApi.setSheet(state.sheet);
  const titleField = document.getElementById("chart-title") as HTMLInputElement | null;
  if (titleField) titleField.value = state.title;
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
  resetHistory();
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
    clearTimeout(renderTimer);
    renderTimer = undefined;
    cancelAutoUpdate();
    drawPreview();
  } else renderPreview();
  renderActionState();
}

/**
 * Take over the size an update kept for the chart the pane is editing.
 *
 * An update that finds the chart stretched on the slide draws it again at the
 * size the person made it and says so through `EditTarget.size` (see
 * `keepResizedSize`). The pane's width and height are the size every config it
 * builds from here on is drawn at, so left alone they would redraw the chart
 * back to the size it was first drawn at on the very next edit. The renderer has
 * written the same size into the chart's own config tag, which is why this is
 * the pane agreeing with the slide and not the pane overriding it.
 *
 * The preview is drawn at the new size WITHOUT arming auto-update
 * (`drawPreview`, not `renderPreview`): this is the pane learning what the slide
 * already shows, and pushing it back would spend an update on a chart that is
 * already right.
 */
function adoptKeptSize(kept: EditTarget | null | undefined): void {
  if (!kept?.size) return;
  state.width = kept.size.width;
  state.height = kept.size.height;
  for (const [id, value] of [
    ["chart-w", state.width],
    ["chart-h", state.height],
  ] as const) {
    const field = document.getElementById(id) as HTMLInputElement | null;
    if (field) field.value = String(value);
  }
  drawPreview();
}

/**
 * Two edit targets name the same chart. BOTH halves are the identity.
 *
 * Shape ids are per slide on a real host — round 497's deck inventory holds
 * `26:PowerChart` on five different slides, and Duplicate Slide keeps every id —
 * so a shape id alone names a chart only within one slide. Every comparison of
 * "is this the chart the pane has open" went through the shape id, which made a
 * copy on another slide look like the original: the selection banner stayed
 * hidden over it, and a failed Explode of it dropped the pane's target.
 */
function sameChart(a: EditTarget | null | undefined, b: EditTarget | null | undefined): boolean {
  return !!a && !!b && a.slideId === b.slideId && a.shapeId === b.shapeId;
}

/**
 * Whether the pane still holds what an action began with: that chart, or — for
 * an action that began with none — no chart.
 *
 * AN ACTION THAT AWAITS THE HOST CANNOT ASSUME THE PANE STAYED WHERE IT WAS. An
 * update takes seconds and up to tens of seconds on the web, nothing locks
 * "Edit selected chart" or the banner's button meanwhile, and `withSlideDeselected`
 * has by then moved the user's view to another slide — possibly one holding a
 * chart they are about to open. So an action reads the target it works on BEFORE
 * its first await, and asks this before it writes the pane's target back: the
 * write is only the action's to make while the pane still shows its chart.
 */
function paneStillHolds(began: EditTarget | null): boolean {
  return began ? sameChart(state.editTarget, began) : state.editTarget === null;
}

/**
 * Let go of the edit target an action began with — if the pane still holds it.
 *
 * Every outcome that clears the target says the chart it names can no longer be
 * edited from here, and that is a fact about THAT chart. Clearing whatever the
 * pane holds instead turned a freshly loaded chart B into "Insert into slide":
 * its next push put a duplicate of B on the slide instead of updating it.
 */
function dropTarget(began: EditTarget | null): void {
  if (!paneStillHolds(began)) return;
  state.editTarget = null;
  renderActionState();
}

/**
 * What the pane says once a Stop has taken effect. Two different things are true
 * behind the one button.
 *
 * A stop that lands BEFORE a chart's old shapes are deleted leaves the chart
 * exactly as it was, and "anything already drawn was kept" is right. A stop that
 * lands AFTER leaves nothing: an update deletes the old chart and commits that
 * before it draws the first new shape, and the sweep that keeps Stop from
 * leaving debris under a half-drawn chart removes the half-drawn chart as well.
 * That is documented behaviour (the manual, "Stopping a long operation": a chart
 * caught mid-redraw is cleared and Ctrl+Z restores the original) and it is not
 * what "kept" says. Measured against the real renderer on the fake host: a Stop
 * after the first batch, and one during the delete's own sync, both ended with
 * no shapes and no group on the slide, the note saying "kept" and the button
 * still reading "Update chart".
 *
 * The error says which. `wreck()` in the renderer attaches the wreckage only
 * once the delete has committed, so its presence is the proof the chart is gone.
 */
function stopNote(err?: unknown): string {
  return err !== undefined && wreckageOf(err)
    ? "Stopped — the chart was removed and not redrawn. Undo (Ctrl+Z) restores it."
    : "Stopped — anything already drawn was kept.";
}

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
    return sceneToSvg(buildChart(cfg));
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
   * current chart. Sighted users were fine — `.thumb.active` changes border,
   * background AND font-weight, so it was never colour-alone — which is exactly
   * why it went unnoticed.
   *
   * `aria-pressed` rather than a radiogroup: these are buttons that apply a
   * config, and `role="radio"` would promise arrow-key navigation between them
   * that this gallery does not implement.
   */
  b.setAttribute("aria-pressed", String(chosen));
  b.dataset.kind = kind;
  b.dataset.label = label.toLowerCase();
  if (!thumbnails.has(kind)) thumbnails.set(kind, thumbnailSvg(kind));
  const pic = document.createElement("span");
  pic.className = "thumb-pic";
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

function renderGallery() {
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
  updateTypeSummary();
  applyTypeFilter();
}

/** Filter the grouped picker by the search box; hide families with no match. */
function applyTypeFilter() {
  const input = document.getElementById("type-search-input") as HTMLInputElement | null;
  const q = (input?.value ?? "").trim().toLowerCase();
  let anyVisible = false;
  for (const sec of gallery.querySelectorAll<HTMLElement>(".type-group")) {
    let shown = 0;
    for (const btn of sec.querySelectorAll<HTMLButtonElement>(".thumb")) {
      const match = !q || (btn.dataset.label ?? "").includes(q);
      btn.style.display = match ? "" : "none";
      if (match) shown++;
    }
    sec.style.display = shown ? "" : "none";
    if (shown) anyVisible = true;
  }
  const noRes = document.getElementById("type-noresult");
  if (noRes) noRes.style.display = anyVisible ? "none" : "";
}

/** Reflect the selected chart kind in the collapsed "1 · Chart type" summary. */
function updateTypeSummary() {
  const sub = document.getElementById("type-sub");
  if (sub) sub.textContent = CHART_KINDS.find((k) => k.kind === state.kind)?.label ?? state.kind;
}

/** Top-level mode tabs: Chart / Elements / Agenda / Automation. */
function wireTabs() {
  const tabs = Array.from(document.querySelectorAll<HTMLButtonElement>(".tabs .tab"));
  const panels = Array.from(document.querySelectorAll<HTMLElement>(".tab-panel"));
  const bar = document.querySelector<HTMLElement>(".action-bar");
  /**
   * The action bar belongs to the Chart tab alone.
   *
   * Every one of its actions reads the CHART's state — "Insert into slide"
   * inserts currentConfig(), and the ⋯ menu edits, rescales or downloads
   * charts. On Elements it therefore offered a big primary button that inserts
   * a stacked column chart, sitting directly under the small "Insert" that
   * inserts the Harvey ball you are actually looking at: the prominent button
   * was the wrong one. Elements and Agenda already carry their own insert
   * buttons, so hiding it there removes a trap rather than a feature.
   */
  const showBarFor = (name?: string) => bar?.toggleAttribute("hidden", name !== "chart");
  // Select a tab and mirror it into the ARIA tab pattern: one tab is
  // aria-selected and in the tab order (tabindex 0), the rest are out of it
  // (tabindex -1) and reachable only via the arrow keys. Without this a screen
  // reader can't tell which mode is active and keyboard users tab through every
  // one. `focus` is false for the initial paint (don't steal focus on boot).
  const select = (tab: HTMLButtonElement, focus: boolean) => {
    const name = tab.dataset.tab;
    tabs.forEach((t) => {
      const on = t === tab;
      t.classList.toggle("active", on);
      t.setAttribute("aria-selected", String(on));
      t.tabIndex = on ? 0 : -1;
    });
    panels.forEach((p) => p.classList.toggle("active", p.dataset.panel === name));
    showBarFor(name);
    if (focus) tab.focus();
  };
  tabs.forEach((tab, i) => {
    tab.addEventListener("click", () => select(tab, false));
    tab.addEventListener("keydown", (e) => {
      // Left/Right move between tabs (wrapping); Home/End jump to the ends —
      // the WAI-ARIA tabs keyboard model.
      const delta = e.key === "ArrowRight" ? 1 : e.key === "ArrowLeft" ? -1 : 0;
      let next = -1;
      if (delta) next = (i + delta + tabs.length) % tabs.length;
      else if (e.key === "Home") next = 0;
      else if (e.key === "End") next = tabs.length - 1;
      if (next >= 0) {
        e.preventDefault();
        select(tabs[next], true);
      }
    });
  });
  // Seed the ARIA state to match the markup's default active tab, without
  // moving focus. A ?tab= deep link CLICKS its tab afterwards, re-running select.
  const initial = tabs.find((t) => t.classList.contains("active")) ?? tabs[0];
  if (initial) select(initial, false);
}

/** The footer "⋯" overflow menu holding the secondary actions (edit selected,
 *  same scale, download). Opens upward; closes on item click, outside click,
 *  or Escape. */
function wireActionsMenu() {
  const btn = document.getElementById("more-actions");
  const menu = document.getElementById("actions-menu");
  if (!btn || !menu) return;
  // Give the popup the ARIA menu role so a screen reader announces it as a menu
  // and its entries as menu items, reachable with the arrow keys.
  btn.setAttribute("aria-haspopup", "menu");
  menu.setAttribute("role", "menu");
  const items = Array.from(menu.querySelectorAll<HTMLButtonElement>("button"));
  items.forEach((it) => {
    it.setAttribute("role", "menuitem");
    it.tabIndex = -1;
  });
  /**
   * An item a browser will actually give focus to: drawn, and not disabled.
   *
   * `focus()` on anything else is a silent no-op, and the menu used to call it
   * blind. "Insert as new" is the FIRST item and is `display: none` until a chart
   * is open for editing — the pane's usual state — so opening the menu from the
   * keyboard left focus on the ⋯ button, the arrow keys (bound to the menu, not
   * the button) never arrived, Tab skips every item (`tabIndex = -1`), and Edit
   * selected chart, Same scale, Download and Copy link could only be reached with
   * a mouse. The first item that IS focusable was still wrong in a browser tab,
   * where the host-only items are disabled, and while `guard()` has a clicked one
   * disabled: an arrow key walked onto the dead one and stopped.
   */
  const canFocus = (it: HTMLButtonElement) => !it.disabled && !it.hidden && it.style.display !== "none";
  /** Focus the first usable item from `from`, walking `step` (+1 or -1) round the list; false when none is. */
  const focusItem = (from: number, step = 1): boolean => {
    for (let n = 0; n < items.length; n++) {
      const it = items[(((from + n * step) % items.length) + items.length) % items.length];
      if (canFocus(it)) {
        it.focus();
        return true;
      }
    }
    return false;
  };
  const setOpen = (open: boolean, restoreFocus = false, from = 0, step = 1) => {
    menu.hidden = !open;
    btn.setAttribute("aria-expanded", String(open));
    if (open)
      focusItem(from, step); // move into the menu so the keyboard lands there
    else if (restoreFocus) btn.focus(); // Escape/close returns focus to the trigger
  };
  btn.addEventListener("click", (e) => {
    e.stopPropagation();
    setOpen(menu.hidden);
  });
  // The menu-button pattern: ArrowDown opens it onto the first item and ArrowUp
  // onto the last. The arrow handler below is on the menu, which never sees a key
  // typed on the button beside it.
  btn.addEventListener("keydown", (e) => {
    if (e.key !== "ArrowDown" && e.key !== "ArrowUp") return;
    e.preventDefault();
    if (e.key === "ArrowDown") setOpen(true, false, 0, 1);
    else setOpen(true, false, items.length - 1, -1);
  });
  menu.addEventListener("click", () => setOpen(false, true));
  menu.addEventListener("keydown", (e) => {
    const i = items.indexOf(document.activeElement as HTMLButtonElement);
    if (e.key === "ArrowDown") {
      e.preventDefault();
      focusItem(i + 1, 1);
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      focusItem(i - 1, -1);
    } else if (e.key === "Home") {
      e.preventDefault();
      focusItem(0, 1);
    } else if (e.key === "End") {
      e.preventDefault();
      focusItem(items.length - 1, -1);
    }
  });
  document.addEventListener("click", (e) => {
    if (!menu.hidden && e.target !== btn && !menu.contains(e.target as Node)) setOpen(false);
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !menu.hidden) setOpen(false, true);
  });
}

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
function updateGroupCounts() {
  for (const g of optionsHost.querySelectorAll<HTMLDetailsElement>(".fgroup")) {
    const on = g.querySelectorAll<HTMLInputElement>('input[type="checkbox"]:checked').length;
    const pill = g.querySelector(".fgroup-count");
    if (pill) {
      pill.textContent = on ? `${on} on` : "";
      pill.classList.toggle("zero", on === 0);
    }
  }
}

type ValueLine = NonNullable<Decorations["valueLines"]>[number];

/**
 * The value lines the pane's two controls describe, in the order the chart
 * arrived with, and where the difference arrow's anchor lands in that list.
 *
 * TWO CONTROLS, ONE ORDERED LIST WITH AN INDEX INTO IT. The mean checkbox and the
 * values box can say "a mean and some fixed values" and nothing about order, and
 * `difference.fromValueLine` is a POSITION in the list they feed. The handler
 * rebuilt the list mean-first on every keystroke, so a chart written
 * `[{value: 100}, {mean}]` with `fromValueLine: 0` came back `[{mean}, {value:
 * 100}]` after one touch of the values box, and the arrow that measured from the
 * 100 line measured from the mean (+80 became +15) — silently, in ink.
 *
 * So the list is laid out on the SLOTS the chart came with: each loaded line is a
 * slot, filled by the mean box (for the mean slot) or by the next typed value
 * (for a value slot, in the order typed), and typed values beyond the slots go
 * on the end. A chart the pane built has no mean slot until the box is ticked,
 * and the mean goes first, as it always did. The anchor follows its SLOT, not
 * its index: ask again with the same `loaded` and `anchor` and it comes out
 * right whatever the box said a moment ago — which is what lets the line be
 * typed out and back in (select, Backspace, retype) without losing the arrow.
 *
 * `anchor` is the index the chart LOADED with, into `loaded`. It comes back
 * `undefined` while the line it names is not in the list, rather than as an
 * index that now names some other line.
 */
export function layOutValueLines(
  loaded: ValueLine[],
  wantMean: boolean,
  valuesText: string,
  anchor: number | undefined,
  locale = "en-US",
): { lines: ValueLine[]; anchor: number | undefined } {
  const values: number[] = [];
  // In the chart's locale (`splitValueList`, `typedNumber`): where the decimal is a
  // comma, "1,5" is ONE line at one and a half — it used to be two lines, at 1 and
  // at 5 — and entries are separated by a semicolon. A dot-decimal locale keeps the
  // comma list the box has always taken.
  for (const part of splitValueList(valuesText, locale)) {
    const v = typedNumber(part, locale);
    if (part.trim() && Number.isFinite(v)) values.push(v);
  }
  const slots: ValueLine["mode"][] = loaded.some((l) => l.mode === "mean") ? [] : ["mean"];
  // Two mean lines are one box: the second is the first for anchoring purposes.
  const slotOf = loaded.map((l) => {
    if (l.mode === "mean" && slots.includes("mean")) return slots.indexOf("mean");
    slots.push(l.mode);
    return slots.length - 1;
  });
  const lines: ValueLine[] = [];
  const at: number[] = [];
  let next = 0;
  for (const slot of slots) {
    const line: ValueLine | undefined =
      slot === "mean"
        ? wantMean
          ? { mode: "mean" }
          : undefined
        : next < values.length
          ? { mode: "value", value: values[next++] }
          : undefined;
    at.push(line ? lines.push(line) - 1 : -1);
  }
  while (next < values.length) lines.push({ mode: "value", value: values[next++] });
  const landed = Number.isInteger(anchor) ? (at[slotOf[anchor as number]] ?? -1) : -1;
  return { lines, anchor: landed >= 0 ? landed : undefined };
}

/** What a Value-line box puts between entries, and in its hint: a semicolon where the locale's decimal is a comma. */
function valueSeparator(locale: string): string {
  return decimalMark(locale) === "," ? "; " : ", ";
}

/**
 * The text of a Value-line box written in one locale, as the same entries written
 * in another. Left as it is when any entry is not a number: rewriting part of a
 * list the user is still typing would destroy what they have.
 */
function respellValueList(text: string, from: string, to: string): string {
  if (!text.trim()) return text;
  const numbers = splitValueList(text, from).map((part) => typedNumber(part, from));
  if (numbers.some((n) => !Number.isFinite(n))) return text;
  return numbers.map((n) => spellNumber(n, to)).join(valueSeparator(to));
}

/**
 * An Axis scale or Axis break box's STATE as the box writes it in the chart's
 * locale ("1.5" -> "1,5" in da-DK). State keeps the machine spelling — see
 * `boxValue` — and anything that is not a number is shown as it was typed.
 */
function boxText(stored: string): string {
  const n = Number(stored);
  return stored.trim() !== "" && Number.isFinite(n) ? spellNumber(n, state.locale) : stored;
}

/**
 * What an Axis scale or Axis break box puts in STATE: the number it was typed as,
 * read in the chart's locale (`typedNumber`) and kept as plain digits.
 *
 * These boxes held `Number(text)` of whatever was typed, which is the machine
 * spelling and only that: "0,5" was NaN and the setting vanished without a word,
 * and "3.000" was 3 to someone who meant three thousand. Keeping the number and
 * not the text is also what makes `currentConfig` independent of the locale — a
 * stored "1.234" would be 1234 the moment the locale picked changed, silently.
 * Text that is not a number is kept as typed, so `currentConfig` drops it as it
 * always has and the box still shows what was typed.
 */
function boxValue(typed: string): string {
  const n = typedNumber(typed, state.locale);
  return typed.trim() !== "" && Number.isFinite(n) ? String(n) : typed;
}

type NumberBoxKey = "scaleMin" | "scaleMax" | "breakFrom" | "breakTo";

/**
 * One label holding two text boxes that each take a number — Axis scale min and
 * max, Axis break from and to — wired to the two `state` fields `keys` name, with
 * the label's words before the first box and between them.
 *
 * Both rows were written out in full, and both read `Number(box.value)`; they are
 * one function now so that the two cannot read their boxes differently again.
 * Each box carries its key (`data-number-key`) so a change of locale can find it.
 */
function numberPair(
  [before, between]: [string, string],
  placeholder: string,
  keys: [NumberBoxKey, NumberBoxKey],
): [HTMLLabelElement, HTMLInputElement, HTMLInputElement] {
  const label = document.createElement("label");
  label.className = "wide";
  const boxes = keys.map((key) => {
    const box = document.createElement("input");
    box.type = "text";
    box.style.width = "48px";
    box.placeholder = placeholder;
    box.value = boxText(state[key]);
    box.dataset.numberKey = key;
    return box;
  });
  const emit = () => {
    state[keys[0]] = boxValue(boxes[0].value);
    state[keys[1]] = boxValue(boxes[1].value);
    renderPreview();
  };
  boxes.forEach((box) => box.addEventListener("input", emit));
  label.append(before, boxes[0], between, boxes[1]);
  return [label, boxes[0], boxes[1]];
}

/** The hint in an empty Value-line box: the list separator of the chart's locale. */
function valueListHint(locale: string): string {
  return `e.g. 50${valueSeparator(locale)}100`;
}

/**
 * Put the number boxes `keys` names (all four when it names none) back to what
 * `state` holds, in place: nothing rebuilt, focus left alone. A box that is
 * written is written whole, so a caller names only the boxes whose state it
 * changed: "5." half-typed reads back as "5", and the next keystroke makes 55.
 */
function refreshNumberBoxes(keys?: readonly NumberBoxKey[]): void {
  optionsHost.querySelectorAll<HTMLInputElement>("input[data-number-key]").forEach((box) => {
    const key = box.dataset.numberKey as NumberBoxKey;
    if (!keys || keys.includes(key)) box.value = boxText(state[key]);
  });
}

/**
 * The chart's locale just changed from `was`: write every number box in the new
 * one. The state behind the four Axis boxes is plain digits and does not move —
 * only what the box SHOWS is spelled again ("1,5" in da-DK is "1.5" in en-US, and
 * "1.234" is 1234 in the one and 1.234 in the other, so left as typed the same
 * characters would now mean a different number) — and the Value-line list, which
 * has no state of its own, is read in the old locale and written in the new.
 */
function respellNumberBoxes(was: string): void {
  refreshNumberBoxes();
  const list = optionsHost.querySelector<HTMLInputElement>("input[data-value-list]");
  if (!list) return;
  list.value = respellValueList(list.value, was, state.locale);
  list.placeholder = valueListHint(state.locale);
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

function renderOptions() {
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

  const toggles: { key: keyof Decorations; label: string; group: OptGroup }[] = [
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
    cb.checked = !!(d[t.key] ?? DEFAULT_DECOR[t.key]);
    cb.addEventListener("change", () => {
      (d as Record<string, unknown>)[t.key] = cb.checked;
      // Unticking "Value axis" over a datamark axis writes `false`, and the
      // datamark box next to it used to stay ticked over a chart with no axis.
      dmCb.checked = d.valueAxis === "datamarks";
      renderPreview();
    });
    label.append(cb, t.label);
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
  G.axes.togs.appendChild(dm);

  // think-cell's rotation handle, as a toggle: column ⇄ bar.
  const rot = document.createElement("label");
  const rotCb = document.createElement("input");
  rotCb.type = "checkbox";
  rotCb.checked = state.horizontal;
  rotCb.addEventListener("change", () => {
    state.horizontal = rotCb.checked;
    renderPreview();
  });
  rot.append(rotCb, "Horizontal (bar)");
  G.layout.togs.appendChild(rot);

  // pairControl only knows from/to, but decorations.cagr also carries the series
  // the arrow is anchored to — and core/decor.ts reads it. Emitting the bare pair
  // dropped that anchor the moment the spinner was touched, so the arrow silently
  // switched to the column totals and printed a different growth rate.
  const cagrSeries = d.cagr?.series;
  G.analysis.body.appendChild(
    pairControl("CAGR arrow", d.cagr, nCats(), (pair) => {
      d.cagr = pair ? { ...pair, series: cagrSeries } : undefined;
      renderPreview();
    }),
  );

  // Difference arrow: totals by default, or a level arrow at a series.
  const diff = document.createElement("label");
  diff.className = "wide";
  const diffCb = document.createElement("input");
  diffCb.type = "checkbox";
  diffCb.checked = !!d.difference;
  const dFrom = numInput((d.difference?.from ?? 0) + 1);
  const dTo = numInput((d.difference?.to ?? Math.max(0, nCats() - 1)) + 1);
  const dSeries = numInput((d.difference?.series ?? -1) + 1, 0);
  dSeries.title = "0 = column totals, 1+ = level of that series";
  // The two fields of the arrow that no control here sets — see `layOutValueLines`
  // for the anchor. Rebuilding the arrow from the three spinners alone dropped
  // them on the first touch, and `percent` defaults to ON in `core/decor.ts`: a
  // chart that said `percent: false` drew a percentage the moment a spinner was
  // pressed, and an arrow anchored on a value line stopped being drawn.
  const loadedDiff = d.difference;
  const carried = () => ({ percent: loadedDiff?.percent, fromValueLine: valueLineLayout().anchor });
  const emitDiff = () => {
    const s = Number(dSeries.value) - 1;
    d.difference = diffCb.checked
      ? { from: Number(dFrom.value) - 1, to: Number(dTo.value) - 1, series: s >= 0 ? s : undefined, ...carried() }
      : undefined;
    renderPreview();
  };
  [diffCb, dFrom, dTo, dSeries].forEach((el) => el.addEventListener(el === diffCb ? "change" : "input", emitDiff));
  dFrom.setAttribute("aria-label", "Difference arrow from category");
  dTo.setAttribute("aria-label", "Difference arrow to category");
  dSeries.setAttribute("aria-label", "Difference arrow series");
  diff.append(diffCb, "Difference arrow from ", dFrom, " to ", dTo, " series ", dSeries);
  G.analysis.body.appendChild(diff);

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
  vlValues.setAttribute("aria-label", "Value line at fixed values");
  vl.append(vlMean, "Value line: mean Ø", " + values ", vlValues);
  G.analysis.body.appendChild(vl);

  // Segment order (think-cell's mini-toolbar menu).
  const so = document.createElement("label");
  so.className = "wide";
  const soSel = document.createElement("select");
  for (const [value, label] of [
    ["sheet", "Sheet order"],
    ["reverse", "Reversed"],
    ["ascending", "Ascending"],
    ["descending", "Descending"],
  ]) {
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

  // Manual axis scale (think-cell's axis-handle dragging).
  const [sc, , scMax] = numberPair(["Axis scale min ", " max "], "auto", ["scaleMin", "scaleMax"]);
  scMax.setAttribute("aria-label", "Axis scale maximum");
  G.axes.body.appendChild(sc);

  // Axis break (compresses the given value range).
  const [ab, , abTo] = numberPair(["Axis break from ", " to "], "none", ["breakFrom", "breakTo"]);
  abTo.setAttribute("aria-label", "Axis break to value");
  G.axes.body.appendChild(ab);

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
  nfSuffix.value = state.suffix;
  const emitNf = () => {
    state.decimals = nfDec.value;
    state.suffix = nfSuffix.value;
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
  nfSuffix.setAttribute("aria-label", "Label suffix");
  nfLoc.setAttribute("aria-label", "Label locale");
  nf.append("Labels: decimals ", nfDec, " suffix ", nfSuffix, " locale ", nfLoc);
  G.labels.body.appendChild(nf);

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
  grp.append(grpCb, "Thousands separator");
  G.labels.togs.appendChild(grp);

  // Footnote / source line — good charts always cite their source.
  const fn = document.createElement("label");
  fn.className = "wide";
  const fnInput = document.createElement("input");
  fnInput.type = "text";
  fnInput.placeholder = "e.g. Source: Statistics Denmark, 2024";
  fnInput.style.width = "180px";
  fnInput.value = state.footnote;
  fnInput.addEventListener("input", () => {
    state.footnote = fnInput.value;
    renderPreview();
  });
  fn.append("Footnote / source ", fnInput);
  G.colours.body.appendChild(fn);

  // Exploding slices (pie/doughnut only).
  if (state.kind === "pie" || state.kind === "doughnut") {
    const ex = document.createElement("label");
    ex.className = "wide";
    const exInput = document.createElement("input");
    exInput.type = "text";
    exInput.placeholder = "e.g. 1";
    exInput.style.width = "48px";
    exInput.value = state.pieExplode;
    exInput.addEventListener("input", () => {
      state.pieExplode = exInput.value;
      renderPreview();
    });
    ex.append("Explode slices ", exInput);
    G.layout.body.appendChild(ex);
  }

  // Label content (think-cell's label dropdown).
  const lc = document.createElement("label");
  lc.className = "wide";
  const lcSel = document.createElement("select");
  for (const [value, label] of [
    ["", "Default"],
    ["value", "Value"],
    ["percent", "%"],
    ["value,percent", "Value + %"],
    ["series,value", "Series + value"],
    ["category,percent", "Category + %"],
  ]) {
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

  // Axis title + log scale.
  const ax = document.createElement("label");
  ax.className = "wide";
  const axTitle = document.createElement("input");
  axTitle.type = "text";
  axTitle.style.width = "56px";
  axTitle.placeholder = "e.g. €m";
  axTitle.value = state.axisTitle;
  axTitle.addEventListener("input", () => {
    state.axisTitle = axTitle.value;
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
  ax.append("Axis title ", axTitle, " ", axLog, " log scale");
  G.axes.body.appendChild(ax);

  // Palette preset + per-series color overrides.
  const pal = document.createElement("label");
  pal.className = "wide";
  const palSel = document.createElement("select");
  const palNames = [...Object.keys(PALETTES), ...(themePalette ? ["Theme"] : [])];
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
    themePalette = loaded;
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
  pal.append("Palette ", palSel, " ", themeBtn);
  G.colours.body.appendChild(pal);

  // The per-series swatches are FILLED by `syncSeriesSwatches`, below and from
  // every place the sheet or the palette changes — not built here once.
  const colors = document.createElement("div");
  colors.className = "wide series-colors";
  G.colours.body.appendChild(colors);

  for (const g of [G.labels, G.axes, G.analysis, G.layout, G.colours]) {
    // The groups the person had open stay open: this panel is rebuilt for a
    // chart type pick and a load, and it used to snap all but Labels shut under
    // the pointer.
    const was = openGroups.get(g.details.dataset.group ?? "");
    if (was !== undefined) g.details.open = was;
    optionsHost.appendChild(g.details);
  }
  localizeTree(optionsHost);
  updateGroupCounts();
  syncSeriesSwatches();
}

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
function syncSeriesSwatches(): void {
  const host = optionsHost.querySelector<HTMLElement>(".series-colors");
  if (!host) return;
  const names = currentSeriesNames();
  const palette = mergedStyle()?.palette ?? PALETTES.Default;
  names.forEach((name, i) => {
    let wrap = host.children[i] as HTMLLabelElement | undefined;
    if (!wrap) host.appendChild((wrap = seriesSwatch(i)));
    const input = wrap.firstElementChild as HTMLInputElement;
    const colour = swatchColour(i, palette);
    // Not written when it already shows it: a picker being dragged is the one
    // input that gets read back here, and it has just said what it holds.
    if (input.value !== colour) input.value = colour;
    const caption = wrap.lastChild as Text;
    if (caption.data !== name) caption.data = name;
  });
  while (host.children.length > names.length) host.lastElementChild?.remove();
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

function numInput(value: number, min = 1): HTMLInputElement {
  const el = document.createElement("input");
  el.type = "number";
  el.min = String(min);
  el.value = String(value);
  return el;
}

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
  const from = numInput((current?.from ?? 0) + 1);
  const to = numInput((current?.to ?? Math.max(0, nCats - 1)) + 1);
  const emit = () => onChange(cb.checked ? { from: Number(from.value) - 1, to: Number(to.value) - 1 } : undefined);
  cb.addEventListener("change", emit);
  from.addEventListener("input", emit);
  to.addEventListener("input", emit);
  from.setAttribute("aria-label", "From category");
  to.setAttribute("aria-label", "To category");
  wrap.append(cb, label, " from ", from, " to ", to);
  return wrap;
}

/**
 * The canvas colour an SVG is painted on. Forcing white here put a dark-theme
 * config's light text on a white rect (1.13:1 contrast) in the preview AND in
 * both downloads, while insertSceneIntoSlide drops the same shapes onto the real
 * (dark) slide with no background rect at all — canvas != export. Default charts
 * are byte-identical: style.background already defaults to #ffffff.
 */
const canvasColor = (cfg: ChartConfig) => cfg.style?.background ?? "#ffffff";

/**
 * Draw the preview from the pane's state — and nothing else. `renderPreviewNow`
 * is this plus the auto-update arm; the split is for a caller that has just
 * learned the state from the slide and must not push it straight back.
 */
function drawPreview() {
  try {
    // Whatever moved the palette or the sheet reaches here, so the pickers are
    // brought level in the one place every such change passes through.
    syncSeriesSwatches();
    const cfg = currentConfig();
    const scene = buildChart(cfg);
    preview.innerHTML = sceneToSvg(scene, { background: canvasColor(cfg) });
  } catch (err) {
    // textContent, not innerHTML: the error message can carry config-derived
    // strings, and an innerHTML sink here would be a second injection path.
    preview.replaceChildren();
    const p = document.createElement("p");
    p.className = "hint";
    p.textContent = t("Could not render: {error}", { error: err instanceof Error ? err.message : String(err) });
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
function renderPreview() {
  clearTimeout(renderTimer);
  // Undefined again once it has fired, so a pending render can be asked about:
  // see `autoUpdateOnItsWay`.
  renderTimer = setTimeout(() => {
    renderTimer = undefined;
    renderPreviewNow();
  }, 80);
}

function renderActionState() {
  const insertBtn = $("insert") as HTMLButtonElement;
  insertBtn.textContent = state.editTarget ? "Update chart" : "Insert into slide";
  ($("insert-new") as HTMLButtonElement).style.display = state.editTarget ? "" : "none";
  // This label is rewritten every time the edit target changes — long after
  // localizePane translated the pane — so it has to be re-translated or it
  // reverts to English. localizeTree only looks at descendants, hence the
  // parent.
  if (insertBtn.parentElement) localizeTree(insertBtn.parentElement);
}

// --- boot ------------------------------------------------------------------

// Datasheet undo/redo (Ctrl+Z / Ctrl+Y while the pane has focus — except inside
// a text box other than the grid, which keeps its own; see `ownsTextUndo`).
const history: string[] = [];
const redoStack: string[] = [];
/**
 * What an undo step has to restore — the grid AND the two arrays that hang off
 * it by position.
 *
 * It used to be the cells alone, and `seriesColors`/`seriesMeta` are kept in
 * step only by the `onStructure` handler below, which fires on the EDIT and has
 * no inverse. So undo rewound the grid and left the side-channels spliced: take
 * a three-series combo, delete the middle row, press Ctrl+Z, and the row comes
 * back wearing the colour and the combo type of the series that followed it —
 * a chart that now says something different, from a keystroke whose entire
 * promise is that it changes nothing.
 *
 * Transpose was worse: its `reset` branch empties both arrays, and undo brought
 * the cells back to an empty palette with no way to recover but re-importing
 * the original JSON.
 *
 * The unit of undo is now the whole thing an edit changes. Serialising is also
 * the deep copy this needs — `seriesMeta[i].colors` is spliced in place.
 */
function snapshotText(): string {
  return JSON.stringify({
    cells: state.sheet.cells,
    seriesColors: state.seriesColors,
    seriesMeta: state.seriesMeta,
  });
}
/**
 * The swatch whose pick is the history's NEWEST step, while a drag of its picker
 * may still be extending it; -1 when no pick is open.
 */
let colourStep = -1;
function snapshot(): boolean {
  colourStep = -1;
  const snap = snapshotText();
  if (history[history.length - 1] === snap) return false;
  history.push(snap);
  if (history.length > 100) history.shift();
  redoStack.length = 0;
  return true;
}
/**
 * A colour pick is an undo step.
 *
 * The snapshot holds `seriesColors`, so it WAS part of history — but only as
 * cargo on the datasheet's steps. A pick made after the last edit was not a step
 * of its own, and Ctrl+Z restored the colours of the snapshot before it: the cell
 * edit came back and the colour went with it, silently, and Ctrl+Y returned the
 * cell and not the colour because the redo entry predates the pick.
 *
 * A native picker fires `input` continuously while it is dragged, and a step per
 * event would push the datasheet's own history out of its 100 entries in one drag
 * — so the events of one drag extend ONE step. The picker's `change` closes it.
 */
function recordColourPick(i: number) {
  if (colourStep === i && history.length > 1) history[history.length - 1] = snapshotText();
  else if (snapshot()) colourStep = i;
}
/** The picker is let go: the next pick on the same swatch is a step of its own. */
function endColourPick() {
  colourStep = -1;
}
/** The colour a series' swatch shows: its own pick, else the palette's colour for its position. */
function swatchColour(i: number, palette: string[]): string {
  return state.seriesColors[i] ?? palette[i % palette.length];
}
/**
 * Start a fresh undo timeline at the current sheet — the same baseline boot
 * establishes, re-established for each newly loaded chart. Without it Ctrl+Z
 * replayed the previous chart's cells into the new one.
 */
function resetHistory() {
  history.length = 0;
  redoStack.length = 0;
  colourStep = -1;
  history.push(snapshotText());
}
function restore(snap: string) {
  const { cells, seriesColors, seriesMeta } = JSON.parse(snap) as {
    cells: string[][];
    seriesColors: AppState["seriesColors"];
    seriesMeta: AppState["seriesMeta"];
  };
  colourStep = -1;
  state.sheet = { cells };
  state.seriesColors = seriesColors;
  state.seriesMeta = seriesMeta;
  sheetApi.setSheet(state.sheet);
  // The swatches show the colours that were just put back — and the series: an
  // undone pick left its colour on the swatch while the chart beside it had gone
  // back, and an undone "+ Row" left a picker for a series that no longer exists.
  syncSeriesSwatches();
  renderPreview();
}
/** Input types with no text of their own to undo — Ctrl+Z over them means the pane's undo. */
const NON_TEXT_INPUTS = new Set([
  ...["checkbox", "radio", "range", "button", "submit", "reset", "color", "file", "image", "hidden"],
  ...["date", "datetime-local", "month", "time", "week"],
]);

/**
 * Whether Ctrl+Z / Ctrl+Y landed in a text box that has an undo of its own.
 *
 * The listener below sits on `document` and answered every Ctrl+Z in the pane: in
 * the Agenda box, the JSON box, the chart title, the template name, a KPI or flow
 * field it reverted the DATASHEET by a step and cancelled the keystroke, so the
 * text the user was typing was not undone and their data changed on a tab they
 * were not looking at. With "Auto-update chart" on, `restore` ends in
 * `renderPreview` and the reverted data reached the slide too. Redo did the same.
 *
 * Only a text box is exempt. The grid's own cells are not: their edits ARE the
 * pane's history (`snapshot` runs on every `input`), so the grid keeps the pane's
 * undo and a native one there would fight it. And everywhere the page has no text
 * to undo — a checkbox, a select, a button, the page itself — the shortcut still
 * means "undo the last datasheet edit", which is what the README promises.
 */
function ownsTextUndo(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement) || target.closest("#datasheet")) return false;
  if (target.isContentEditable || target instanceof HTMLTextAreaElement) return true;
  return target instanceof HTMLInputElement && !NON_TEXT_INPUTS.has(target.type);
}
document.addEventListener("keydown", (e) => {
  if (!(e.ctrlKey || e.metaKey) || ownsTextUndo(e.target)) return;
  if (e.key === "z" && history.length > 1) {
    e.preventDefault();
    redoStack.push(history.pop()!);
    restore(history[history.length - 1]);
  } else if (e.key === "y" && redoStack.length) {
    e.preventDefault();
    const snap = redoStack.pop()!;
    history.push(snap);
    restore(snap);
  }
});

sheetApi = mountDatasheet(
  $("datasheet"),
  state.sheet,
  (sheet) => {
    state.sheet = sheet;
    snapshot();
    // After the structure handler below, which the grid calls first: the pickers
    // are positional, and the series colours they show have just been moved.
    syncSeriesSwatches();
    renderPreview();
  },
  // seriesColors / seriesMeta are POSITIONAL, so a row or column the grid
  // splices in or out has to move them too — otherwise every series below the
  // edit inherits its neighbour's colour and combo type, and a routine
  // datasheet edit silently changes what the chart draws.
  (change) => {
    // A list or nothing: see `stateFromConfig`. One bad field must not abort a
    // grid edit half-way.
    const listsOf = (m: AppState["seriesMeta"][number]) =>
      [m?.colors, m?.days].filter((l) => Array.isArray(l)) as (string | number | null)[][];
    switch (change.kind) {
      case "series-insert":
        state.seriesColors.splice(change.index, 0, undefined);
        state.seriesMeta.splice(change.index, 0, undefined);
        break;
      case "series-remove":
        state.seriesColors.splice(change.index, 1);
        state.seriesMeta.splice(change.index, 1);
        break;
      case "category-insert":
      case "category-remove":
        // Per-point colours are indexed by CATEGORY, so they follow the column.
        for (const m of state.seriesMeta) {
          for (const list of listsOf(m)) {
            if (change.kind === "category-insert") list.splice(change.index, 0, null);
            else list.splice(change.index, 1);
          }
        }
        break;
      case "reset":
        // A transpose turns series into categories: no positional mapping survives.
        state.seriesColors = [];
        state.seriesMeta = [];
        break;
    }
  },
  // The sheet's own voice — today only the European-paste reading, which
  // rewrites the user's cells and therefore has to say so.
  //
  // "none", not "ok" and not "busy". Not "ok" because a green tick over a
  // reinterpretation of the user's numbers reads as confirmation rather than as
  // the flag it is. Not "busy" either, which was the first choice here and was
  // picked for its colour without reading what it DOES: "busy" un-hides the
  // progress bar and skips the settled count, so the pane would have implied
  // work in flight for a paste that had already finished. A neutral hint says
  // the one true thing — this happened, look at it — and claims nothing else.
  (message, params) => note(message, "none", params),
);
snapshot();

const titleInput = $("chart-title") as HTMLInputElement;
titleInput.value = state.title;
titleInput.addEventListener("input", () => {
  state.title = titleInput.value;
  renderPreview();
});
wireTabs();
wireActionsMenu();
document.getElementById("type-search-input")?.addEventListener("input", applyTypeFilter);
optionsHost.addEventListener("change", updateGroupCounts);
/**
 * THE REMEMBERED PICTURE PREFERENCE, SHOWN.
 *
 * `state.renderImage` is seeded from storage when the pane boots, but the only
 * place the checkbox is synced from state is `applyConfig` — which runs when a
 * chart is LOADED, not at startup. Without this line the pane would open with
 * the preference on and the box unticked: it would insert pictures while
 * telling the user it was drawing shapes, which is a worse fault than not
 * remembering the choice at all.
 *
 * Found by the test for the preference, not by reading the code.
 */
{
  const renderBox = document.getElementById("render-image") as HTMLInputElement | null;
  if (renderBox) renderBox.checked = state.renderImage;
}
renderGallery();
renderOptions();
renderPreview();
renderActionState();

$("download").addEventListener("click", () => {
  const cfg = currentConfig();
  const svg = sceneToSvg(buildChart(cfg), { background: canvasColor(cfg) });
  const blob = new Blob([svg], { type: "image/svg+xml" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = "ssf-charts.svg";
  a.click();
  URL.revokeObjectURL(a.href);
});

/** Oversample for rasterized output: 2× the scene's point size, i.e. 144 dpi.
 *  A point-for-pixel PNG looks fuzzy the moment a slide is zoomed. */
const RASTER_SCALE = 2;

/**
 * Rasterize a scene to a bare base64 PNG for `InsertOptions.pictureBase64`.
 *
 * Deliberately **transparent** — no background is painted. Shapes mode drops the
 * chart's ink straight onto the real slide with no background rect at all (see
 * `canvasColor`), so painting one here would make image mode land an opaque
 * white box over a themed or dark slide. Transparency is what keeps the two
 * modes visually interchangeable, which is the whole promise of the flag.
 *
 * The `download-png` handler below does the same SVG→Image→canvas dance but ends
 * in `toBlob` for a file download; this one ends in `toDataURL` because Office.js
 * wants base64. The shared middle is three lines, and factoring it would couple
 * an export button to the insert path for no real gain.
 *
 * Resolves with the payload after the comma; rejects on a decode failure, a
 * missing 2D context, or a `toDataURL` that hands back something that isn't a
 * PNG data URI (jsdom returns null). The caller degrades to native shapes.
 */
function rasterizeScene(scene: Scene): Promise<string> {
  const svg = sceneToSvg(scene);
  return new Promise<string>((resolve, reject) => {
    const url = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml" }));
    const img = new Image();
    img.onload = () => {
      try {
        const canvas = document.createElement("canvas");
        canvas.width = Math.round(scene.width * RASTER_SCALE);
        canvas.height = Math.round(scene.height * RASTER_SCALE);
        const ctx = canvas.getContext("2d");
        if (!ctx) throw new Error("no 2d canvas context");
        ctx.scale(RASTER_SCALE, RASTER_SCALE);
        ctx.drawImage(img, 0, 0, scene.width, scene.height);
        const uri = canvas.toDataURL("image/png");
        if (!uri || !uri.startsWith("data:image/png")) throw new Error("canvas could not encode a PNG");
        resolve(uri.slice(uri.indexOf(",") + 1));
      } catch (err) {
        reject(err instanceof Error ? err : new Error(String(err)));
      } finally {
        URL.revokeObjectURL(url);
      }
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error("the browser could not decode the chart SVG"));
    };
    img.src = url;
  });
}

/**
 * The picture payload for one insert, plus the reason there isn't one.
 *
 * `warn` is returned rather than noted here on purpose: every insert path posts
 * `phaseNote` as its first act, which would immediately overwrite a note posted
 * before the insert. The caller notes it AFTER the insert resolves, where it
 * survives — and where it counts as this action's settlement, so `guard` leaves
 * it standing instead of closing with "Done."
 */
/**
 * A picture for a scene this host cannot draw, or null when it can draw it.
 *
 * SHARED, because ELEMENTS need it too and they do not go through
 * `chartPicture` at all — they call `insertSceneIntoSlide` directly. That is
 * where the marks in question actually live: a Harvey ball is a wedge at every
 * fraction between 1% and 99% (0% and 100% are ellipses and survive, so exactly
 * the informative range is lost), and a table `[up]`/`[down]` cell is an
 * arrowhead. Shipping this on the chart path alone would have left the two
 * element kinds that need it most silently dropping their glyphs.
 */
async function pictureForUndrawableMarks(scene: Scene): Promise<{ png?: string; warn: string } | null> {
  const dropped = marksThisHostWillDrop(scene);
  if (!dropped.nodes) return null;
  const missing = dropped.what.join(" and ");
  if (!canInsertPicture())
    return {
      warn: t(
        "This PowerPoint cannot draw {missing}, and cannot insert a picture either (that needs PowerPointApi 1.8). Drawing it as shapes — {missing} will be missing.",
        { missing },
      ),
    };
  const png = await boundedRaster(scene);
  return png
    ? {
        png,
        warn: t(
          "This PowerPoint cannot draw {missing} — that needs a newer Office (PowerPointApi 1.10). Inserted as a picture so it is complete; it stays an image here.",
          { missing },
        ),
      }
    : {
        warn: t(
          "This PowerPoint cannot draw {missing}, and it could not be turned into a picture either. Drawing it as shapes — {missing} will be missing.",
          { missing },
        ),
      };
}

async function chartPicture(cfg: ChartConfig, scene: Scene): Promise<{ png?: string; warn?: string }> {
  /**
   * MARKS THIS HOST CANNOT DRAW — asked before density, because this one is
   * about the chart being WRONG rather than about the host being slow.
   *
   * Below PowerPointApi 1.10 a wedge and an arrowhead each trace and draw
   * nothing, so a pie inserts as four labels around empty space. 18 of the 123
   * shipped charts lose ink there and 8 lose their subject outright.
   *
   * DELIBERATELY NOT `wantsAutoPicture`, and the difference is the whole point:
   * that one gates on `web`, because density is what kills PowerPoint on the
   * WEB. This is the opposite host — the web reports 1.10 and never reaches
   * here, while desktop, Mac and every volume-licensed build never have it.
   * Sharing the predicate would have made this dead code on the only hosts it
   * exists for.
   *
   * A picture is the whole chart, correct, on a host that cannot draw it. The
   * message says what would have been missing and does NOT offer Explode:
   * exploding is the door back to the broken version, which is the mistake
   * `doExplode`'s own comment records the product having made once already.
   */
  if (cfg.render !== "image") {
    const undrawable = await pictureForUndrawableMarks(scene);
    if (undrawable) return undrawable;
  }

  // A chart nobody asked to rasterize, on the one host that cannot survive
  // drawing it. The densest kinds are far past what PowerPoint on the web will
  // take as shapes — violin 253, area 176, tile map 122, waffle 103 — and the
  // budget below is the same number the demo deck has always used to decide a
  // chart "too dense for this host". It used to skip those and stamp a
  // placeholder; drawing a picture is strictly better than not drawing.
  const shapes = estimateOfficeShapes(scene);
  if (
    wantsAutoPicture(shapes, {
      web: isWebHost(),
      canPicture: canInsertPicture(),
      alreadyPicture: cfg.render === "image",
    })
  ) {
    // Bounded, like every other rasterize on a rescue path. A canvas that
    // never fires `onload` does not throw and does not resolve — it simply
    // stops, and an unbounded await here hung Insert, Same Scale and the JSON
    // batch insert forever: buttons disabled, no error, no way out but
    // reloading the pane. Same Scale awaits one of these per chart, so a
    // single wedged decode froze the whole deck's operation.
    const png = await boundedRaster(scene);
    if (png)
      return {
        png,
        /**
         * THIS USED TO PROMISE SOMETHING THE PRODUCT THEN REFUSED.
         *
         * It read: `Inserted as a picture; "Explode to native shapes" turns it
         * back.` And `doExplode`, reached by the button that sentence names,
         * asks `wantsAutoPicture` with THE SAME ARGUMENTS as the branch you are
         * reading — and on the web answers "so it stays a picture. Open it on
         * the desktop app to explode it, or make the chart simpler."
         *
         * One predicate, two contradictory promises. Being told the door back
         * exists and then finding it locked is worse than never being offered
         * it, and it is the exact complaint a rival markets this whole category
         * against: "a colleague asks you to just tweak the Q3 bar, and there's
         * nothing to tweak."
         *
         * What is TRUE is better than what was promised, and was never said:
         * the picture carries the chart's config tag, so this pane can still
         * load it, change its data and restyle it. Only the conversion to
         * native SHAPES needs a host that can draw them.
         */
        warn: t(
          "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, so it went in as a picture. You can still edit it here: select it and this pane reloads its data. Turning it into native shapes needs the desktop app.",
          { shapes },
        ),
      };
    // The rescue itself failed. Drawing the shapes anyway is still better than
    // refusing the user's chart, but this is precisely the case the budget
    // exists to intercept — so say so instead of silently doing the dangerous
    // thing. It used to fall through with no message at all.
    return {
      warn: t(
        "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, and it could not be turned into a picture either. Drawing it as shapes; if PowerPoint stops responding, that is why.",
        { shapes },
      ),
    };
  }
  if (cfg.render !== "image") return {};
  if (!canInsertPicture()) {
    return {
      warn: t("This PowerPoint can't insert pictures (needs PowerPointApi 1.8) — inserted native shapes instead."),
    };
  }
  const png = await boundedRaster(scene);
  if (png) return { png };
  console.warn("PC-IMG-RASTER could not rasterize the chart in the browser.");
  return { warn: t("Couldn't rasterize the chart — inserted native shapes instead.") };
}

/**
 * PNG export: the native-shapes output is the real deliverable, but SVG doesn't
 * render in email/chat, so a rasterized fallback earns its place. Rasterize the
 * SAME preview SVG through a canvas at 2× for a crisp bitmap. The SVG carries no
 * foreignObject or external refs, so the canvas never tags as tainted and
 * toBlob() is allowed. Best-effort: a decode failure surfaces as an error note
 * rather than a silent no-op.
 */
$("download-png").addEventListener("click", () => {
  const cfg = currentConfig();
  const scene = buildChart(cfg);
  const svg = sceneToSvg(scene, { background: canvasColor(cfg) });
  const scale = 2;
  const url = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml" }));
  const img = new Image();
  img.onload = () => {
    try {
      const canvas = document.createElement("canvas");
      canvas.width = Math.round(scene.width * scale);
      canvas.height = Math.round(scene.height * scale);
      const ctx = canvas.getContext("2d");
      if (!ctx) throw new Error("no 2d canvas context");
      ctx.scale(scale, scale);
      ctx.drawImage(img, 0, 0, scene.width, scene.height);
      canvas.toBlob((png) => {
        if (!png) {
          note("Couldn't encode the PNG on this browser.", "err");
          return;
        }
        const a = document.createElement("a");
        a.href = URL.createObjectURL(png);
        a.download = "ssf-charts.png";
        a.click();
        URL.revokeObjectURL(a.href);
      }, "image/png");
    } catch (err) {
      note("Couldn't render PNG: {error}", "err", { error: err instanceof Error ? err.message : String(err) });
    } finally {
      URL.revokeObjectURL(url);
    }
  };
  img.onerror = () => {
    URL.revokeObjectURL(url);
    note("Couldn't render the preview to PNG.", "err");
  };
  img.src = url;
});

/**
 * Encode the current chart into a shareable deep link. The config rides in the
 * URL hash (base64 of the JSON) so it never hits a server log, and the hash is
 * decoded on boot — reopening the exact chart on the hosted gallery. Round-trips
 * are UTF-8-safe via encodeURIComponent before btoa.
 */
const CONFIG_HASH = "#c=";
$("copy-link").addEventListener("click", async () => {
  const json = JSON.stringify(currentConfig());
  const link = location.origin + location.pathname + location.search + CONFIG_HASH + btoa(encodeURIComponent(json));
  try {
    await navigator.clipboard.writeText(link);
    note("Shareable chart link copied to the clipboard.", "ok");
  } catch {
    // Clipboard blocked (no permission / not focused): drop the link into the
    // JSON box so it can still be copied by hand.
    ($("json-io") as HTMLTextAreaElement).value = link;
    note("Clipboard blocked — the link is in the JSON box, copy it from there.", "err");
  }
});

/** Cascading default insert position so repeated inserts don't pile up. */
let insertOffset = 0;

/** Where a chart starts on a slide, before anything on it moves it. */
const INSERT_ORIGIN = { left: 60, top: 90 };

/** Where a new chart went, at what size, and whether the rule had to move or shrink it. */
interface Placed {
  left: number;
  top: number;
  width: number;
  height: number;
  shrunk?: boolean;
  moved?: Placement["moved"];
}

/**
 * Where a NEW chart goes on the slide the user is looking at, and at what size.
 * Shared by the single insert and the batch insert's fallback, so the two cannot
 * disagree about what "placed" means.
 *
 * Beside or below whatever is already on the slide, shrunk into the space left if
 * it will not fit at full size. A fixed 14pt cascade against a 480x300 chart
 * overlapped the previous one by better than 90%, which is what "they are built
 * on top of each other" looked like. The cascade survives as the last resort, for
 * a slide with room in neither direction.
 *
 * The slide's real size, not an assumed one: whether a second chart can sit
 * beside the first is entirely a question about the width, and a 4:3 deck is
 * 240pt narrower than the 16:9 this used to take for granted.
 *
 * A host that will not describe the slide gets the cascade, and gets it HERE
 * rather than inside `placeChart`. `placeChart` cannot tell the difference: an
 * empty `occupied` means "there is room everywhere", so `placeBeside` succeeds on
 * its first pass and returns the origin unmoved, and its `fallback` argument is
 * never reached. Two inserts onto a slide the host would not read therefore
 * landed on exactly the same point — the pile this whole rule exists to prevent,
 * and worse than the fixed cascade it replaced. A real host refused every shape
 * read on a whole deck.
 *
 * The ENGINE's clamp, not `??`. A config arrives from the JSON box, a saved
 * template, a shape tag written in another deck and the skill's caller, so
 * `width` is a number in the types and anything at all in practice — `??` passes
 * NaN, Infinity, 0 and negatives straight through. `placeChart` then shrinks a
 * NaN width to fit and hands back 882 points, which is wider than the slide and
 * finite enough to survive every check after it.
 *
 * `occupied` is handed back for the slow-insert offer, which prices the slide
 * from the read this already made. `null` means the host would not say.
 */
async function placeOnCurrentSlide(
  cfg: ChartConfig,
): Promise<{ at: Placed; occupied: Awaited<ReturnType<typeof getSlideShapeBounds>> }> {
  const size = {
    width: clampDim(cfg.width, DEFAULT_SIZE.width),
    height: clampDim(cfg.height, DEFAULT_SIZE.height),
  };
  const occupied = await getSlideShapeBounds();
  const cascade = { left: INSERT_ORIGIN.left + insertOffset, top: INSERT_ORIGIN.top + insertOffset };
  const at: Placed = occupied
    ? placeChart(occupied, size, INSERT_ORIGIN, cascade, await slideSize())
    : { ...cascade, ...size, shrunk: false, moved: "cascade" };
  insertOffset = (insertOffset + 14) % 84;
  return { at, occupied };
}

/**
 * Say which host phase we are in. A stalled Office.js sync never throws — it
 * simply never settles — so "Working…" alone cannot tell a slow host from a
 * dead one. Naming the phase makes a stall legible: whatever it says last is
 * where it stopped.
 */
function phaseNote(phase: InsertPhase, detail?: string) {
  const said: Record<InsertPhase, string> = {
    context: "opening PowerPoint…",
    queue: "building shapes…",
    commit: "sending to PowerPoint…",
    group: "grouping…",
    done: "done",
  };
  // The phase word is itself a catalogue key; the detail (a dynamic id) trails
  // untranslated in parentheses.
  note("Working… {phase}", "busy", { phase: t(said[phase]) + (detail ? ` (${detail})` : "") });
}

async function doInsert(asNew: boolean) {
  hostWorkStarted();
  // Whether this was an UPDATE when it was asked for — read now, before it waits
  // for a turn. See `runInsert`.
  const updating = !asNew && state.editTarget !== null;
  try {
    return await inWriteTurn(() => runInsert(asNew, updating));
  } finally {
    hostWorkFinished();
  }
}

async function runInsert(asNew: boolean, updating = false) {
  let cfg = currentConfig();
  // The chart this action works on, read BEFORE its first await and carried
  // through every one after it. `state.editTarget` is whatever the pane holds
  // NOW, and the pane keeps moving while the host works — see `paneStillHolds`.
  // Reading it after `await chartPicture` sent the config of the chart the
  // action began with to whichever chart the user had loaded in the meantime.
  const began = state.editTarget;
  // The size the pane held then, for the same reason: see `adoptKeptSize` below.
  const sizeAtStart = { width: state.width, height: state.height };
  /**
   * AN UPDATE THAT WAITED FOR ITS TURN AND FOUND NO CHART TO UPDATE IS OVER, NOT A
   * NEW INSERT.
   *
   * The queue (`inWriteTurn`) makes a clicked Update wait behind an auto-update's
   * write and read the pane — config and target — only when its turn comes, so it
   * writes to the chart the write ahead of it returned and not the one that write
   * replaced. But "no target" decides update-versus-insert just below, and the
   * write ahead can end by clearing the target with the chart still on the slide:
   * lost its settings, swapped, duplicated, redrawn untagged. The click then fell
   * through to the new-chart branch and put a SECOND copy next to it (26 shapes
   * and two tagged charts where there had been 13 and one), over the note that
   * explained what the first write had done, with the button reading "Insert into
   * slide". The timer got its own guard for exactly this (`maybeAutoUpdate`);
   * a click that was already queued had none.
   *
   * Nothing is said here: the write ahead ended with a note of its own, and it
   * is the one that says why the chart cannot be updated any more. The person
   * presses Insert again if they want a new one.
   */
  if (!asNew && updating && !began) {
    trace("pane", "queued update dropped: the write before it left no chart to update");
    return;
  }
  if (!asNew && began) {
    const scene = buildChart(cfg);
    const { png, warn } = await chartPicture(cfg, scene);
    // Adopt the target the update hands back. Every shape was replaced, so the
    // one we just used is dead: keeping it made the SECOND update resolve a
    // shape id that no longer existed, get filtered out as "the user deleted
    // this chart", and do nothing — silently. With auto-update on, that meant
    // only the first debounced push ever landed.
    const { next, swapped, duplicated, picture, recovered } = await updateChartResilient(scene, began, {
      tagData: JSON.stringify(cfg),
      pictureBase64: png,
    }).catch((err: unknown) => {
      // AN UPDATE THAT THROWS AFTER ITS DELETE HAS NO CHART LEFT TO COME BACK TO.
      // `wreckageOf` is the proof: the renderer attaches it only once the old
      // shapes' delete has committed, and `updateChartResilient` has swept what
      // the redraw drew before it rethrows. The target still names the shape
      // that delete removed, so the next push resolved a dead id and said "that
      // chart is no longer on the slide" — after `guard` had said "Failed", or,
      // for a Stop, that anything drawn was kept. A throw WITHOUT wreckage is a
      // host that refused before touching the chart, whose target is still good.
      if (wreckageOf(err)) dropTarget(began);
      throw err;
    });
    if (duplicated) {
      // Both slides hold the chart: the rebuilt one and the original PowerPoint
      // would not remove. Nothing here can safely pick one — deleting the wrong
      // slide loses the user's notes or transitions — so name it and let them.
      dropTarget(began);
      note(
        "Rebuilt that slide, but PowerPoint would not remove the original — the chart is now on two slides. Delete whichever you don't want.",
        "err",
      );
      return;
    }
    if (swapped) {
      // The chart is on a NEW slide, so the old target is dead. Say so rather
      // than leaving a stale target that makes every later push no-op.
      dropTarget(began);
      // Say what was LOST, not just what was done.
      //
      // A swap replaces the slide: the chart comes back, and anything the
      // slide carried that is not a shape does not. Speaker notes, the
      // transition, animations, slide-level formatting. The guard in front of
      // this checks the slide holds no other SHAPES, and that is all it can
      // check — Office.js offers no way to read notes at all (office-js#3269,
      // in backlog), so the add-in cannot see what it is about to discard and
      // cannot ask first.
      //
      // Which leaves telling the user afterwards. Losing a slide's notes is
      // survivable if you know it happened and silent data loss if you do not,
      // and this is the whole difference between the two.
      note(
        "Rebuilt that slide — PowerPoint would not redraw it in place. The chart is back, but the slide was " +
          "REPLACED, so any speaker notes, transition or animation on it are gone (undo restores them). " +
          "Select the chart to keep editing.",
        "err",
      );
      return;
    }
    if (next?.lost) {
      // Redrawn, and not something the pane can come back to. Two different
      // reasons, and neither may be kept as the live edit target: an untagged
      // chart cannot be re-opened at all, and a target whose shape id was never
      // read back names the shape this very update deleted — pushing to it
      // again would resolve a dead id, or a group member, and draw a second
      // chart over the first.
      //
      // Both used to print "Done." in green over a chart that was quietly no
      // longer editable, and the `no-config` half is the one a real host
      // produced: four charts in one run lost their config tag and nothing
      // said so.
      dropTarget(began);
      note(
        next.lost === "no-config"
          ? "Redrawn, but PowerPoint would not save the chart's settings back onto it — it is no longer editable " +
              "from the pane. Undo (Ctrl+Z) restores the version that was."
          : "Redrawn, but PowerPoint would not say where the new chart landed, so the pane has lost track of it. " +
              "Click the chart and press Edit it to carry on.",
        "err",
      );
      return;
    }
    if (next) {
      // Only while the pane still shows THIS chart. Adopting `next` over a chart
      // the user opened mid-write re-pointed the pane, now showing B, at A's
      // redrawn shape — and the next push, manual or the timer's, wrote B's
      // config over A and never touched B.
      if (paneStillHolds(began)) {
        state.editTarget = next;
        // …and the size it was redrawn at, if the person had resized the chart,
        // unless they TYPED a size while this ran: that is a pending edit like
        // any other, and Explode learned to keep it (`keepPaneThroughExplode`).
        // Adopting over it lost the typed size, and with Auto-update on the
        // push the typing armed then sent the kept size instead.
        if (state.width === sizeAtStart.width && state.height === sizeAtStart.height) adoptKeptSize(next);
      }
      /**
       * THREE FACTS, AND TWO OF THEM USED TO BE UNREACHABLE.
       *
       * `updateChartResilient` returns `{ next, picture, recovered }` together
       * (see its `return { next, picture: true, recovered: !!wreckage }`), but
       * this ladder returned on the first match. So `recovered` — the chart was
       * DESTROYED by the failed in-place update and redrawn from scratch — was
       * only ever said when `next` was null, and the `warn` explaining a
       * too-dense chart was swallowed by an `else if` whenever the ladder had
       * fallen to a picture.
       *
       * `recovered` leads: "your chart was destroyed and rebuilt" outranks how
       * it was drawn, and it is the one a user would want to know about their
       * own document.
       *
       * The standalone `if (recovered)` below is untouched — it still handles
       * the `next === null` case it was written for, and its comment explains
       * why that case must be told apart from "gone".
       */
      const setbacks = [
        recovered && t("PowerPoint would not redraw that chart in place, so it was redrawn from scratch."),
        picture && !png && t("Drawn as a picture — PowerPoint would not redraw the shapes."),
      ].filter((s): s is string => !!s);
      const said = insertOutcomeSentence(setbacks, warn ? t(warn) : "");
      if (said) note(said, "err");
      return;
    }
    if (recovered) {
      // The chart IS on the slide — redrawn from scratch after the in-place
      // update destroyed it — the host just would not tag it, so there is no
      // target to keep editing from. Distinguishing this from "gone" is the
      // whole point: telling the user to insert it again would give them two.
      dropTarget(began);
      note("Redrawn as a picture — PowerPoint would not redraw it in place. Select the chart to keep editing.", "err");
      return;
    }
    // null means the target slide or shape is gone — nothing was written. The
    // caller's guard saw an unchanged note and printed "Done." in green, and the
    // stale target kept the button reading "Update chart", so every later push
    // (including every auto-update) no-opped just as silently. Say so, and fall
    // back to inserting a new chart.
    dropTarget(began);
    note("That chart is no longer on the slide — insert it again.", "err");
    return;
  }
  // New chart: use the selected placeholder's bounds when one is selected.
  const { bounds, empty: nothingSelected } = await readInsertSelection();
  const intoPlaceholder = !!bounds && bounds.width > 40 && bounds.height > 40;
  // Read the selection, then let go of it — see `dropShapeSelection`.
  //
  // Two published web bugs fire on exactly this flow, and both need a shape to
  // still be selected while we draw: office-js#2775 deletes the selected shape
  // when a text box is added (every chart here has text boxes), and
  // office-js#3698 refuses a picture insert while one is selected (this same
  // call inserts a picture for a chart too dense to draw). The bounds have
  // already been read by this line, so nothing downstream wants the selection.
  //
  // Not when that read ANSWERED with nothing selected: there is nothing to let go
  // of, and the drop is 760-876ms. Any other outcome (no answer, an error, a
  // chart, one shape, several) still drops. `readInsertSelection` says what the
  // skip trusts, and office-js#4222 is what it cannot rule out.
  if (!nothingSelected) await dropShapeSelection();
  // Where the chart goes, and at what size — decided BEFORE the scene is built,
  // because both branches can change the size and the raster has to be of the
  // scene that sizes the picture's rect. A raster of a differently-sized scene
  // is a stretched chart.
  // `moved` is absent on the placeholder branch, and deliberately: the user
  // picked that position themselves, so there is nothing to report about it.
  // Hoisted so the slow-insert offer below can price the target slide from the
  // read this path already makes. `null` means the host would not say.
  let occupied: Awaited<ReturnType<typeof getSlideShapeBounds>> = null;
  let at: Placed;
  if (intoPlaceholder) {
    at = { left: bounds.left, top: bounds.top, width: bounds.width, height: bounds.height };
  } else {
    // Nothing selected, so the chart has to be placed — see `placeOnCurrentSlide`.
    ({ at, occupied } = await placeOnCurrentSlide(cfg));
  }
  cfg = { ...cfg, width: at.width, height: at.height };
  const scene = buildChart(cfg);
  /**
   * THE SLOW-INSERT OFFER. Adding to a loaded slide costs several times what
   * the same chart costs on an empty one, and nothing used to say so — the pane
   * simply looked hung for half a minute.
   *
   * Offered on `worthOwnSlide`, not on `isSlowInsert`. Slow is not the same as
   * worth moving: a big chart is slow on a blank slide too, and offering a new
   * slide there would cost a slide and save nothing.
   *
   * Priced from `occupied`, the read this path ALREADY made to place the chart.
   * No second host call: an earlier draft added one, and duplicating a read the
   * insert had just done is the "adding counting sites moves the baseline"
   * mistake this repo warns about.
   *
   * `occupied === null` means the host would not say. Treated as UNKNOWN rather
   * than empty and left silent: a warning that fires because a read failed is
   * worse than one that never fires.
   *
   * That guard is INTENT, not protection, and the mutation check is what said
   * so. Pricing a refused read as an empty slide instead leaves every test
   * green and cannot be caught by any — `worthOwnSlide(n, 0)` is false for
   * every n, since the empty-slide estimate is never at most half of itself, so
   * "unknown" and "empty" reach the same silence by different routes. It is
   * kept because the day this rule stops being a ratio against the empty-slide
   * cost, the two stop agreeing and the difference becomes real.
   */
  let ownSlideId: string | undefined;
  /**
   * WHAT WENT WRONG ON THE WAY, collected rather than posted.
   *
   * `note()` is one slot and the last write wins, so a setback posted here was
   * destroyed by `phaseNote` moments later — the insert's first act is a busy
   * note into the same element, which is why "After the insert, never before"
   * is already written down further down this function. The user's chosen route
   * had failed and the pane told them only the outcome.
   *
   * AN ARRAY, NOT A STRING, because two can stack: the generated-slide fallback
   * leaves `pricedShapes` at 1, and one shape onto a slide already holding
   * fifty-odd still prices past `SLOW_INSERT_MS` — so the own-slide offer fires
   * after it and can fail too. Two failed routes are one bad host, and the user
   * should hear about both.
   *
   * Translated at PUSH time: the first carries an interpolated count, so it has
   * stopped being a catalogue key by the time it is composed. See
   * `insertOutcomeSentence`.
   */
  const setbacks: string[] = [];
  const sceneShapes = estimateOfficeShapes(scene);
  /**
   * THE PICTURE IS DECIDED BEFORE THE OFFER, because the offer quotes a TIME and
   * the time depends on it.
   *
   * `chartPicture` used to run twenty lines below this, after the question had
   * already been asked and answered. So a user who had ticked "Insert as
   * picture" — a checkbox that has shipped for some time — was told a violin
   * onto a sixty-shape slide "takes about 7 minutes", when what was about to
   * happen was one `setImage` and one sync. The sentence was describing an
   * insert the pane had already decided not to perform.
   *
   * Rasterising first costs about 700ms before the question appears. That is the
   * price of the number being true.
   */
  let pic = await chartPicture(cfg, scene);
  // WHAT WILL ACTUALLY BE INSERTED, not what the scene contains. A picture is
  // one shape and one sync — `wantsPicture` in the renderer takes that path on
  // the PAYLOAD, so `png` being present is the honest test, not `cfg.render`.
  const pricedShapes = pic.png ? 1 : sceneShapes;
  /**
   * THE BUDGET FORCED A PICTURE — so ask, instead of just doing it.
   *
   * Guarded on `pic.png` and on the budget predicate together: this is only the
   * charts the renderer refused to draw here, not every picture. A user who
   * ticked "Insert as picture" asked for one and is not questioned about it,
   * which is why `cfg.render !== "image"` is part of the test.
   *
   * See `offerNativeInsteadOfPicture` for the measurements and for why the
   * choice is put to the user rather than taken for them.
   */
  if (
    pic.png &&
    cfg.render !== "image" &&
    canInsertSlidesFromBase64() &&
    wantsAutoPicture(sceneShapes, { web: isWebHost(), canPicture: canInsertPicture(), alreadyPicture: false }) &&
    (await offerNativeInsteadOfPicture(sceneShapes)) === "own-slide"
  ) {
    note("Building a slide for it…", "busy");
    const landed = await chartOnItsOwnSlideAsFile(scene, cfg);
    if (landed === 1) {
      dropTarget(began);
      note("Added on a slide of its own, as editable shapes. Select it and this pane reloads its data.", "ok");
      return;
    }
    // ANY other outcome falls through to the picture, which is the floor. A
    // landed count that is not exactly 1 means the host took something other
    // than what was handed over, and `insertSlidesFromPptx` measures that from
    // a before-and-after slide count rather than trusting the call not to throw.
    setbacks.push(
      t("Could not add the slide{took} — inserting here as a picture.", {
        took: landed > 1 ? ` (the host took ${landed})` : "",
      }),
    );
  }
  if (occupied && worthOwnSlide(pricedShapes, occupied.length)) {
    const choice = await offerOwnSlide(
      occupied.length,
      // Offer the switch only when there is something to switch TO: a host that
      // can rasterise, and a chart not already going in as one.
      !pic.png && canInsertPicture(),
    );
    if (choice === "picture") {
      // The user chose it here rather than in the pane, so the CONFIG changes —
      // both auto-picture guards downstream test `cfg.render === "image"`
      // literally, and a sibling flag would slip past them.
      cfg.render = "image";
      pic = await chartPicture(cfg, scene);
      // NAMES THE CHOICE ONLY. `chartPicture` always returns a `warn` on this
      // path ("Couldn't rasterize the chart — inserted native shapes instead."),
      // and the old wording here repeated it almost verbatim — composing the two
      // would have said the same thing twice. This says which choice failed and
      // lets the outcome carry the remedy.
      if (!pic.png) setbacks.push(t("Could not render the picture you chose."));
    }
    if (choice === "own-slide") {
      note("Adding a slide…", "busy");
      // `null` when the host dropped the add even after `addSlides` retried. The
      // chart then goes where the user originally asked — slowly, but it goes.
      // Losing the offer is a nuisance; losing the chart is not acceptable.
      ownSlideId = (await addSlideForChart()) ?? undefined;
      if (!ownSlideId) setbacks.push(t("Could not add a slide — inserting here instead."));
    }
  }
  // PLACEMENT IS RECOMPUTED FOR AN EMPTY SLIDE. `at` was cascaded around the
  // shapes on the CROWDED slide, so carrying it over would drop the chart into
  // a corner of a blank one for no reason — offset from obstacles that are not
  // there.
  const place = ownSlideId ? { left: 60, top: 90 } : { left: at.left, top: at.top };
  // Rendered ABOVE, before the offer, so the time it quoted could be true. Not
  // re-rendered here: a second rasterise of the same scene is 700ms spent to
  // produce the same bytes.
  const { png, warn } = pic;
  const inserted = await insertSceneIntoSlide(
    scene,
    { tagData: JSON.stringify(cfg), ...place, pictureBase64: png, ...(ownSlideId ? { slideId: ownSlideId } : {}) },
    phaseNote,
  );
  // Insert as new lets go of the chart it copied, so the next push cannot
  // overwrite it — but only while the pane still shows that chart. A new chart
  // takes seconds to draw; clearing whatever the pane holds when it ends turned
  // a chart opened meanwhile into "Insert into slide", and its next push put a
  // duplicate on the slide. A plain Insert began with no target, so it clears
  // nothing.
  dropTarget(began);
  // After the insert, never before: phaseNote would have overwritten it.
  //
  // A chart with no config tag is on the slide and is not an SSF chart: click
  // it and the pane says so, reopen the deck and the settings are gone for
  // good. The renderer has always known — `groupAndTagAll` returns `tagged` —
  // and this path threw the whole return away, so `guard()` printed "Done." in
  // green over it. The demo path has a repair pass for exactly this; the
  // everyday insert has none, which makes saying so the only thing left.
  /**
   * CHOSEN HERE, POSTED ONCE BELOW, so a setback can lead it.
   *
   * Same four conditions and the same texts as before — only the verb changed,
   * from posting to assigning. `undefined` is the fourth outcome and always
   * was: an ordinary insert with nothing to report.
   */
  let outcome: { text: string; status: "ok" | "err" } | undefined;
  if (inserted?.lost === "no-config")
    outcome = {
      text:
        "The chart is on the slide, but PowerPoint would not save its settings onto it — the pane cannot re-open " +
        "this one. Insert it again if you need to keep editing it.",
      status: "err",
    };
  else if (warn) outcome = { text: warn, status: "err" };
  // Say where it went as well as whether it was scaled. A chart that appears
  // BESIDE the last one rather than under it is the one placement outcome a
  // user has no reason to expect, and silence about it reads as the add-in
  // having put the chart somewhere at random.
  else if (at.moved === "beside")
    outcome = {
      text: at.shrunk
        ? "Placed beside the last chart and scaled to fit — drag or resize it as you like."
        : "Placed beside the last chart — drag or resize it as you like.",
      status: "ok",
    };
  else if (at.shrunk)
    outcome = { text: "Scaled to fit the space left on the slide — drag or resize it as you like.", status: "ok" };
  /**
   * SETBACK FIRST, and RED whenever there is one.
   *
   * A setback beside an "ok" placement is an error overall — the user's choice
   * did not happen, and reporting that in green is the defect this replaces.
   *
   * The outcome is translated HERE and the setbacks were translated at push
   * time, so `insertOutcomeSentence` only joins. Passing the joined string to
   * `note` is safe precisely because both halves are already localised: `t()`
   * misses on the join and returns it unchanged, which is the documented
   * fallback rather than an accident.
   *
   * THE THIRD BRANCH IS LOAD-BEARING. A setback with no outcome must still
   * post, or nothing settles and `guard` paints "Done." in green over a
   * failure — which is worse than the bug being fixed. It is also the case that
   * used to end on "Working… done" in busy blue, because the setback settled,
   * suppressed "Done.", and left the phase note as the last thing written.
   */
  const said = insertOutcomeSentence(setbacks, outcome ? t(outcome.text) : "");
  if (said) note(said, setbacks.length || outcome?.status === "err" ? "err" : "ok");
}

/** What one Insert batch did, counted — everything its single note reports. */
interface BatchOutcome {
  /** Charts that reached the deck. */
  landed: number;
  /** Of those, the ones that went on the user's own slide because no slide could be added. */
  crowded: number;
  /** Charts that could not be inserted: where they stood in the list, their title, and why. */
  skipped: { n: number; title: string; why: string }[];
  /** Skipped charts whose slide had already been added when they failed. */
  stranded: number;
  rescued: number;
  degraded: number;
  /**
   * Of the landed charts, the ones the renderer drew but could not tag
   * (`lost`): on the slide, and no longer SSF charts. Counted in `landed` too.
   */
  uneditable: number;
  /** Stop was pressed. The counts are then not a verdict, and `guard` words the stop. */
  stopped: boolean;
}

/**
 * Insert each chart in `configs` on a slide of its own, fitted to it, and count
 * what became of every one.
 *
 * THE BATCH HAD NO PLACEMENT AT ALL. It handed every chart to the renderer
 * with no left or top, and the renderer's default origin is (60, 90) —
 * so a pasted array of N charts drew N charts on the same point, and one wider
 * than the slide ran 240pt off a 4:3 edge. The single insert had been given the
 * whole rule ("they are built on top of each other", a2078a6) and this handler
 * predates it. Each chart now gets a slide of its own, which is what makes a
 * batch legible, and the single insert's own rule on it: `placeChart` on an
 * empty slide, which keeps the origin and shrinks a chart the slide cannot hold.
 *
 * WHERE NO SLIDE CAN BE ADDED, the chart goes where the user is, placed by
 * `placeOnCurrentSlide` — the single insert's fallback, for the same reason it
 * has one: this host DROPS `slides.add()` calls, and losing the chart is worse
 * than losing the slide. Counted, and said.
 *
 * ONE CHART THAT CANNOT BE INSERTED DOES NOT END THE BATCH. The loop had no
 * per-item isolation, so the first config to throw — one with no `data`,
 * which `normalizeData` refuses on purpose "so a batch isolates a bad chart" — or
 * the first insert the host refused ended it with every earlier chart already on
 * the deck, every later one untried, and "Failed: …" over the lot. The natural
 * retry then inserted the earlier ones a second time. `render-batch.mjs` and the
 * skill's `render-pptx.mjs` isolate each config; so does the demo deck ("fails
 * ALONE and is reported") and Same Scale ("reached {n} of {total}"). This is the
 * one batch that did not.
 *
 * BUILT BEFORE THE SLIDE IS ADDED, so the commonest reason to skip — a config
 * that cannot be built — leaves no blank slide behind. A host failure after the
 * slide exists can, and `stranded` counts those so the note can say.
 *
 * Only the user's Stop escapes the loop as a throw. It is not a chart that failed.
 */
async function insertChartBatch(configs: ChartConfig[]): Promise<BatchOutcome> {
  const out: BatchOutcome = {
    landed: 0,
    crowded: 0,
    skipped: [],
    stranded: 0,
    rescued: 0,
    degraded: 0,
    uneditable: 0,
    stopped: false,
  };
  if (!configs.length) return out;
  // Once: it does not change mid-batch, and a host that answers only from its
  // slow rung would otherwise charge that wait per chart.
  const slide = await slideSize();
  // As the single insert does, for the same two published bugs — see `runInsert`.
  await dropShapeSelection();
  for (const [i, c] of configs.entries()) {
    if (isStopRequested()) {
      out.stopped = true;
      break;
    }
    let slideAdded = false;
    try {
      const requested = { ...DEFAULT_SIZE, ...c };
      const size = {
        width: clampDim(requested.width, DEFAULT_SIZE.width),
        height: clampDim(requested.height, DEFAULT_SIZE.height),
      };
      let at: Placed = placeChart([], size, INSERT_ORIGIN, INSERT_ORIGIN, slide);
      let cfg: ChartConfig = { ...requested, width: at.width, height: at.height };
      let scene = buildChart(cfg);
      let pic = await chartPicture(cfg, scene);
      const slideId = (await addSlideForChart()) ?? undefined;
      slideAdded = !!slideId;
      if (!slideId) {
        at = (await placeOnCurrentSlide(requested)).at;
        if (at.width !== cfg.width || at.height !== cfg.height) {
          cfg = { ...requested, width: at.width, height: at.height };
          scene = buildChart(cfg);
          pic = await chartPicture(cfg, scene);
        }
      }
      const inserted = await insertSceneIntoSlide(scene, {
        tagData: JSON.stringify(cfg),
        left: at.left,
        top: at.top,
        pictureBase64: pic.png,
        ...(slideId ? { slideId } : {}),
      });
      out.landed++;
      // Drawn, and not an SSF chart: the single insert says so in red, and this
      // counted it as landed and said nothing. See `batchClauses`.
      if (inserted?.lost) out.uneditable++;
      if (!slideId) out.crowded++;
      // A warn WITH a png is the rescue succeeding, not failing — see the same
      // distinction in doSameScale.
      if (pic.warn && !pic.png) out.degraded++;
      else if (pic.warn) out.rescued++;
    } catch (err) {
      if (isStopped(err)) throw err;
      const why = errorText(err);
      trace("pane", "a batch chart was skipped", { chart: i + 1, why, slideAdded });
      out.skipped.push({ n: i + 1, title: typeof c?.title === "string" ? c.title : "", why });
      if (slideAdded) out.stranded++;
    }
  }
  return out;
}

/**
 * The two clauses of the batch note that are not about pictures: what was
 * inserted, and what was not.
 *
 * Only the first few skipped charts are named. The note is one line in a narrow
 * pane, and a list of fifty identical host errors is not more informative than
 * three and a count — the trace carries every one.
 */
function batchClauses(r: BatchOutcome, total: number): { base: string; setback: string } {
  const setbacks: string[] = [];
  if (!total) setbacks.push(t("The JSON box holds an empty list."));
  if (r.crowded)
    setbacks.push(
      t("{n} chart(s) went on the current slide because PowerPoint would not add a slide for them.", { n: r.crowded }),
    );
  if (r.skipped.length) {
    const named = r.skipped.slice(0, 3).map((s) => `chart ${s.n}${s.title ? ` "${s.title}"` : ""}: ${s.why}`);
    const more = r.skipped.length - named.length;
    setbacks.push(
      t("Skipped {n} — {which}.", {
        n: r.skipped.length,
        which: named.join("; ") + (more > 0 ? t("; and {more} more", { more }) : ""),
      }),
    );
  }
  if (r.stranded)
    setbacks.push(
      t("{n} slide(s) added for a skipped chart may be empty or half-drawn — delete them if so.", { n: r.stranded }),
    );
  if (r.uneditable)
    setbacks.push(
      t(
        "{n} chart(s) went in, but PowerPoint would not save their settings onto them — they are not editable from the pane. Insert them again if you need to keep editing them.",
        { n: r.uneditable },
      ),
    );
  const base = !r.landed
    ? t("Nothing inserted.")
    : r.skipped.length || r.crowded
      ? t("Inserted {n} of {total} chart(s).", { n: r.landed, total })
      : t("Inserted {n} chart(s), one per slide.", { n: r.landed });
  return { base, setback: setbacks.join(" ") };
}

/**
 * What Same Scale did, then what it cost — one sentence for one slot.
 *
 * THREE NOTES USED TO GO OUT BACK TO BACK: the applied count, then a rescued
 * clause, then a degraded clause, into a channel that holds one. Each
 * replacement re-said "Same scale applied" and dropped the numbers the one
 * before it carried, so a run with both qualifiers showed only the degraded
 * clause — losing the rescued count, the chart count and the shared max.
 *
 * The rescued charts are the ones that cost most to lose. They went in as
 * PICTURES, and "Explode to native shapes" is the way back; saying nothing
 * about them steers the user away from the one control that recovers them.
 * `pane-host-actions.test.ts` already guards that harm from the other
 * direction — "does not report a successful auto-picture rescue as a fallback
 * to shapes" — and this was the same harm by a different route.
 *
 * OUTCOME FIRST, THEN QUALIFIERS, which is why this is not
 * `insertOutcomeSentence`. That one puts setbacks first and its docstring
 * argues for it; the same join under the opposite rule would make one of the
 * two comments a lie.
 *
 * TAKES TRANSLATED TEXT. Each clause is its own catalogue key with its own
 * params, so `t()` runs at the call site and this only joins. Exported for the
 * same reason `elapsedLabel` is: so what it says can be asserted directly.
 *
 * A RESCUE IS NOT A FAILURE — the comment at the call site is emphatic that it
 * is the guard working — so only `degraded` makes this red. So does `setback`,
 * which Insert batch uses for what it skipped or could not give a slide: work the
 * user asked for that did not happen.
 */
export function sameScaleNote(parts: { base: string; rescued?: string; degraded?: string; setback?: string }): {
  text: string;
  status: "ok" | "err";
} {
  return {
    text: [parts.base, parts.rescued, parts.degraded, parts.setback].filter(Boolean).join(" "),
    status: parts.degraded || parts.setback ? "err" : "ok",
  };
}

/**
 * A tag the pane could not read, named for a person: by its title, else by
 * what the tag says it is (an agenda slide's from an old deck is
 * `kind "agenda"`), else as unreadable.
 */
function tagName(cfg: unknown): string {
  const { title, kind } = (cfg && typeof cfg === "object" ? cfg : {}) as { title?: unknown; kind?: unknown };
  if (typeof title === "string" && title.trim()) return title.trim();
  return typeof kind === "string" ? `kind "${kind}"` : t("an unreadable chart");
}

/**
 * The charts Same Scale can put on one scale, read from the tags the scan found,
 * and the sentence about the ones it could not read (empty when there were none).
 *
 * A CHART THAT CANNOT BE READ IS LEFT OUT, NOT A REASON TO STOP.
 *
 * This was one `.map(JSON.parse).map(valueExtent)` over every tagged shape in the
 * deck, so the first tag that threw ended the whole run before anything was
 * touched — "Failed: chart config has no `data` object", over a deck of twenty
 * good charts. The tag does not have to be corrupt to throw: the skill used to
 * write `POWERCHART_CONFIG` onto the agenda slides it builds, `{kind: "agenda",
 * chapters}` with no data, and a deck-wide scan lists the group as a chart. A
 * hand-edited tag (`{not json`, `null`) did the same. `valueExtent` runs
 * `normalizeConfig`, which throws on purpose for a config it cannot draw.
 *
 * A chart with no value axis (a pie) answers null and is passed over without a
 * word, as it always was; one that THROWS is named in the note.
 */
function readChartsToRescale(charts: { target: EditTarget; configJson: string }[]): {
  parsed: { target: EditTarget; cfg: ChartConfig; extent: { min: number; max: number } }[];
  skipped: string;
} {
  const unreadable = new Map<string, number>();
  const parsed: { target: EditTarget; cfg: ChartConfig; extent: { min: number; max: number } }[] = [];
  for (const c of charts) {
    let cfg: ChartConfig | undefined;
    try {
      cfg = JSON.parse(c.configJson) as ChartConfig;
      const extent = valueExtent(cfg);
      if (extent) parsed.push({ target: c.target, cfg, extent });
    } catch {
      // The same name twice is counted.
      const name = tagName(cfg);
      unreadable.set(name, (unreadable.get(name) ?? 0) + 1);
    }
  }
  const names = [...unreadable].map(([name, n]) => (n > 1 ? `${name} ×${n}` : name));
  const skipped = unreadable.size
    ? t("Skipped {n} it could not read — {which}.", {
        n: [...unreadable.values()].reduce((a, b) => a + b, 0),
        which: names.slice(0, 5).join(", ") + (names.length > 5 ? ", …" : ""),
      })
    : "";
  return { parsed, skipped };
}

/**
 * think-cell's Set Same Scale: pin every value-axis chart (in the deck, or
 * just the selected ones) to the union of their extents and re-render them.
 *
 * It rewrites charts, so it takes a turn like any other write — see
 * `inWriteTurn`. Without one an auto-update pushed straight into the batch.
 */
const doSameScale = (scope: "deck" | "selection" = "deck") => inWriteTurn(() => runSameScale(scope));

async function runSameScale(scope: "deck" | "selection") {
  // A deck-wide scan that could not see the whole deck cannot be the basis for
  // "the deck now shares one scale" — that sentence is the entire feature, and
  // it was being printed in green over a scan the code already knew was short.
  // A real host produced `unread=8 slides=8` and, later in the same run,
  // `unread=7 slides=8`; the self-test caught the consequence by re-reading the
  // deck afterwards (`1 of 6 charts carry the shared scale`) and this path,
  // which does not re-read, would have said 6 of 6.
  const scan = scope === "deck" ? await listChartsInDeck() : null;
  const charts = scan ? scan.charts : await listChartsInSelection();
  if (scan && !scanIsComplete(scan)) {
    note("Same scale needs to see the whole deck first — {gap}. Try again; nothing was changed.", "err", {
      gap: scanGap(scan),
    });
    return;
  }
  const { parsed, skipped } = readChartsToRescale(charts);
  if (parsed.length < 2) {
    note(
      [
        scope === "deck"
          ? t("Same scale needs at least two value-axis charts in the deck.")
          : t("Select two or more charts (Ctrl-click), then apply Same scale."),
        skipped,
      ]
        .filter(Boolean)
        .join(" "),
      "err",
    );
    return;
  }
  const min = Math.min(...parsed.map((c) => c.extent.min));
  const max = Math.max(...parsed.map((c) => c.extent.max));
  // One request context for the whole deck, not one per chart: each chart's
  // update costs four round-trips to PowerPoint, and awaiting them in a loop
  // made Same Scale across 20 charts eighty of them.
  // Apply the shared scale FIRST, then build. Rasterising inside the same map
  // would capture the pre-scale scene — an image chart would be re-inserted
  // showing the old axis while the pane reported success.
  const rescaled = parsed.map((c) => {
    // What the slide held before, which `followRescale` compares the pane's boxes to.
    const was = c.cfg.scale;
    c.cfg.scale = { min: min < 0 ? min : undefined, max };
    return { ...c, was, scene: buildChart(c.cfg) };
  });
  // Rasterise every image-mode chart before opening the request context — one
  // context for the whole deck is the property doSameScale exists to protect,
  // and awaiting a canvas inside it would be both slower and unsafe.
  const pictures = await Promise.all(rescaled.map((c) => chartPicture(c.cfg, c.scene)));
  // A chart whose redraw stalls has already had its old shapes deleted, so it
  // is left blank and the user has to be told which. Silence here meant a
  // deck-wide operation could quietly empty charts the user never looked at.
  const stalled: string[] = [];
  /**
   * What each stalled redraw destroyed before it gave up.
   *
   * Same Scale deletes a chart's old shapes and redraws them, per chart. A
   * redraw that stalls part-way leaves whatever it committed on the slide —
   * a few axis lines, half a series — and the single-chart path has swept
   * that since `updateChartResilient` learned to. This path never did: it
   * told the user the charts were "now empty" and left the debris sitting on
   * them, so the one operation that touches every chart in the deck was also
   * the one that left the most behind.
   */
  const wreckage: UpdateWreckage[] = [];
  /** Charts whose old shapes this batch deleted and whose redraw then failed. */
  const destroyed: EditTarget[] = [];
  /** The Stop that cut a redraw short, if one did — `guard` says what it cost. */
  let stoppedRedraw: unknown;
  let applied: UpdatedTargets;
  try {
    applied = await updateChartsInSlides(
      rescaled.map((c, i) => ({
        scene: c.scene,
        target: c.target,
        opts: { tagData: JSON.stringify(c.cfg), pictureBase64: pictures[i].png },
      })),
      (item, err) => {
        const w = wreckageOf(err);
        if (w) destroyed.push(item.target);
        if (w?.strayIds.length) wreckage.push(w);
        // A chart the USER stopped is not a chart the host refused. Its debris is
        // still swept below — stopping mid-batch leaves the same partial chart a
        // stall does — but naming it in "PowerPoint would not redraw…" would
        // blame the host for the user's own decision.
        if (isStopped(err)) {
          if (w) stoppedRedraw ??= err;
          return;
        }
        stalled.push(item.scene.title || "an untitled chart");
      },
    );
  } finally {
    // Sweep AFTER the batch, never from inside the callback. `onFailed` fires
    // within updateChartsInSlides' own request context, and `deleteShapesById`
    // opens a fresh one on purpose — the context that just stalled is precisely
    // the one that cannot be trusted to carry the repair.
    //
    // IN A `finally`, because the batch THROWS when every chart it tried failed
    // (`updateChartsInSlides` — that is the single-chart contract
    // `updateChartResilient` relies on), and a throw jumps past a sweep written
    // after the call. That is the commonest Stop there is: pressed during the
    // FIRST chart's redraw, when it is the only chart that was tried. Measured
    // against the real renderer on the fake host, that left ten shapes of a
    // half-drawn chart on the slide, the original deleted, and the pane saying
    // anything drawn was kept.
    if (wreckage.length) {
      let swept = 0;
      let strays = 0;
      for (const w of wreckage) {
        strays += w.strayIds.length;
        swept += await deleteShapesById(w.slideId, w.strayIds);
      }
      console.warn(
        `SSF Charts: same scale swept ${swept} of ${strays} shapes left by ${wreckage.length} stalled redraw(s)`,
      );
    }
    // And the pane's chart, if the batch destroyed it: its target names the shape
    // that delete removed, and a throw skips `followRescale` below.
    for (const t of destroyed) dropTarget(t);
  }
  // Before any of the early returns below: the pane's chart may have been
  // redrawn under a new id whichever way this ends.
  const paneLost = followRescale(rescaled, applied);
  // Charts the host silently declined to resolve at all.
  //
  // `updateChartsInSlides` drops those — its `live`/`alive` filters are early
  // returns rather than throws, so `onFailed` never fires and `stalled` stays
  // empty. A stalled chart IS in the returned array (it comes back with its old
  // target), so these two counts never double-report the same chart. The
  // success note used to say `parsed.length`, the charts REQUESTED, which is
  // how a run that rescaled one of six reported six with nothing else said.
  //
  // Counted on the list, not on `applied.perItem`, on purpose: the answer's
  // `null`s are these charts AND the ones a Stop came before and the ones that
  // stalled before their delete — a Stop is `guard`'s to report and a stall is
  // already in `stalled` — so counting them all would report one chart twice.
  // For a run that reaches the success and "reached n of m" notes the two agree.
  const missed = rescaled.length - applied.length;
  if (stalled.length) {
    note(
      [
        t(
          "Same scale: PowerPoint would not redraw {n} chart(s) — {which}. They are now empty; undo (Ctrl+Z) restores them.",
          { n: stalled.length, which: stalled.join(", ") },
        ),
        missed > 0 ? t("{missed} more were never reached — the deck is not on one scale.", { missed }) : "",
        skipped,
      ]
        .filter(Boolean)
        .join(" "),
      "err",
    );
    return;
  }
  // Stopped part-way: the charts that were rescaled keep their new scale and the
  // rest keep their old one, so claiming the deck is now on one scale would be
  // false. `guard()` posts the "Stopped" note; this just declines to overwrite
  // it with a success message first. A Stop that landed MID-redraw took that
  // chart with it, which "anything already drawn was kept" does not say, so the
  // stop itself goes up and `guard` words it from what it carries.
  if (isStopRequested()) {
    if (stoppedRedraw) throw stoppedRedraw;
    return;
  }
  if (missed > 0) {
    note(
      [
        t(
          "Same scale reached {n} of {total} charts — PowerPoint would not answer for the other {missed}. The deck is not on one scale; try again.",
          { n: applied.length, total: rescaled.length, missed },
        ),
        skipped,
      ]
        .filter(Boolean)
        .join(" "),
      "err",
    );
    return;
  }
  // `warn` alone is not a failure. `chartPicture` returns a warn WITH a png on
  // its SUCCESS path — the web auto-picture rescue, where a chart too dense for
  // this host was rasterised and inserted as a picture, and the warn is the
  // explanation. Counting every warn reported those in RED as "fell back to
  // native shapes", the opposite of what happened: it claimed the dangerous
  // thing had occurred when the guard against it had just worked, and steered
  // the user away from "Explode to native shapes" — the one control that turns
  // a picture back.
  const rescued = pictures.filter((p) => p.warn && p.png).length;
  const degraded = pictures.filter((p) => p.warn && !p.png).length;
  // `no-config` only. `unknown-shape` here is a chart whose settings DID land
  // (the settle wrote them) and whose new shape id was never read back: it is
  // editable by clicking it and the next Same Scale finds it, so the sentence
  // below, which ends in "Undo restores them", would send the person to revert a
  // rescale that worked.
  const uneditable = applied.filter((x) => x.lost === "no-config").length;
  // But the pane's OWN chart coming back that way is one it has just let go of
  // (see `followRescale`), and that needs saying, as Update and Explode say it.
  // `no-config` for it is already in the sentence above.
  const paneLostTrack =
    paneLost === "unknown-shape"
      ? t(
          "The chart open in the pane was rescaled, but PowerPoint would not say where it landed, so the pane has lost track of it. Click the chart and press Edit it to carry on.",
        )
      : "";
  /**
   * ONE NOTE, NOT THREE. These used to be posted one after another into a
   * single slot, so the last silently erased the others — and each opened with
   * "Same scale applied" because each was written to stand alone. Composed,
   * the base says that once and the clauses qualify it, which is why both lost
   * their prefix. See `sameScaleNote`.
   */
  const said = sameScaleNote({
    base: t("Same scale applied to {n} charts (max {max}).", { n: applied.length, max }),
    rescued: rescued
      ? t(
          '{n} chart(s) were too dense for this host and went in as pictures — "Explode to native shapes" turns them back.',
          {
            n: rescued,
          },
        )
      : "",
    degraded: degraded ? t("{n} image chart(s) fell back to native shapes.", { n: degraded }) : "",
    // Work the user asked for that did not happen: the deck is not entirely on
    // one scale, and a retry will not change that. And charts that WERE
    // rescaled and came back without their config: counted in `applied`, and
    // no longer SSF charts, so the next Same Scale cannot find them.
    setback: [
      skipped,
      paneLostTrack,
      uneditable
        ? t(
            "{n} chart(s) were rescaled, but PowerPoint would not save their settings back onto them — they are no longer editable from the pane. Undo (Ctrl+Z) restores them.",
            { n: uneditable },
          )
        : "",
    ]
      .filter(Boolean)
      .join(" "),
  });
  note(said.text, said.status);
}

/**
 * Bring the pane back in step with a Same Scale that rewrote the chart it has
 * open.
 *
 * `runSameScale` read the targets it got back for a COUNT and nothing else, so
 * the pane learned of neither thing the rescale did to its chart:
 *
 *  - The chart was REDRAWN, which gives it a new shape id (the rescale changes
 *    the scene's node structure whenever the charts' extents differ much — the
 *    ordinary case). The pane kept the old id, so its next Update resolved a
 *    shape that was gone, wrote nothing, and said "That chart is no longer on the
 *    slide — insert it again". `runInsert` and `runExplode` both adopt the target
 *    they are handed back for exactly this reason, and say so in their comments;
 *    this batch path was the one that did not.
 *  - The chart now carries a `scale`, and the pane's copy of it did not. Landed
 *    IN PLACE, the id survives and the next Update succeeds with a green "Done."
 *    — by writing the pane's pre-rescale config back, which silently undid Same
 *    Scale on the one chart the user was looking at. Only the scale is taken
 *    over: the pane may hold edits the slide has not seen, and replacing its
 *    config wholesale would throw them away.
 *
 * The list `applied` is the targets the renderer resolved, and a chart the host
 * dropped leaves a gap in it — so an entry can be matched to its chart by
 * position only where nothing was dropped. That used to be the whole deck: with
 * any chart missing anywhere the pane was left as it was, and "as it was" is a
 * dead id whenever the pane's own chart was one of those that WERE redrawn — the
 * host declining a different chart, or the user deleting one mid-run, is enough.
 * The next Update then said "That chart is no longer on the slide", flipped to
 * "Insert into slide", and pressing it put a second copy on the slide; a retry
 * of Same Scale could not help, because it matches on the id the pane no longer
 * has.
 *
 * Matching WITHIN the chart's slide settled every slide but the one with two or
 * more asked charts and a partial answer, where the list could not say which of
 * them had been dropped and the pane was left as it was, with a note that it
 * could not tell. `applied.perItem` says. It holds one answer for every chart
 * asked, in the order asked — the new target of one that was written, `null` for
 * one the renderer never touched — so the pane's chart is read off its own place
 * in it, whatever happened to the others on its slide or off it:
 *
 *  - written: the pane adopts the new target and the scale;
 *  - `null`: the pane is left alone. Its target is still live, and its copy of
 *    the config never got the scale — a chart a Stop came before used to be
 *    handed both, because the list carries it with the target it went in with;
 *  - written and spent (`lost`): the pane lets go of it.
 *
 * Matched against what the pane holds NOW rather than when this started: the
 * user may have opened another chart while it ran, and that chart's target is
 * the stale one only if it was read before its redraw.
 */
function followRescale(
  rescaled: { target: EditTarget; cfg: ChartConfig; was: ChartConfig["scale"] }[],
  applied: UpdatedTargets,
): EditTarget["lost"] | undefined {
  const i = rescaled.findIndex((c) => sameChart(c.target, state.editTarget));
  if (i < 0) return undefined;
  const back = applied.perItem[i];
  if (!back) return undefined;
  // Redrawn and not something the pane can come back to — the same two reasons
  // `runInsert` lets go of a lost target. The old id names a shape this very
  // batch deleted. Said by the caller, which is why this answers which it was:
  // let go of in silence, the button turned into Insert and the next press put
  // a second copy of the chart on the slide.
  if (back.lost) {
    dropTarget(rescaled[i].target);
    return back.lost;
  }
  state.editTarget = back;
  // The scale only over a pane that still held the slide's own, as the size is
  // (below). A scale the person typed and has not pushed, before Same Scale or
  // while it ran, is theirs: written over, the next key turned the 30 being typed
  // into 305 (the box is rewritten under the cursor).
  const scaleText = (n: number | undefined) => (n != null ? String(n) : "");
  const was = rescaled[i].was;
  if (state.scaleMin === scaleText(was?.min) && state.scaleMax === scaleText(was?.max)) {
    const scale = rescaled[i].cfg.scale;
    state.scaleMin = scaleText(scale?.min);
    state.scaleMax = scaleText(scale?.max);
    // The two scale boxes, in place. This was `renderOptions()`, which rebuilds the
    // whole panel and so destroyed whichever control had focus: Same Scale runs
    // for seconds, someone types a footnote meanwhile, and their next keystrokes
    // went to the page. The scale is all that changed here, so only its two boxes
    // are written: see `refreshNumberBoxes`.
    refreshNumberBoxes(["scaleMin", "scaleMax"]);
  }
  // The pane is learning what the slide now shows, not editing it: drawn, but
  // not pushed back by Auto-update. (`adoptKeptSize` draws too, at the size.)
  //
  // The kept size only over a pane whose size is the one this rescale drew from,
  // the slide's own. A different one is a size the person typed and has not
  // pushed, before Same Scale or while it ran, and "only the scale is taken over"
  // above is the promise that it survives. Same rule as `runInsert` and Explode.
  const drewAt = rescaled[i].cfg;
  const paneHeldSlideSize =
    state.width === clampDim(drewAt.width, DEFAULT_SIZE.width) &&
    state.height === clampDim(drewAt.height, DEFAULT_SIZE.height);
  if (back.size && paneHeldSlideSize) adoptKeptSize(back);
  else drawPreview();
}

async function doLoadSelection() {
  const found = await loadChartFromSelection();
  if (!found) {
    note("The selection is not an SSF chart — select an inserted chart group first.", "err");
    return;
  }
  // A TAG IS NOT ALWAYS A CHART. The skill tagged agenda slides until 84d5359,
  // and decks written before that still carry { kind: "agenda", chapters }:
  // this said "Chart loaded" and then failed with a raw TypeError out of
  // stateFromConfig. That throws before `state` is touched, so a refusal here
  // leaves the pane as it was. Named the way Same Scale names it.
  let cfg: unknown;
  try {
    cfg = JSON.parse(found.configJson);
    applyConfig(cfg as ChartConfig, found.target);
  } catch {
    note("This shape's SSF tag is not a chart this pane can open ({name}).", "err", { name: tagName(cfg) });
    return;
  }
  lastLoad = { seq: lastLoad.seq + 1, fingerprint: paneFingerprint() };
  note("Chart loaded — edits will update it in place.", "ok");
  // The banner offers to load the selected chart; once it is loaded the offer
  // is stale. Hiding it here rather than in the banner's own click handler
  // covers the other way in — the "Edit selected chart" button.
  $("selection-banner").style.display = "none";
}

/**
 * Turn the selected picture chart back into native, editable shapes.
 *
 * The whole cost of image mode is that the chart stops being editable, so this
 * is the door back. It adds NO renderer code: read the config off the picture's
 * tag, force `render: "shapes"`, and hand it to the ordinary in-place update
 * with **no** `pictureBase64`. That omission is the explode — `wantsPicture`
 * goes false and the node loop runs instead.
 *
 * Works on a shapes-mode chart too, where it is an idempotent redraw rather than
 * a special case worth refusing. Acts on the SELECTION, which need not be the
 * chart the pane is currently editing: when it is, the pane keeps what it holds
 * (an edit typed while this ran included) and takes the new target; when it is
 * not, the pane is handed the exploded chart. See `keepPaneThroughExplode`.
 *
 * It rewrites a chart, so it takes a turn like any other write — see
 * `inWriteTurn`.
 */
const doExplode = () => {
  // The pane as it was when Explode was PRESSED. Explode takes a write turn and
  // can wait behind an Update for seconds, and an edit typed in that wait is the
  // person's, not part of what Explode may replace. `render` with it, which the
  // fingerprint leaves out (see `paneFingerprint`): ticking "Insert as picture"
  // for the pane's own chart is a change too.
  const pressed = { fingerprint: paneFingerprint(), render: state.renderImage };
  return inWriteTurn(() => runExplode(pressed));
};

async function runExplode(pressed: { fingerprint: string; render: boolean }) {
  // The pane as it is NOW, before the first await: what the closing step compares
  // against to tell an edit typed while this ran from a pane that simply stayed put.
  const atStart = paneFingerprint();
  const loadAtStart = lastLoad.seq;
  const sizeAtStart = { width: state.width, height: state.height };
  const targetAtStart = state.editTarget;
  const found = await loadChartFromSelection();
  // Whether the pane HELD this chart when Explode began, which is what makes "the
  // pane differs from how it was" mean "an edit was typed": a pane that picked the
  // chart up mid-run (Edit selected chart) differs from the chart it held before,
  // and nothing was typed. From the target read BEFORE the await above, like
  // `atStart`: asked after it, a pick-up during this very read counted as holding
  // the chart from the start, and the note claimed an edit nobody made.
  const heldAtStart = !!found && sameChart(targetAtStart, found.target);
  if (!found) {
    note("Select an inserted chart first — Explode re-draws it as native shapes.", "err");
    return;
  }
  const cfg = { ...(JSON.parse(found.configJson) as ChartConfig), render: "shapes" as const };
  const scene = buildChart(cfg);
  /**
   * THE SAME BUDGET THE INSERT PATH USES, because this is the door back through
   * the wall it put up — and it had no lock on it.
   *
   * A chart over the budget is auto-inserted as a picture with a message that
   * ends "…\"Explode to native shapes\" turns it back." This function then
   * rebuilt with `render: "shapes"` and went straight to `updateChartInSlide`,
   * never consulting `wantsAutoPicture` — whose only other call site in the
   * codebase is the insert path. So the product invited the user through the
   * one door it had just told them was dangerous.
   *
   * The cost is not theoretical: 17 of the 123 shipped charts exceed the budget
   * and the largest is 401 shapes, which at this host's measured rate is many
   * minutes of work, well past the 425-470s window where PowerPoint has been
   * dying all week. The user loses the session and whatever was unsaved, having
   * followed the add-in's own instruction.
   *
   * Refuse with the count. `canPicture` matters: a host that cannot rasterise
   * has no picture to fall back TO, so exploding is the only way to see the
   * chart at all and the guard correctly stands aside.
   *
   * THE SAME MISTAKE HAS A SECOND DOOR, and it is the one this host actually
   * walks through. A chart inserted as a picture because this PowerPoint cannot
   * draw its wedges would explode into shapes with the wedges MISSING — the
   * user asked for native shapes and would get a pie with no slices, having
   * followed a button the add-in offered. Refused for the same reason and in
   * the same shape as the density guard, and the insert-time message is careful
   * not to advertise Explode on this path at all.
   */
  const dropped = marksThisHostWillDrop(scene);
  if (dropped.nodes) {
    note(
      "This PowerPoint cannot draw {what} — that needs a newer Office (PowerPointApi 1.10) — so the chart stays a picture. Exploding it here would leave them out.",
      "err",
      { what: dropped.what.join(" and ") },
    );
    return;
  }
  const shapes = estimateOfficeShapes(scene);
  if (
    wantsAutoPicture(shapes, {
      web: isWebHost(),
      canPicture: canInsertPicture(),
      alreadyPicture: false,
    })
  ) {
    note(
      "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, so it stays a picture. Open it on the desktop app to explode it, or make the chart simpler.",
      "err",
      { shapes },
    );
    return;
  }
  // Same live-canvas wall as an ordinary update: exploding a picture draws
  // every shape onto the slide in view. Look away while it happens.
  const next = await withSlideDeselected([found.target.slideId], (deselected) =>
    updateChartInSlide(scene, found.target, {
      tagData: JSON.stringify(cfg),
      ...(deselected ? { shapesPerSync: OFFSCREEN_BATCH } : {}),
    }),
  ).catch(async (err: unknown) => {
    // A THROW AFTER THE PICTURE'S DELETE leaves what the committed batches drew,
    // untagged, so nothing can find it again. The Update path sweeps that and
    // lets go of the dead target (`updateChartResilient`, `runInsert`), and so
    // does Same Scale; Explode called the renderer bare and did neither, so a
    // stall or a Stop left the debris on the slide while the note said the chart
    // was "removed" and the button offered to Update a picture that was gone. No
    // slide-swap or picture ladder: Explode was asked for shapes. A throw WITHOUT
    // wreckage is a host that refused before touching the chart.
    const w = wreckageOf(err);
    if (w) {
      if (w.strayIds.length) await deleteShapesById(w.slideId, w.strayIds);
      dropTarget(found.target);
    }
    throw err;
  });
  if (!next) {
    // The picture is gone from the slide. Only clear the pane's edit target if
    // it was pointing at this same chart — Explode works on the selection. Same
    // CHART means slide as well as shape id: ids repeat from slide to slide, and
    // a copy of the loaded chart on another slide, after Duplicate Slide, has
    // the loaded chart's id.
    dropTarget(found.target);
    note("That chart is no longer on the slide.", "err");
    return;
  }
  if (next.lost) {
    // The shapes are on the slide and the pane cannot come back to them —
    // exactly the case the ordinary update path handles at length, and this
    // door onto the same host answer used to print green and adopt the dead
    // target anyway. On a web host that refuses a shape tag write (the 5010
    // family, recorded five times in a single round) Explode claimed success
    // over a chart that could no longer be opened, and installed the lost
    // target as `state.editTarget` — so the next push resolved a dead id, was
    // filtered out as "the user deleted this chart", and did nothing. With
    // auto-update on, every debounced push after it did nothing too.
    //
    // Only if the pane held THIS chart: it was cleared whatever the pane held,
    // and Explode works on the selection, which need not be the chart open there.
    dropTarget(found.target);
    $("selection-banner").style.display = "none";
    note(
      next.lost === "no-config"
        ? "Exploded to native shapes, but PowerPoint would not save the chart's settings onto them — it is no " +
            "longer editable from the pane. Undo (Ctrl+Z) restores the picture."
        : "Exploded to native shapes, but PowerPoint would not say where they landed, so the pane has lost track " +
            "of them. Click the chart and press Edit it to carry on.",
      "err",
    );
    return;
  }
  // Adopt the returned target: every shape was replaced, so the old one is dead
  // (the trap doInsert documents — a stale target makes the NEXT update no-op).
  // At the size the chart was kept at, if the person had resized it.
  //
  // A pane that holds THIS chart keeps its own state and takes only the target —
  // see `keepPaneThroughExplode`. A pane that held none, or another, is handed the
  // chart Explode worked on, which is what Explode of the selection has always done.
  //
  // UNLESS THE PERSON CHANGED IT WHILE EXPLODE RAN. A pane moved on to another chart
  // mid-run (Edit selected chart, and an edit typed into it), or a new chart begun
  // in an empty one, was replaced all the same: the edit was thrown away and the
  // Auto-update push it had armed was cancelled with it. What the pane held and
  // showed when Explode was pressed is what Explode may replace; anything since is
  // the person's, as `paneStillHolds` has every other action treat it. The
  // exploded chart is still one click away.
  let behind = false;
  let leftAlone = false;
  // The pane as it last agreed with this chart: when Explode began if it held the
  // chart then, or as Edit selected chart picked it up meanwhile.
  const agreed = heldAtStart ? atStart : lastLoad.seq !== loadAtStart ? lastLoad.fingerprint : undefined;
  if (paneStillHolds(found.target)) behind = keepPaneThroughExplode(next, agreed, sizeAtStart);
  else if (
    paneStillHolds(targetAtStart) &&
    paneFingerprint() === atStart &&
    atStart === pressed.fingerprint &&
    state.renderImage === pressed.render
  )
    applyConfig(next.size ? { ...cfg, ...next.size } : cfg, next);
  else leftAlone = true;
  // Left alone, the banner is left as it was: it is still the cue to the exploded
  // chart, which the pane does not hold.
  if (!leftAlone) $("selection-banner").style.display = "none";
  // With Auto-update ticked the edit's own timer pushes it the moment Explode is done
  // (`maybeAutoUpdate` waits out a write), so "press Update chart" would send the
  // person to redraw a chart that is already right.
  //
  // ARMED, NOT TICKED. Ticking the box arms nothing (see its change handler), so an
  // edit typed with the box clear and the box ticked afterwards is still waiting for
  // the Update button. Choosing the note by the box alone told that person
  // Auto-update was applying it, and nothing ever did.
  const autoUpdating = autoUpdateOnItsWay();
  if (leftAlone) {
    note("Exploded to native shapes.", "ok");
    return;
  }
  note(
    behind
      ? autoUpdating
        ? "Exploded to native shapes — the edit you made while it ran is being applied by Auto-update."
        : "Exploded to native shapes — the edit you made while it ran has not been applied yet. Press Update chart to apply it."
      : "Exploded to native shapes — edits now update them in place.",
    "ok",
  );
}

/**
 * The pane's chart as text, to ask whether it changed while a write ran. `render`
 * is left out: it is the one field Explode sets itself, so a pane that is
 * otherwise as it was still compares equal once it goes from picture to shapes.
 * Where the person may have changed it themselves, the caller compares it apart
 * (see `doExplode`).
 * A sheet `currentConfig` cannot read answers "" rather than throwing out of an
 * action that only wanted the comparison.
 */
/**
 * The last chart Edit selected chart loaded: a count, and the pane as the load
 * left it. Explode reads it to know the pane as it last agreed with a chart it
 * picked up mid-run (see `keepPaneThroughExplode`).
 */
let lastLoad = { seq: 0, fingerprint: "" };

function paneFingerprint(): string {
  try {
    return JSON.stringify({ ...currentConfig(), render: undefined });
  } catch {
    return "";
  }
}

/**
 * The end of an Explode of the chart the pane is holding: take the new target and
 * leave the pane's own state exactly as it is.
 *
 * `applyConfig` here replaced the whole pane with the config Explode had read off
 * the slide when it began. Explode takes tens of seconds on the web and nothing
 * locks the pane meanwhile, so a title, a datasheet cell or any other control
 * changed in that time was discarded without a word — and the slide never had it
 * either, because the write drew the pre-edit chart. (Older than the third hunt
 * that found it: a fixed write-back had masked it, which is why it showed late —
 * docs/BACKLOG.md, "What the fixes left undone".)
 *
 * What the pane keeps is the person's work; what it takes is what the slide now
 * IS. The target, because every shape was replaced and the old id is dead (the
 * trap `runInsert` documents: the next update would resolve nothing and no-op).
 * The size the chart was kept at, as `runInsert` takes it. And `render`: the
 * pane may still say "picture", and an edit that went back to the slide in that
 * state would redraw the very picture Explode had just replaced.
 *
 * NOTHING IS PUSHED HERE, and that is the pane's ordinary way of being ahead of
 * the slide. An edit typed meanwhile armed Auto-update when it was typed, and that
 * timer waits out a write in flight (`maybeAutoUpdate`) instead of being cancelled
 * by it, so with the box ticked the edit goes out the moment Explode is done, and
 * otherwise it waits behind the Update button. `applyConfig` cancelled that timer
 * as well ("nothing the pane had pending applies any more"), which is the half of
 * the old behaviour that cannot be right when the pane is kept. Calling
 * `renderPreview` to re-arm it would be the opposite mistake: it writes the pane's
 * reconstruction of a chart over one nothing had edited (see `applyConfig`).
 *
 * Returns whether the person changed the pane while Explode ran, so the note can say
 * the slide is behind it instead of claiming the two agree. `agreed` is the pane
 * as it last agreed with the chart: when Explode began, if it held the chart then,
 * or as Edit selected chart picked it up while Explode ran. (A pane that picked it
 * up meanwhile was taken to be unable to differ, and a title typed after the
 * pick-up was called up to date while the slide lacked it: the review of the late
 * fixes, 2026-12-15.) A size typed meanwhile is the person's pending edit like any
 * other, so the kept size is taken only over a size they left alone.
 */
function keepPaneThroughExplode(
  next: EditTarget,
  agreed: string | undefined,
  sizeAtStart: { width: number; height: number },
): boolean {
  const behind = agreed !== undefined && paneFingerprint() !== agreed;
  state.editTarget = next;
  state.renderImage = false;
  const box = document.getElementById("render-image") as HTMLInputElement | null;
  if (box) box.checked = false;
  if (state.width === sizeAtStart.width && state.height === sizeAtStart.height) adoptKeptSize(next);
  return behind;
}

// --- Elements (harvey balls, checkboxes, process flow, table) -----------------

wireElementPreviews();

// --- Templates & style file ----------------------------------------------------

const TEMPLATES_KEY = "ssf-charts-templates";
const STYLE_KEY = "ssf-charts-style";

/**
 * The keys these two used to have, read once when the new ones are empty.
 *
 * Renamed with the product on 2026-08-27. These hold WORK THE USER DID — saved
 * chart templates and a deck style — so a plain rename would not lose a
 * setting, it would lose their templates, silently, on the first load after an
 * update. The pane would come up looking correct and emptied.
 *
 * Read-through rather than a migration write: the old value is used when the
 * new key is absent, and the next save writes the new key. Nothing is deleted,
 * so a downgrade still finds its data.
 */
const LEGACY_TEMPLATES_KEY = "powerchart-templates";
// The style's own fallback is spelled out at its read site instead of using a
// constant from here: that read runs during MODULE EVALUATION, above this
// declaration, so a `const` reference would hit the temporal dead zone.

/** The new key's value, or the old key's if this browser predates the rename. */
function readStored(key: string, legacy: string): string | null {
  try {
    return localStorage.getItem(key) ?? localStorage.getItem(legacy);
  } catch {
    return null;
  }
}

/**
 * The saved templates, on an object with NO prototype.
 *
 * This table is keyed by whatever the user typed into a name box, which makes
 * it the third in this repo to need the same guard — the notes say to apply it
 * to every one, and this one was missed. Both directions were wrong:
 *
 * - **Writing.** `all[name] = config` is a plain assignment for every name but
 *   one. For `__proto__` it hits the setter inherited from `Object.prototype`
 *   and re-parents the object instead of storing anything. `Object.keys` then
 *   does not see it, `JSON.stringify` does not write it, and the template the
 *   user just saved is gone — with a list that redraws as if nothing happened.
 * - **Reading.** `all[name]` for a name nobody saved — `constructor`,
 *   `toString`, `valueOf` — walks up to `Object.prototype` and hands back a
 *   FUNCTION, which is truthy. Only the picker being built from `Object.keys`
 *   stops that reaching `applyConfig` today, which is an accident rather than
 *   a guard.
 *
 * A null prototype fixes both at the root instead of at each call site: there
 * is no inherited setter to hit and nothing above to walk up to.
 */
function loadTemplates(): Record<string, ChartConfig> {
  const empty = () => Object.create(null) as Record<string, ChartConfig>;
  try {
    // `JSON.parse` creates `__proto__` as an OWN property (it uses
    // CreateDataProperty, not assignment), so a template stored under that name
    // survives the round trip once the target cannot be re-parented.
    return Object.assign(empty(), JSON.parse(readStored(TEMPLATES_KEY, LEGACY_TEMPLATES_KEY) ?? "{}"));
  } catch {
    return empty();
  }
}

function renderTemplateList() {
  const sel = $("template-list") as HTMLSelectElement;
  sel.innerHTML = "<option value=''>— templates —</option>";
  const starters = document.createElement("optgroup");
  starters.label = "Starters";
  for (const t of BUILTIN_TEMPLATES) {
    const opt = document.createElement("option");
    opt.value = `builtin:${t.name}`;
    opt.textContent = t.name;
    starters.appendChild(opt);
  }
  sel.appendChild(starters);
  const names = Object.keys(loadTemplates()).sort();
  if (names.length) {
    const mine = document.createElement("optgroup");
    mine.label = "My templates";
    for (const name of names) {
      const opt = document.createElement("option");
      opt.value = `user:${name}`;
      opt.textContent = name;
      mine.appendChild(opt);
    }
    sel.appendChild(mine);
  }
}

/**
 * Ask for a template name, inline, and wait for the answer.
 *
 * WAS `prompt()`, WHICH THIS PANE MUST NOT CALL. It runs in an Office iframe
 * where a native modal blocks the HOST as well as the pane — the argument
 * `offerOwnSlide` already makes, under "A PROMISE ROUND A PAIR OF BUTTONS
 * rather than `confirm()`". That reasoning was written and this call site was
 * missed: one `prompt()` survived in the file that argues against it, on the
 * one screen a store reviewer is most likely to click.
 *
 * Resolves to a trimmed name, or null when the user backs out. Every handler
 * comes off on the way out, so pressing Save twice cannot leave the first
 * promise pending — the same care `offerOwnSlide` takes, for the same reason.
 */
function askTemplateName(suggested: string): Promise<string | null> {
  const row = $("template-name-row");
  const input = $<HTMLInputElement>("template-name");
  const ok = $<HTMLButtonElement>("template-name-ok");
  const cancel = $<HTMLButtonElement>("template-name-cancel");
  input.value = suggested;
  row.hidden = false;
  input.focus();
  input.select();
  return new Promise((resolve) => {
    const done = (value: string | null) => {
      ok.removeEventListener("click", onOk);
      cancel.removeEventListener("click", onCancel);
      input.removeEventListener("keydown", onKey);
      row.hidden = true;
      resolve(value);
    };
    const onOk = () => done(input.value.trim() || null);
    const onCancel = () => done(null);
    // Enter and Escape both answer, because a text box that only takes the
    // mouse is a worse dialog than the native one this replaces.
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Enter") onOk();
      else if (e.key === "Escape") onCancel();
    };
    ok.addEventListener("click", onOk);
    cancel.addEventListener("click", onCancel);
    input.addEventListener("keydown", onKey);
  });
}

/**
 * Write the template table back, and SAY SO when the browser refuses.
 *
 * The read side of this table has been guarded since it was written —
 * `readStored` and `loadTemplates` both swallow a throwing `localStorage`, and
 * the picture preference two screens away carries the argument in full: "a
 * browser with storage blocked must not take the pane down over a checkbox".
 * Both WRITES were left bare. An Office task pane is a third-party iframe, and
 * in one with site data blocked (or once the origin's quota is full)
 * `setItem` throws: the throw escaped the click handler, `renderTemplateList()`
 * never ran, and Save looked exactly like Save-with-nothing-to-do — the name row
 * closed, the picker did not change, and nothing was said.
 *
 * Louder than the picture preference on purpose. Failing to remember a checkbox
 * is a small loss; a template is the chart the user just built, and a save that
 * silently did not happen is discovered the next time they open the pane.
 */
function storeTemplates(all: Record<string, ChartConfig>, failure: string): boolean {
  try {
    localStorage.setItem(TEMPLATES_KEY, JSON.stringify(all));
    return true;
  } catch (err) {
    note(failure, "err", { error: err instanceof Error ? err.message : String(err) });
    return false;
  }
}

$("template-save").addEventListener("click", async () => {
  const name = await askTemplateName(state.title || state.kind);
  if (!name) return;
  const all = loadTemplates();
  all[name] = currentConfig();
  if (!storeTemplates(all, "Couldn't save that template — this browser is not letting the pane store data ({error})."))
    return;
  renderTemplateList();
});
$("template-list").addEventListener("change", () => {
  const value = ($("template-list") as HTMLSelectElement).value;
  if (!value) return;
  const sep = value.indexOf(":");
  const [source, name] = [value.slice(0, sep), value.slice(sep + 1)];
  const cfg = source === "builtin" ? BUILTIN_TEMPLATES.find((t) => t.name === name)?.config : loadTemplates()[name];
  if (cfg) applyConfig({ ...DEFAULT_SIZE, ...cfg }, null, true);
});
$("template-delete").addEventListener("click", () => {
  const value = ($("template-list") as HTMLSelectElement).value;
  if (!value.startsWith("user:")) return; // starters (and the placeholder) can't be deleted
  const name = value.slice("user:".length);
  const all = loadTemplates();
  delete all[name];
  if (
    !storeTemplates(all, "Couldn't delete that template — this browser is not letting the pane store data ({error}).")
  )
    return;
  renderTemplateList();
});
renderTemplateList();

$("style-export").addEventListener("click", () => {
  // What the pane is DRAWING with, which since decks carry their own style is
  // not always the browser's copy. Exporting the copy while the preview shows
  // the deck's would hand the user a file that does not describe what they can
  // see — and this is the text they are about to send a colleague.
  const current: StyleFile = { ...resolveStyleFile(deckStyle, styleFile, stylePrefer).style };
  if (state.paletteName === "Theme" && themePalette) current.palette = themePalette;
  else if (state.paletteName !== "Default") current.palette = namedPalette(state.paletteName);
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(current, null, 2);
  note("Style exported — share the JSON as your corporate style file.", "ok");
});
$("style-import").addEventListener("click", () => {
  try {
    const parsed = JSON.parse(($("json-io") as HTMLTextAreaElement).value);
    // A style is one object. A list passed every check below (it has no `kind`),
    // was stored, and was spread into every chart from then on as style
    // {"0": {…the whole batch…}}: the box also takes Insert batch's list.
    if (Array.isArray(parsed)) throw new Error("that is a list of charts — use Insert batch instead");
    if (!parsed || typeof parsed !== "object") throw new Error('a style is an object, like {"palette": ["#1c5cab"]}');
    if (parsed.kind) throw new Error("that is a chart config — use Import instead");
    // Refused BEFORE it is kept or stored. `"palette": null` is what a serialiser
    // writes for a palette it does not have, and it is not "no palette": it
    // overwrites the default one in every config this style is merged into, and
    // every chart then died on `null.length` — "Could not render" on every
    // preview, written to storage and so still there after a reload, behind a
    // green "Style imported". Leaving the key out is the way to say none.
    if (parsed.palette === null) throw new Error('"palette" is null — list its colours, or leave "palette" out');
    // And a palette that is not a list is no palette to the charts (see the
    // engine's `dropPaletteThatIsNoList`), so "Style imported" would be untrue.
    // `"Blues"`, the dropdown's own name for one, is the likely slip.
    if (parsed.palette !== undefined && !Array.isArray(parsed.palette))
      throw new Error('"palette" is a list of colours, like ["#1c5cab", "#7fb2e5"]');
    // STORED FIRST, KEPT AFTER. Kept first, a browser that refused the write
    // (site data blocked in the Office frame, or storage full) was told in red
    // that the import failed, while every chart made for the rest of the session
    // carried the style and none after a reload did.
    localStorage.setItem(STYLE_KEY, JSON.stringify(parsed));
    styleFile = parsed;
    // An import is an explicit act by the person at the pane, so it wins over
    // the deck's style for this session — otherwise the deck would silently
    // undo what they just did, on the very chart they are looking at. "Use deck
    // style" is the way back, which is why the flip needs no confirmation.
    stylePrefer = "mine";
    renderPreview();
    note("Style imported — applied to every chart from this pane.", "ok");
  } catch (err) {
    note("Style import failed: {error}", "err", { error: err instanceof Error ? err.message : String(err) });
  }
});

/**
 * Put the style in force into the DECK, where it travels with the file.
 *
 * Writes what the pane is actually drawing with — the resolved style, not the
 * browser's copy — because the button is beside a preview and what it saves has
 * to be what the user can see. On a host below PowerPointApi 1.7 the write
 * cannot happen at all, and the note says which of the two it was: a style
 * nobody stored and a style stored somewhere invisible fail the same way from
 * the outside, and only one of them is worth retrying.
 */
$("style-to-deck").addEventListener("click", async () => {
  const style = resolveStyleFile(deckStyle, styleFile, stylePrefer).style;
  // NOTHING IN FORCE IS NOTHING TO SAVE, NOT A STYLE TO SAVE AS NOTHING. This
  // wrote `null`, which deletes every part of the deck's style. The resolved
  // style is the deck's whenever the pane knows one, so it is only ever empty
  // when the pane does not: its read failed, or has not answered yet (it is fired
  // and forgotten, and has hung for 10s and 90s on the web host). A null write
  // could only erase a style the pane could not see, under "Style saved".
  if (isEmptyStyle(style)) {
    note("Nothing to save — no style is in force in this pane. Import one first.", "err");
    return;
  }
  // WHAT THE DECK HOLDS, which is less than a browser style can carry: palette,
  // fonts, negative and neutral (see `normalizeDeckStyle`). A style with none of
  // those would have replaced the deck's own with an empty one, under "saved".
  const held = normalizeDeckStyle(style);
  const dropped = Object.keys(style).filter((k) => !(k in held));
  if (isEmptyStyle(held)) {
    note(
      "Nothing to save — a deck style holds a palette, fonts and the negative and neutral colours, and the style in force has none of them.",
      "err",
    );
    return;
  }
  const ok = await writeDeckStyle(held);
  if (!ok) {
    note("This host cannot store a deck style (needs PowerPoint API 1.7).", "err");
    return;
  }
  // And the pane draws with what was saved. It kept the whole style in force, so
  // the session exported keys the deck did not hold, and a reload, where the
  // deck wins, changed the person's charts without a word.
  deckStyle = held;
  stylePrefer = "deck";
  // Drawn, not rendered: saving is not an edit of the chart that is open, and
  // renderPreview would arm Auto-update to push it.
  if (dropped.length) drawPreview();
  if (dropped.length)
    note(
      "Style saved into this deck — it travels with the file. A deck style cannot hold {keys}, so they are left out.",
      "ok",
      {
        keys: dropped.join(", "),
      },
    );
  else note("Style saved into this deck — it travels with the file.", "ok");
});

// Host-only, like "Use deck theme" beside the palette: outside PowerPoint there
// is no deck to store a style in, and a button that can only ever report its own
// impossibility is worse than one that is visibly unavailable.
//
// AND IT HAS TO RUN AGAIN WHEN OFFICE IS READY. This line is at module scope, so
// it runs while `Office.context` is still undefined — `isPowerPointHost()` reads
// `!!Office.context?.host` and answers FALSE for every load inside PowerPoint.
// Both buttons were then disabled forever, because nothing ever asked again.
//
// Measured in the pane after round 091, on the real host:
//
//     Office.context.host  "PowerPoint"     <- would answer true NOW
//     style-from-deck      disabled: true
//     style-to-deck        disabled: true
//
// So #583's whole user-facing feature was unreachable on PowerPoint web, and no
// round could see it: thirteen scenarios drive charts, and none clicks these.
export function syncHostOnlyButtons(): void {
  for (const id of ["style-to-deck", "style-from-deck", "style-deck-theme"]) {
    const el = document.getElementById(id) as HTMLButtonElement | null;
    if (el) el.disabled = !isPowerPointHost();
  }
}
syncHostOnlyButtons();

/** Go back to whatever the deck says, after an import switched to the browser's copy. */
$("style-from-deck").addEventListener("click", async () => {
  const { style, unreadable } = await readDeckStyleWithReason();
  // A READ THAT FAILED IS NOT AN ABSENCE. This said "This deck carries no style"
  // whenever the read came back empty for ANY reason, and round 089 caught the
  // reason that makes it a lie: `reading the deck's style` hung for the full 90s
  // on the real host. Telling someone their deck is unbranded — and switching
  // them to the browser's style — on the strength of a timeout is the same
  // mistake as reading an unreadable deck scan as "these slides are new".
  if (unreadable) {
    note("Could not read this deck's style — leaving yours in place. Try again.", "err");
    return;
  }
  deckStyle = style;
  stylePrefer = "deck";
  renderPreview();
  note(deckStyle ? "Using this deck's own style." : "This deck carries no style — using yours.", "ok");
});

// --- Automation (JSON in / out, the open .ppttc idea) -------------------------

$("json-export").addEventListener("click", () => {
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(currentConfig(), null, 2);
});
$("json-import").addEventListener("click", () => {
  /**
   * TWO FAILURES, TWO MESSAGES. One `try` covered both, so anything
   * `applyConfig` threw was reported as a SYNTAX error. Measured on configs
   * that are perfectly valid JSON:
   *
   *   {"kind":"clustered","data":null}
   *     -> Invalid JSON: Cannot read properties of null (reading 'series')
   *   {"kind":"clustered","data":{"categories":"A","series":"x"}}
   *     -> Invalid JSON: data.series.some is not a function
   *
   * That sends the user hunting a syntax error that is not there, in text any
   * validator will tell them is fine. `stateFromConfig`'s own comment records
   * this symptom ("palette.join is not a function") and `asArray` made the
   * common shapes survivable — it did not make the MESSAGE honest, and the
   * shapes it does not cover still arrive here.
   */
  let parsed: unknown;
  try {
    parsed = JSON.parse(($("json-io") as HTMLTextAreaElement).value);
  } catch (err) {
    note("Invalid JSON: {error}", "err", { error: err instanceof Error ? err.message : String(err) });
    return;
  }
  try {
    const one = (Array.isArray(parsed) ? parsed[0] : parsed) as ChartConfig;
    applyConfig({ ...DEFAULT_SIZE, ...one }, null);
    if (Array.isArray(parsed))
      note('Loaded chart 1 of {total} — use "Insert batch" for all.', "ok", { total: parsed.length });
    else note("Chart config loaded.", "ok");
  } catch (err) {
    // The JSON parsed; the chart it describes is not one this pane can open.
    note("That is valid JSON, but not a chart this pane can open: {error}", "err", {
      error: err instanceof Error ? err.message : String(err),
    });
  }
});

// --- Agenda ------------------------------------------------------------------

wireAgendaPreview();

// Auto-update: push edits to the slide shortly after each change.
function maybeAutoUpdate() {
  // Cancel any pending push BEFORE the guard. The guard returns early once the
  // edit target is gone — which is exactly what loading another chart does — and
  // a timer still armed against the previous one would go on to fire. doInsert
  // then finds no edit target, takes its new-chart branch, and drops a chart
  // nobody asked for onto the slide.
  cancelAutoUpdate();
  const on = ($("auto-update") as HTMLInputElement | null)?.checked;
  if (!on || !state.editTarget || !isPowerPointHost()) return;
  autoUpdateTimer = setTimeout(() => {
    autoUpdateTimer = undefined; // fired: nothing is armed now unless this re-arms
    // THE TARGET CAN HAVE GONE SINCE THIS WAS ARMED, and arming is the only
    // place it was ever asked. A write that is running when an edit lands ends
    // by clearing the target — a slide swap, a duplicate, a chart it lost track
    // of, one that is gone, and every Insert as new — and none of them touch
    // this timer, so it fired into a pane with nothing to update. `doInsert`
    // then took its new-chart branch and put a chart on the slide that nobody
    // asked for, over the note that was explaining what the write had done.
    // The clear at the top of this function only covers the routes that call it.
    if (!state.editTarget) return;
    // Never two writes to the same chart at once. This timer bypasses
    // `guard()`, so it does not see the disabled buttons a click would — and
    // one resilient update can now legitimately take tens of seconds (a 45s
    // stall, then a slide swap, then a bounded raster). A user who keeps
    // editing through that could start a second update against the SAME stale
    // edit target; whichever finished last won, and if that was the one
    // started from the already-superseded target it reported "that chart is
    // no longer on the slide" about a chart that had just been written fine.
    //
    // Re-arm rather than drop: the edit still needs to reach the slide, it
    // just has to wait its turn. Any write counts, not only an Update — Same
    // Scale and Explode rewrite the very chart this would push to.
    if (writeInFlight()) {
      maybeAutoUpdate();
      return;
    }
    /**
     * A FAILED AUTO-UPDATE HAS TO SAY SO. This swallowed it whole.
     *
     * Every other write path in the pane runs inside `guard()`, whose catch is
     * what turns a thrown update into `note("Failed: {error}", "err")`. The
     * auto-update timer is the one that does not, and it discarded the
     * rejection into an empty catch — so nothing reported it, and nothing else
     * was going to.
     *
     * That matters more here than anywhere else, because `updateChartResilient`
     * only throws AFTER its destructive first act: layer 1 deletes the old
     * chart and `deleteShapesById` sweeps the wreckage, and if the slide swap
     * and the picture fallback both fail as well, it rethrows. The visible
     * outcome was a chart vanishing from the slide with the pane saying nothing
     * at all — to a user who had pressed no button and had no reason to look.
     *
     * Named rather than borrowing "Failed: {error}", because there is no
     * clicked control to attribute it to and the user needs to know WHICH thing
     * failed. A stop is the user's own doing and stays silent, exactly as in
     * `guard` — unless it took the chart with it, which `guard` says and so
     * does this: see `stopNote`.
     */
    void doInsert(false).catch((err: unknown) => {
      if (isStopped(err)) {
        if (wreckageOf(err)) note(stopNote(err), "err");
        return;
      }
      trace("pane", "auto-update failed", { error: errorText(err) });
      note("Auto-update failed: {error}", "err", { error: errorText(err) });
    });
  }, 900);
}
// Unticking has to cancel a push that is already in flight; ticking on its own
// shouldn't push anything until the next edit.
$("auto-update").addEventListener("change", () => {
  if (!($("auto-update") as HTMLInputElement).checked) cancelAutoUpdate();
});

// The picture/shapes choice changes nothing about the SCENE, so the preview is
// unaffected — it always shows the vector chart. It only changes what the next
// insert hands PowerPoint, which is why this touches state and nothing else.
$("render-image").addEventListener("change", () => {
  state.renderImage = ($("render-image") as HTMLInputElement).checked;
  picturePref = state.renderImage;
  // REMEMBERED, so it is a preference rather than something to re-tick on every
  // chart. It seeds a NEW chart only — see `PICTURE_PREF_KEY`; a chart loaded
  // off a slide still shows its own `render`, because that is a fact about that
  // chart and not a wish about the next one.
  //
  // Wrapped, because a browser with storage blocked must not take the pane down
  // over a checkbox. Failing to remember the choice is a small loss; failing to
  // make it is not.
  try {
    localStorage.setItem(PICTURE_PREF_KEY, state.renderImage ? "1" : "0");
  } catch {
    /* a pane that cannot remember still works */
  }
});

/**
 * How long the selection watcher gives the host before it stops waiting.
 *
 * Short on purpose, and much shorter than `READBACK_TIMEOUT_MS`. Nothing
 * depends on this read: it decides whether one banner is visible. The default
 * budget is sized for work a user asked for and is waiting on; a background
 * listener that inherits it holds a promise open for a minute and a half over
 * a hint. A real host produced exactly that, twice in one run —
 * `gave up waiting what=reading the selected chart afterMs=90000`, both of them
 * during Same Scale, which is not a selection feature at all.
 */
const SELECTION_WATCH_BUDGET_MS = 4_000;

/** A selection read is already outstanding. */
let selectionReadInFlight = false;

/**
 * The selection moved while that read was out, so its answer is about a selection
 * that has gone. One more read once it is done, for the last change only.
 */
let selectionMovedDuringRead = false;

/** think-cell's "click the chart" feel: watch the slide selection. */
function watchSelection() {
  try {
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => {
      void onSelectionChanged();
    });
  } catch {
    /* event unavailable on this host */
  }
}

/**
 * Decide whether to offer the selected chart — and, far more often, decide not
 * to ask.
 *
 * The event this answers is not only the user clicking a shape. The pane moves
 * the selection itself, constantly: `showSlide` after every insert (that is how
 * `dropShapeSelection` lets go of the chart it just drew),
 * `withSlideDeselected` before every off-screen redraw, `selectShape` in the
 * self-test, and a slide swap on every resilient update. A deck run therefore
 * fires this handler dozens of times, and the old version answered every one of
 * them with an unbounded `PowerPoint.run` — queued behind work the user
 * actually asked for, on a host that was already the bottleneck. Two of those
 * reads were still outstanding ninety seconds later on a real host, on a run
 * that then killed the tab.
 *
 * So: while the pane is working, record that the banner is stale and do
 * nothing. `hostWorkFinished` runs exactly one read afterwards, which is the
 * only one whose answer was ever going to be current anyway.
 */
async function refreshSelectionBanner(): Promise<void> {
  // A READ ALREADY OUT IS ABOUT THE SELECTION BEFORE THIS ONE. This returned and
  // kept nothing, so a click on another chart during a slow read was dropped and
  // the banner went by the chart clicked before it. Kept as one flag, not a
  // queue: only the last selection matters, as in `hostWorkFinished`.
  if (selectionReadInFlight) {
    selectionMovedDuringRead = true;
    return;
  }
  selectionReadInFlight = true;
  selectionMovedDuringRead = false;
  try {
    const found = await loadChartFromSelection(SELECTION_WATCH_BUDGET_MS);
    const banner = $("selection-banner");
    // Shown unless the selected chart IS the one the pane has open — slide and
    // shape id both. This compared the shape id alone, and ids repeat across
    // slides (Duplicate Slide keeps every one), so the copy on the next slide
    // looked like the original and the banner, the pane's only cue that a
    // different chart is selected, stayed hidden over it. Update then went to
    // the first slide's chart with a green "Done." while the user watched the
    // other one not change.
    banner.style.display = found && !sameChart(found.target, state.editTarget) ? "" : "none";
  } catch {
    // A hiccup or a deadline. Leave the banner as it is rather than guessing:
    // hiding it loses a true offer, showing it makes a false one.
  } finally {
    selectionReadInFlight = false;
    // Through `onSelectionChanged`, so a pane that started writing meanwhile
    // records it as missed instead of reading over its own work.
    if (selectionMovedDuringRead) {
      selectionMovedDuringRead = false;
      void onSelectionChanged();
    }
  }
}

async function onSelectionChanged(): Promise<void> {
  if (hostBusy()) {
    selectionMissed = true;
    return;
  }
  await refreshSelectionBanner();
}

/**
 * Update a chart in place without asking the live canvas to do the impossible.
 *
 * Redrawing a chart is the add-in's worst case on PowerPoint web: every shape
 * replaced, onto the one slide guaranteed to be on screen. A real run died on
 * the FIRST batch — "did not respond while drawing shapes 1-10 of 39". Three
 * attempts, least destructive first:
 *
 *  1. Look away and redraw. Selecting another slide puts the target
 *     off-screen, where the host swallows 40 shapes a sync instead of choking
 *     at 10, and the selection is restored afterwards. Nothing is lost.
 *  2. Swap the slide. Generate a one-slide .pptx and replace the slide with
 *     it — one host call, no drawing at all. Only offered when the slide holds
 *     NOTHING but the chart, because the replacement is a new slide and does
 *     not carry the old one's notes or transitions. The user is told when this
 *     happens, since their edit target moves with it.
 *  3. Draw it as a picture. Never stalls, keeps the config tag so the chart is
 *     still re-editable and can be exploded back to shapes — but it is a
 *     raster, and that is a real cost, so it is the floor and not the default.
 */
async function updateChartResilient(
  scene: Scene,
  target: EditTarget,
  opts: { tagData?: string; pictureBase64?: string },
): Promise<{
  next: EditTarget | null;
  swapped?: boolean;
  duplicated?: boolean;
  picture?: boolean;
  /** The chart was re-drawn from scratch after a failed update destroyed it. */
  recovered?: boolean;
}> {
  let stall: unknown;
  /**
   * What layer 1 destroyed before it failed, when it destroyed anything.
   *
   * Everything below used to assume the chart was still on the slide, and layer
   * 1's first act is to delete it — so once layer 1 had run at all, layer 2
   * disqualified itself on the litter and layer 3 re-resolved a shape id that
   * no longer existed and reported the chart "no longer on the slide". Three
   * fallbacks, none of them reachable, in exactly the case they are for.
   */
  let wreckage: UpdateWreckage | undefined;
  try {
    const next = await withSlideDeselected([target.slideId], (deselected) =>
      updateChartInSlide(scene, target, deselected ? { ...opts, shapesPerSync: OFFSCREEN_BATCH } : opts),
    );
    return { next };
  } catch (err) {
    console.warn("SSF Charts: in-place redraw stalled — trying the slide swap", err);
    stall = err;
    wreckage = wreckageOf(err);
  }

  // Clear the half-drawn chart before anything else draws over it. Whatever
  // comes next puts a whole chart back on this slide, and without the sweep the
  // user keeps the wreckage underneath it — the failure made visible twice.
  if (wreckage?.strayIds.length) {
    const swept = await deleteShapesById(wreckage.slideId, wreckage.strayIds);
    console.warn(`SSF Charts: swept ${swept} of ${wreckage.strayIds.length} shapes left by the stalled redraw`);
  }

  // A stop is not a stall, and the ladder below is for stalls. Every rung of it
  // exists to get the chart drawn by some other means — rebuild the slide,
  // rasterize it — which is the one thing a user who just pressed Stop has said
  // they do not want. Running it anyway would make Stop mean "draw this a
  // different way", and the slowest rungs would then run AFTER the cancel.
  //
  // The sweep above still happens: stopping mid-batch leaves the same debris a
  // stall does, and leaving it there would make Stop destructive.
  if (isStopped(stall)) throw stall;

  if (canInsertSlidesFromBase64() && opts.tagData && (await slideHoldsOnlyChart(target.slideId))) {
    try {
      note("Rebuilding that slide…", "busy");
      const built = await buildDeckBase64([{ scene, title: "Chart", configJson: opts.tagData }], await slideSize());
      const swap = await replaceSlideWithDeck(target.slideId, built.base64);
      if (swap === "swapped") return { next: null, swapped: true };
      // The new slide landed; only the old one's removal failed. Falling
      // through to the picture layer here would rasterize the chart onto that
      // surviving original — leaving the user with the chart twice, once as
      // shapes and once as a picture, and a message saying it went fine. Stop
      // and say what happened instead.
      if (swap === "duplicated") return { next: null, duplicated: true };
    } catch (err) {
      console.warn("SSF Charts: slide swap failed — falling back to a picture", err);
    }
  }

  try {
    // Bounded: a canvas that never fires `onload` would otherwise hang the
    // update forever, which is a worse outcome than the stall we are already
    // recovering from.
    const png = await Promise.race([
      rasterizeScene(scene),
      new Promise<never>((_, reject) => setTimeout(() => reject(new Error("rasterizing timed out")), 10_000)),
    ]);
    // UPDATE only while there is something left to update. Once layer 1 has
    // deleted the chart, an update resolves a dead shape id, decides the user
    // must have deleted the chart themselves, and does nothing — which is how
    // the floor of this ladder came to report "that chart is no longer on the
    // slide" about a chart it had just removed. With the slide and the position
    // both known, drawing it back is an insert, and the picture makes it one
    // shape that no live canvas can stall on.
    const next = wreckage
      ? await insertSceneIntoSlide(scene, {
          ...opts,
          pictureBase64: png,
          slideId: wreckage.slideId,
          left: wreckage.at.left,
          top: wreckage.at.top,
        })
      : await updateChartInSlide(scene, target, { ...opts, pictureBase64: png });
    return { next, picture: true, recovered: !!wreckage };
  } catch (err) {
    // Nothing left to try. Surface the host's own words rather than a
    // rasterizer error the user can do nothing about.
    console.warn("SSF Charts: picture fallback failed too", err);
    throw stall;
  }
}

/**
 * Rasterize, or give up. A canvas that never fires `onload` would otherwise
 * hang a run at the exact moment it is trying to rescue one.
 */
function boundedRaster(scene: Scene): Promise<string | undefined> {
  return Promise.race([
    rasterizeScene(scene),
    new Promise<undefined>((resolve) => setTimeout(() => resolve(undefined), 8_000)),
  ]).catch(() => undefined);
}

/** True when the add-in is running inside PowerPoint on the web. */
function isWebHost(): boolean {
  try {
    return Office.context?.diagnostics?.platform === Office.PlatformType.OfficeOnline;
  } catch {
    return false;
  }
}

/**
 * Wire the pane's controls. ASYNC since 2026-09-29, and only at the very end.
 *
 * Everything the product needs is wired synchronously, exactly as before — the
 * single `await` is the last statement in the Office branch, loading the Testing
 * panel's chunk. So a user's pane is fully usable at the same moment it always
 * was; what changed is that a pane which asked for the harness finishes a little
 * later than the module's evaluation does.
 *
 * That gap is why `harnessReady` exists. Nothing in the product waits on it.
 */
async function wireInsert() {
  const insertBtn = $("insert") as HTMLButtonElement;
  const insertNewBtn = $("insert-new") as HTMLButtonElement;
  const loadBtn = $("load-selection") as HTMLButtonElement;
  const agendaBtn = $("agenda-insert") as HTMLButtonElement;
  if (isPowerPointHost()) {
    note("");
    insertBtn.disabled = false;
    loadBtn.disabled = false;
    /**
     * Run a host action with a busy note, and lock out re-entry while it runs.
     *
     * Both buttons matter. The one that was CLICKED has to go dead or a slow
     * action invites a second click that queues the whole job again — "Insert
     * demo deck" is 35 slides and ~1,700 shapes, and it stayed live throughout.
     * The primary Insert button has to go dead too, since it acts on the same
     * deck. Disabling only the primary was the worst of both: the clicked
     * button re-entered freely, while Insert went dead WITHOUT looking it (the
     * CSS greys `.el-insert:disabled`, not the primary), so a stuck action read
     * as "Insert does nothing" rather than "Insert is busy".
     *
     * The clicked button comes from the event, so no call site can forget it.
     */
    /**
     * Disable a button and mean it, from inside a guarded action.
     *
     * `guard()` captures which buttons it disabled BEFORE running the handler and
     * re-enables exactly those afterwards. A handler that disables its OWN button
     * during the action is therefore undone by the very next line of the finally —
     * which is how "Clean up the last round" came back to life after emptying its
     * list, so a second press reported a clean sweep of nothing in green.
     */
    function keepDisabled(btn: HTMLButtonElement): void {
      btn.disabled = true;
      btn.dataset.keepDisabled = "1";
    }

    /**
     * HOW MANY GUARDED ACTIONS ARE IN FLIGHT, and why one number fixes two bugs.
     *
     * `guard` owns three pieces of state that are MODULE-WIDE while it is not:
     * the stop flag, the elapsed interval, and the Stop button. It leaves about
     * thirteen controls enabled during a slow action, so two actions sit inside
     * it at once and the second one's bookkeeping runs over the first's.
     *
     * THE STOP THE USER PRESSED WAS CLEARED AND THE CANCELLED WORK LANDED.
     * Start an insert this code prices at "the better part of a minute", press
     * Stop — the button disables and reads "Stopping…" — then touch any other
     * live control. Its `guard` calls `resetStop()` on the way in, the insert
     * reaches its next batch, asks `isStopRequested()`, is told NO, and writes
     * its chart onto the slide. Reproduced against this module with the real
     * stop functions: `stopSeen: [false] landed: 1`, against `[true] landed: 0`
     * when nothing else is clicked.
     *
     * AND THE FINALLY LIED ABOUT THE OUTCOME. It posted "Done." in green, hid
     * Stop and cleared the elapsed interval while the first action was still
     * running — and that interval is the only carrier of the `SILENT_RUN_MS`
     * watchdog, so the "PowerPoint died and the pane did not" check was disarmed
     * for the rest of the action. Measured: elapsed reads "" 2.3s in, against
     * "2s" when the second action is not clicked.
     *
     * So the OUTERMOST action owns all three and a nested one leaves them alone.
     * NOT per-action stop tokens: `isStopRequested()` is asked from eleven
     * places inside `powerpoint.ts`, and threading a token through them is a far
     * larger change than this defect needs. One consequence worth naming — a
     * pending stop DOES cancel a concurrently started action, because the flag
     * stays global. That is the safe direction: Stop stops work, and nothing
     * completes against the user's wish.
     */
    let actionsInFlight = 0;

    const guard = (fn: () => Promise<void>) =>
      async function (this: unknown, ev?: Event) {
        const clicked = ev?.currentTarget as HTMLButtonElement | undefined;
        // Every host action in the pane comes through here, so this is the one
        // place that can log them all — inserts, updates, agenda, elements,
        // same-scale, explode, the demo deck. Normal use, not just the harness.
        const action = clicked?.id ?? "action";
        const startedAt = Date.now();
        trace("pane", "action started", { action });
        const lock = [insertBtn, clicked].filter((b): b is HTMLButtonElement => !!b && !b.disabled);
        for (const b of lock) b.disabled = true;
        // Before the first await: background listeners must see the host as
        // busy from the instant the action begins, not from its first sync.
        hostWorkStarted();
        note("Working…", "busy");
        // Mark AFTER the busy note: "Working…" is not a settlement, and the mark
        // has to sit at the boundary of this action so only what `fn()` itself
        // posts counts. See `settledNotes` — a phase note is busy by definition,
        // so an insert that ends on one still needs "Done." to close it out.
        const settledAt = settledNotes;
        setProgress("busy");
        // OWNS the stop flag, the elapsed timer and the Stop button — or does
        // not, because another action is already inside `guard`. See
        // `actionsInFlight`.
        const owns = actionsInFlight === 0;
        actionsInFlight++;
        if (owns) {
          startElapsed();
          // Clear any stop left by the PREVIOUS action before offering a new
          // one. A stop that survived into the next action would cancel it at
          // its first batch, and the user would never learn why. PREVIOUS, not
          // concurrent: doing this while another action is running is what
          // threw away the stop the user had just pressed.
          resetStop();
          showStop(true);
        }
        try {
          await fn();
          trace("pane", "action finished", { action, ms: Date.now() - startedAt });
          // A stopped action that ended tidily still has to SAY it stopped —
          // "Done." over work the user cancelled is the pane claiming credit
          // for something it did not do. This covers the paths that stop by
          // returning early (a deck run between items, Same Scale between
          // charts) rather than by throwing.
          if (isStopRequested()) {
            note(stopNote(), "err");
          } else if (settledNotes === settledAt && owns) {
            // `owns`, because "Done." is a claim about the PANE and not about
            // this handler: posted by a nested action it says the work is
            // finished while an insert is still drawing. The outer action will
            // post its own when it actually ends.
            note("Done.", "ok");
          }
        } catch (err) {
          // The user's own stop is not a failure, and reporting it as one
          // ("Failed: Stopped.") reads like the add-in broke.
          if (isStopped(err)) {
            trace("pane", "action stopped", { action, ms: Date.now() - startedAt });
            note(stopNote(err), "err");
          } else {
            /**
             * THE STACK, FOR THE ONE CLASS OF FAILURE THIS TRACE CANNOT PLACE.
             *
             * A host refusal names itself — `errorText` digs the Office.js code
             * and `debugInfo` out, and the trace line before it says which call
             * was in flight. A fault in OUR OWN code says only what it tripped
             * over, and on 2026-09-02 that was `Cannot read properties of
             * undefined (reading 'answer')`: a whole round abandoned at 83s,
             * the first occurrence in 161 crash records, on a host so sick that
             * `deckSlides` was unreadable from the first line and the deck
             * refused to list its slides four times before the throw.
             *
             * It cost an afternoon and was not found. `withTimeout` rejects
             * rather than resolving empty, `withProbeContext` always returns
             * `fn(...)` or throws, and the probe that was in flight returns on
             * every path — so reading the code ruled out the three obvious
             * sites and named none. There are 49 `.answer` reads in
             * `host-probe.ts` and no way to tell which one it was.
             *
             * One frame would have. It is recorded only for a native `Error`
             * with a stack, and only the first few frames: a RichApi.Error's
             * stack is Office.js's own plumbing and says nothing, and the whole
             * record is capped at what a crash log can carry.
             *
             * NOT A FIX. The fault is still there and still unlocated; this is
             * so the next occurrence is the last one that has to be guessed at.
             */
            const stack =
              err instanceof Error && typeof err.stack === "string"
                ? err.stack.split("\n").slice(0, 6).join(" | ").slice(0, 600)
                : null;
            trace("pane", "action failed", {
              action,
              ms: Date.now() - startedAt,
              error: errorText(err),
              ...(stack ? { stack } : {}),
            });
            // errorText, not err.message: a RichApi.Error's message is generic
            // ("An internal error has occurred") and the useful part is in code
            // and debugInfo, which String(err) throws away.
            note("Failed: {error}", "err", { error: errorText(err) });
          }
        } finally {
          actionsInFlight = Math.max(0, actionsInFlight - 1);
          /**
           * THE LAST ONE OUT TURNS OFF THE LIGHTS — not the one that turned them
           * on.
           *
           * Gating this on `owns` (taken at entry) is only right while actions
           * finish in the order they started, and they need not: the outer
           * action here is a slow insert and the nested one a fast element, but
           * an insert that returned FIRST would tidy up while the element was
           * still running — hiding Stop and stopping the watchdog clock under
           * it, which is this same defect with the two swapped. Reading the
           * count after the decrement is order-independent.
           */
          if (actionsInFlight === 0) {
            stopElapsed();
            showStop(false);
            resetStop();
          }
          // Only re-enable what this call disabled — never resurrect a button
          // some other state (no host, no selection) means to keep dead.
          //
          // `lock` is captured BEFORE `fn()`, so a button the HANDLER itself
          // disabled during the action was still in it and came back to life.
          // "Clean up the last round" is the case: it empties `tidyable` and
          // disables itself on purpose, because after a partial sweep there is
          // no longer a list it trusts — and this line undid that, so a second
          // press printed a GREEN "Cleaned up — 0 slide(s) removed." over slides
          // the host had just refused. `keepDisabled` is how a handler says it
          // means it.
          for (const b of lock) {
            if (b.dataset.keepDisabled) {
              delete b.dataset.keepDisabled;
              continue;
            }
            b.disabled = false;
          }
          // Last: this releases the selection watcher, and it must not be let
          // loose while the lines above are still touching the pane.
          hostWorkFinished();
        }
      };
    // Not through `guard()`: this button must stay live precisely WHILE a
    // guarded action is running, which is the one state guard() disables things
    // in. It queues no host work of its own — it sets a flag the render loops
    // read at their next batch boundary.
    // The button's own "Stopping…" feedback lives with the strip — see
    // `onStopRequested`.
    onStopRequested(requestStop);
    insertBtn.addEventListener(
      "click",
      guard(() => doInsert(false)),
    );
    insertNewBtn.addEventListener(
      "click",
      guard(() => doInsert(true)),
    );
    loadBtn.addEventListener("click", guard(doLoadSelection));
    $("selection-banner-load").addEventListener("click", guard(doLoadSelection));
    // Explode needs the same host surface as "Edit selected chart" (it reads the
    // selection's tag), so it lives or dies with the same gate.
    const explodeBtn = $("explode") as HTMLButtonElement;
    explodeBtn.disabled = false;
    explodeBtn.addEventListener("click", guard(doExplode));
    watchSelection();
    const sameScaleBtn = $("same-scale") as HTMLButtonElement;
    sameScaleBtn.disabled = false;
    sameScaleBtn.addEventListener(
      "click",
      guard(() => doSameScale("deck")),
    );
    const sameScaleSelBtn = $("same-scale-sel") as HTMLButtonElement;
    sameScaleSelBtn.disabled = false;
    sameScaleSelBtn.addEventListener(
      "click",
      guard(() => doSameScale("selection")),
    );
    const batchBtn = $("json-insert-batch") as HTMLButtonElement;
    batchBtn.disabled = false;
    batchBtn.addEventListener(
      "click",
      guard(async () => {
        const parsed = JSON.parse(($("json-io") as HTMLTextAreaElement).value);
        const configs: ChartConfig[] = Array.isArray(parsed) ? parsed : [parsed];
        // A write like any other: it adds slides, and `addSlideForChart` names
        // the one it added by diffing the deck, which another write adding one
        // at the same moment makes unattributable.
        const ran = await inWriteTurn(() => insertChartBatch(configs));
        // Stopped between charts: `guard` posts the stop, and a count here would
        // read as a verdict on a batch that was cut short.
        if (ran.stopped) return;
        /**
         * ONE NOTE, COMPOSED — the fourth instance of this class.
         *
         * These were three sequential `note()` calls into a channel that holds
         * ONE value, so the last write won and every earlier fact was gone.
         * With both a rescue and a degrade only the degraded clause survived,
         * which is the worst of the three outcomes: the rescued charts are
         * exactly the ones "Explode to native shapes" turns back, so the user
         * was steered away from the one control that recovers them.
         * `pane-host-actions.test.ts` already guards that steering from the
         * other direction.
         *
         * `sameScaleNote` is the composer the insert, update and same-scale
         * sites already share — outcome first, one clause per non-zero
         * qualifier, `err` only when something actually degraded or was
         * skipped. The clause keys are prefix-free, so composing them does not
         * say "Inserted" twice.
         */
        const said = sameScaleNote({
          ...batchClauses(ran, configs.length),
          rescued: ran.rescued
            ? t(
                '{n} chart(s) were too dense for this host and went in as pictures — "Explode to native shapes" turns them back.',
                { n: ran.rescued },
              )
            : "",
          degraded: ran.degraded ? t("{n} image chart(s) fell back to native shapes.", { n: ran.degraded }) : "",
        });
        note(said.text, said.status);
      }),
    );
    // Elements insert at a small default offset (they're compact shapes).
    for (const [id, scene] of [
      ["harvey-insert", harveyScene],
      ["check-insert", checkScene],
      ["flow-insert", flowScene],
      ["kpi-insert", kpiScene],
      [
        "table-insert",
        () => buildTableScene(tableCells(), 480, { totalRow: ($("table-total") as HTMLInputElement).checked }),
      ],
    ] as const) {
      const btn = $(id) as HTMLButtonElement;
      btn.disabled = false;
      btn.addEventListener(
        "click",
        guard(async () => {
          const built = scene();
          /**
           * ELEMENTS GET THE SAME TREATMENT AS CHARTS, and they are where it
           * matters most: a Harvey ball is a WEDGE at every fraction between 1%
           * and 99% — 0% and 100% are ellipses and survive, so a host without
           * rotation loses exactly the informative range and draws an empty
           * ring — and a table `[up]`/`[down]` cell is an arrowhead that
           * vanishes while its text stays.
           *
           * This path calls `insertSceneIntoSlide` directly and never went near
           * `chartPicture`, so shipping the guard on the chart path alone left
           * the two element kinds that need it most dropping their glyphs in
           * silence.
           */
          const undrawable = await pictureForUndrawableMarks(built);
          await insertSceneIntoSlide(
            built,
            { left: 120, top: 160, ...(undrawable?.png ? { pictureBase64: undrawable.png } : {}) },
            phaseNote,
          );
          // AFTER the insert, like every other warning here: the insert's first
          // act is `onPhase("context")`, which overwrites a note posted before
          // it. See `chartPicture`'s own comment.
          // A picture is a SUCCESS — the element went in complete — so it settles as
          // "ok"; only the shapes-with-marks-missing case is an error.
          if (undrawable) note(undrawable.warn, undrawable.png ? "ok" : "err");
        }),
      );
    }
    agendaBtn.disabled = false;
    agendaBtn.addEventListener(
      "click",
      guard(async () => {
        const chapters = agendaChapters();
        /**
         * A SILENT RETURN IS "Done." IN GREEN OVER AN INSERT THAT NEVER HAPPENED.
         *
         * `guard` closes out an action that posted no end state of its own by
         * printing "Done." in green — see `settledNotes`, which counts
         * settlements precisely so that fallback is reliable. That makes a bare
         * `return` here the one thing this pane must not do: press Insert with
         * the chapters box empty — or holding nothing but blank lines, which
         * `agendaChapters` filters away — and the pane reported success for zero
         * slides. A verdict that cannot tell "did the thing" from "did nothing"
         * is the defect class this file has spent the most effort on.
         *
         * An "err" note rather than a disabled button, and that is a choice: the
         * pane's other two refusals — "No steps to copy yet." and "No run to
         * save yet…" — let the press land and then say why nothing came of it. A
         * button that greys itself out says only that it is unavailable, never
         * which of the pane's boxes is the empty one.
         */
        if (!chapters.length) {
          note("Nothing inserted — the agenda chapters box is empty. Put one chapter per line.", "err");
          return;
        }
        await insertAgendaSlides(chapters.map((_, i) => buildAgendaScene(chapters, { highlight: i })));
      }),
    );
    // A call we gave up on may still answer. Whatever it says is the only
    // evidence we get about a host that went quiet, so surface it even though
    // the action has already failed — the note is stale by then, but the
    // information is what a bug report needs.
    onLateSync((msg) => note("Host answered late — {message}", "err", { message: msg }));
    /**
     * The Testing panel, loaded ONLY when the pane was opened with `?harness=1`.
     *
     * ── WHAT THIS TAKES OUT OF WHAT A USER DOWNLOADS ────────────────────────
     * Six modules, ~13,400 lines, none of which any user has ever been able to
     * reach: `harness-ui.ts` and the five files imported by it and nothing else
     * in `src/` — `selftest.ts`, `host-probe.ts`, `experiments.ts`,
     * `core/demo.ts` and `crashlog.ts`. Every published build has shipped the
     * project's own test harness to every customer.
     *
     * The static `import { wireHarness } from "./harness-ui"` was the only thing
     * holding them in, which is what yesterday's extraction was for.
     *
     * ── A BUILD FLAG WOULD HAVE BEEN WRONG ──────────────────────────────────
     * `TESTING_UI_NEEDS_OPT_IN`'s comment gives the reason and it applies here
     * with more force: a build flag means the bundle users get is not the bundle
     * the round loop tests, and this project's whole validation rests on those
     * being the same artifact — `round.mjs` refuses to run when HEAD and the
     * deployed stamp differ, for exactly that reason. A dynamic import is the
     * SAME artifact at the same sha, split into two files. One build, one
     * deployment; the driver's manifest asks for the second chunk and a user's
     * never does.
     *
     * ── THROUGH `lazy()`, WHICH EXISTS BECAUSE THIS FAILED ONCE ─────────────
     * A deploy replaces the whole hashed `assets/` directory, and a pane open
     * across one is holding an index that names chunks the server no longer has.
     * The 4:3 leg of the 2026-08-28 cycle died on exactly that, showing the user
     * a raw browser message about a URL. `lazy` turns it into a sentence about
     * reopening the pane. A bare `import()` here would reintroduce the failure
     * unnamed — which is worse than before, because until today nothing on this
     * path could produce it.
     *
     * ── AND IT IS CAUGHT, NOT THROWN ────────────────────────────────────────
     * A pane whose panel would not load is still a working pane: the product's
     * own controls are already wired above. So the note says what happened and
     * `wireInsert` resolves anyway. For the round driver this is the right
     * failure too — `round.mjs` will not find its buttons, and the pane says why
     * rather than looking like a build with no harness in it.
     *
     * PASSED, NOT IMPORTED: that module cannot import this one without closing
     * an ESM cycle — and `test/import-cycles.test.ts` deliberately does not
     * count dynamic imports, so from this line on it could no longer see one.
     * `guard` and `keepDisabled` are this closure's; the other two are module
     * scope. The status strip it also needs is `./status`, which both files
     * import.
     */
    if (harnessWanted) {
      try {
        const panel = await lazy(() => import("./harness-ui"), "the testing panel");
        panel.wireHarness({ guard, keepDisabled, boundedRaster, isWebHost });
        // ONLY NOW. See `revealTestingSection` — the section stays out of the
        // accessibility tree until its buttons have listeners, so the round
        // driver cannot find one it could click into nothing.
        revealTestingSection();
      } catch (err: unknown) {
        // Left hidden on purpose: a panel of dead buttons is worse than no
        // panel, and this is the note that says which happened.
        note(errorText(err), "err");
      }
    }
  } else {
    insertBtn.disabled = true;
    loadBtn.disabled = true;
    ($("agenda-insert") as HTMLButtonElement).disabled = true;
    note("Not running inside PowerPoint — use Download SVG, or sideload the manifest to insert native shapes.");
    // No host, so no panel to wire — and that was true before the panel became
    // a dynamic import too. Showing the section preserves exactly what this
    // branch has always rendered; hiding it here would be a new behaviour
    // smuggled in by a change about bundle size.
    revealTestingSection();
  }
}

// Ribbon deep-link: taskpane.html?kind=waterfall preselects a chart type;
// ?tab=elements opens a tab and ?el=harvey focuses that element's card
// (the ribbon's "Insert element" menu uses these).
const deepLink = new URLSearchParams(location.search);

/**
 * Does the Testing section have to be asked for, or is it simply there?
 *
 * **THE PRODUCT SHIPS ITS OWN TEST HARNESS IN ITS UI.** The Automation tab's
 * first half is `Testing` — demo deck, self-test, host probe, one experiment,
 * download run log, clean up the last round — and every published build has
 * carried it, ungated, to every user. It is written for the person who runs the
 * round loop, and it reads that way: "the fake host every test runs against",
 * "a full round takes minutes and leaves its slides behind", "clean up the last
 * round". A stranger cannot parse it, and two of those buttons change their
 * document.
 *
 * That is fine for a sideloaded tool and is a problem for a store listing,
 * where a reviewer opens every tab cold.
 *
 * **WHY A URL PARAMETER AND NOT A BUILD FLAG.** A build flag would mean the
 * bundle users get is not the bundle the round loop tests, and this project's
 * whole validation rests on those being the same artifact — `round.mjs` refuses
 * to run when HEAD and the deployed stamp differ, for exactly that reason. One
 * build, one deployment; only the manifest differs. `build-manifest.mjs`
 * already emits more than one manifest, so the harness gets one carrying
 * `?harness=1` and users get one that does not.
 *
 * **HIDDEN, NOT REMOVED.** `hidden` takes the section out of the accessibility
 * tree, which is the tree `round.mjs` searches with `find` — so an un-opted-in
 * pane genuinely cannot be driven — while leaving the nodes in place so the
 * queries app.ts makes at init keep working. Removing the subtree would mean
 * auditing every one of those, for no gain.
 *
 * **ON SINCE 2026-09-29, AND THE CONDITION FOR IT WAS THE DRIVER.** This shipped
 * `false` because flipping it alone would have hidden the section from the round
 * loop too and stopped it. `round.mjs` sideloads `manifest-harness.xml`, which
 * carries `?harness=1` on every task-pane URL, so the loop is unaffected and the
 * flip costs it nothing. The owner's call, made; what a user receives changed
 * with it.
 *
 * **AND SINCE THE PANEL BECAME A DYNAMIC IMPORT, IT DOES UNSHIP IT.** The five
 * modules only `harness-ui.ts` imports — ~13,400 lines — are a separate chunk
 * that a pane without this parameter never fetches. `hidden` is still what stops
 * a user SEEING the section; the import is what stops them downloading it.
 */
const TESTING_UI_NEEDS_OPT_IN = true;
/** Whether this pane is allowed the Testing panel at all. */
const harnessWanted = !TESTING_UI_NEEDS_OPT_IN || deepLink.get("harness") === "1";
if (TESTING_UI_NEEDS_OPT_IN && deepLink.get("harness") !== "1") {
  const testing = document.getElementById("testing-section");
  if (testing) testing.hidden = true;
  // HIDING A CONTROL DOES NOT TURN IT OFF, and the first draft of this gate
  // shipped exactly that trap. `#demo-trace` lives inside the section above,
  // ships `checked`, and `wireInsert` reads `traceToggle?.checked` at boot to
  // call `setTracing(true)` — which reaches `enableExtendedErrorLogging`. So
  // hiding the section would have left verbose tracing ON for every user, with
  // the only switch for it now invisible. `hidden` removes an element from the
  // accessibility tree; it does not uncheck a checkbox.
  //
  // Both halves, because the ORDER is not guaranteed: unchecking handles the
  // case where `wireInsert` has not run yet, and `setTracing(false)` handles
  // the case where it already has. Doing only one of them works by accident of
  // load order, which is the kind of fix that comes back.
  const traceToggle = document.getElementById("demo-trace") as HTMLInputElement | null;
  if (traceToggle) traceToggle.checked = false;
  setTracing(false);
}

/**
 * THE PANEL DOES NOT APPEAR UNTIL ITS BUTTONS WORK.
 *
 * `#testing-section` ships visible in `taskpane.html`, and until 2026-09-29 that
 * was safe: `wireHarness` ran synchronously inside `wireInsert`, so by the time
 * anything could read the DOM the listeners were on. A dynamic import opens a
 * window between the two in which every `demo-*` button is present and inert.
 *
 * THE ONE THAT READS IT IS THE ROUND DRIVER. `round.mjs` finds
 * `Probe, then self-test` BY NAME in the accessibility tree and clicks it; a
 * click in that window does nothing and the round dies as `no-run-button` or,
 * worse, as a run that never started. It has seconds of Playwright round-trips
 * to get there and the chunk is same-origin, so the race is not one you would
 * ever see — and a lost round costs half an hour to notice.
 *
 * So the section is hidden until the panel is wired, which makes "findable"
 * and "works" the same fact. This reuses exactly the mechanism `round.mjs`'s
 * own comment describes — "`hidden` takes the section out of the accessibility
 * tree, which is the tree `round.mjs` searches with `find`" — rather than adding
 * a second signal for the driver to learn.
 *
 * NOT IN THE GATE BLOCK ABOVE, deliberately: that block is the opt-OUT, matched
 * by `test/manifest.test.ts` as a unit, and this is the opposite case.
 */
if (harnessWanted) {
  const testing = document.getElementById("testing-section");
  if (testing) testing.hidden = true;
}

/** The panel is wired (or, on a non-host pane, never will be). Show it. */
function revealTestingSection(): void {
  if (!harnessWanted) return;
  const testing = document.getElementById("testing-section");
  if (testing) testing.hidden = false;
}

const requestedKind = deepLink.get("kind");
if (requestedKind && CHART_KINDS.some((k) => k.kind === requestedKind)) {
  applyConfig(sampleConfig(requestedKind as ChartKind), null, true);
}
// A shared chart link (#c=<base64 config>) reopens the exact chart. Applied
// after ?kind so an explicit link wins; malformed links are ignored silently.
if (location.hash.startsWith(CONFIG_HASH)) {
  try {
    const cfg = JSON.parse(decodeURIComponent(atob(location.hash.slice(CONFIG_HASH.length)))) as ChartConfig;
    if (cfg && typeof cfg === "object" && cfg.kind) {
      applyConfig({ ...DEFAULT_SIZE, ...cfg }, null);
      note("Chart loaded from a shared link.", "ok");
    }
  } catch {
    /* malformed share link — fall through to the default chart */
  }
}
const requestedTab = deepLink.get("tab");
if (requestedTab) {
  // Match on the dataset value rather than interpolating the parameter into a
  // selector: ?tab=chart"] made querySelector THROW at module top level, which
  // aborted the rest of boot — no build stamp, no size inputs, and no
  // wireInsert(), leaving the Insert button enabled with no click handler.
  // An unknown tab is now ignored silently, like a malformed share link.
  [...document.querySelectorAll<HTMLButtonElement>(".tabs .tab")]
    .find((el) => el.dataset.tab === requestedTab)
    ?.click();
}
const requestedEl = deepLink.get("el");
if (requestedEl) {
  const card = document.getElementById(`${requestedEl}-insert`)?.closest(".el-card");
  if (card) {
    card.scrollIntoView({ block: "center" });
    card.classList.add("el-flash");
    setTimeout(() => card.classList.remove("el-flash"), 1600);
  }
}

// Injected by vite (see vite.config.ts). Shown in the header so the running
// build is always identifiable — PowerPoint caches the pane, and a stale one is
// otherwise indistinguishable from a fixed one.
declare const __BUILD_STAMP__: string;
const stampEl = document.getElementById("build-stamp");
if (stampEl) stampEl.textContent = typeof __BUILD_STAMP__ === "string" ? __BUILD_STAMP__ : "dev";

/**
 * Say so when this pane is older than the site it came from.
 *
 * The stamp above has always been readable, and reading it is a habit the
 * runbook asks for — but it can only be checked against something you already
 * know, and the number you need is on GitHub. Twice now a round has been run on
 * a build that predated the fix it was meant to test, and the second time was
 * spent hard-reloading a pane that looked identical either way.
 *
 * The cause is not the reload. GitHub Pages serves the pane HTML with
 * `Cache-Control: max-age=600` and gives us no way to set headers, so for ten
 * minutes after a deploy PowerPoint hands back the cached page, which names the
 * previous hashed bundle — still in the browser's cache even after it 404s on
 * the server. `build.json` is written by `pages-postbuild.mjs` from the stamp
 * inside the built bundle, and is small enough to re-fetch every boot.
 *
 * **This is the first outbound request this add-in has ever made**, and that
 * matters beyond the feature: the standing read of the ~83 CSP `connect-src`
 * violations in the host console has been "not ours — we make no connections".
 * That argument is now weaker by one same-origin GET, so if those violations
 * change shape, look here first.
 *
 * Everything about it fails quiet. No `build.json` (a dev server, an older
 * deploy, a host CSP that blocks it) leaves the pane exactly as it was: this is
 * a convenience, and a diagnostic that breaks the pane it is diagnosing is
 * worse than the trap it replaces.
 */
async function warnIfStale(): Promise<void> {
  const running = typeof __BUILD_STAMP__ === "string" ? __BUILD_STAMP__ : "dev";
  if (!stampEl || running === "dev") return;
  try {
    // Cache-busted, or the check inherits the very caching it exists to detect.
    const res = await fetch(`/build.json?t=${Date.now()}`, { cache: "no-store" });
    if (!res.ok) return;
    const live = (await res.json())?.build;
    if (typeof live !== "string" || !live || live === running) return;
    stampEl.textContent = `${running} — SITE HAS ${live}`;
    stampEl.classList.add("stale");
    stampEl.title = "This pane is older than the deployed site. Hard-reload the whole PowerPoint tab (Ctrl+F5).";
    trace("pane", "the pane is older than the site", { running, live });
  } catch {
    /* offline, blocked, or no such file — say nothing rather than something wrong */
  }
}
void warnIfStale();

const chartWInput = $("chart-w") as HTMLInputElement | null;
const chartHInput = $("chart-h") as HTMLInputElement | null;
// Seed the inputs from state, then let them WRITE state on edit (state is the
// source of truth currentConfig reads). A sub-usable value is ignored so the
// preview holds its last good size instead of snapping to the default.
if (chartWInput) chartWInput.value = String(state.width);
if (chartHInput) chartHInput.value = String(state.height);
const syncSizeFromInputs = () => {
  const w = Number(chartWInput?.value);
  const h = Number(chartHInput?.value);
  if (Number.isFinite(w) && w >= 80) state.width = w;
  if (Number.isFinite(h) && h >= 60) state.height = h;
  renderPreview();
};
chartWInput?.addEventListener("input", syncSizeFromInputs);
chartHInput?.addEventListener("input", syncSizeFromInputs);

/**
 * Resolves once the Testing panel has been wired — or once it is settled that it
 * will not be.
 *
 * ── WHY AN EXPORTED PROMISE AND NOT A TEST TWEAK ────────────────────────────
 * The panel's chunk is loaded with `import()`, which resolves in a later
 * microtask than `app.ts`'s own evaluation. So between the module finishing and
 * this promise settling there is a window in which `#demo-insert` exists in the
 * DOM and has no listener — and a click in that window does nothing, silently.
 *
 * `test/pane-state.test.ts` clicks one microtask after boot:
 *
 *     demo.click();
 *     await Promise.resolve();
 *     expect(demo.disabled).toBe(true);
 *
 * which a dynamic import cannot span. There are 66 `demo-*` / `experiment-*`
 * lookups across the two pane test files, and patching them one at a time is
 * this repo's most-repeated defect — the fix that reached all but one call site.
 * One signal every caller waits on is the fix that cannot be half-applied.
 *
 * ── IT RESOLVES ON FAILURE TOO, DELIBERATELY ────────────────────────────────
 * "The harness wiring has been ATTEMPTED" is the useful contract. A rejection
 * would have to be handled by every awaiting caller, and a stale-build failure
 * is already reported where a person can see it — the note. A test that wants to
 * know the panel is really there should assert on the panel.
 *
 * ── AND IT IS ALSO THE DRIVER'S SIGNAL ──────────────────────────────────────
 * `round.mjs` waits for the Testing section in the accessibility tree, which is
 * the same fact from the outside. This is the inside view of it, for anything in
 * the page that needs to know.
 *
 * Starts resolved so that a pane which never reaches `wireInsert` — no Office,
 * and the non-host branch — is not something to wait on forever.
 */
export let harnessReady: Promise<void> = Promise.resolve();

if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(() => {
    harnessReady = wireInsert();
    // ASK AGAIN NOW THAT THERE IS AN ANSWER. See `syncHostOnlyButtons`: the
    // module-scope call above ran before `Office.context` existed and disabled
    // both deck-style buttons for the whole session.
    syncHostOnlyButtons();
    // The deck's own style, if it carries one. Fired and forgotten: the pane is
    // usable before it answers, and a host that cannot store one (or a deck
    // that has none) simply leaves the browser's style in force. It re-renders
    // only when there is something to show, so an ordinary load does not flash.
    // WARM FIRST, THEN READ. The first custom-XML call after a pane loads fails
    // on this host and the second works — seven rounds, and the diagnostic probe
    // (always the second call) has answered on every one of them. `#602` tried
    // retrying inside the read and `#603` reverted it: the read's own retry
    // spent the good second call and left the probe third, so the probe stopped
    // answering too. Spending it HERE costs one thrown-away count and leaves the
    // real read as the second call.
    //
    // Still fired and forgotten — the pane is usable before any of this answers.
    void warmCustomXmlSurface()
      .then(() => readDeckStyle())
      .then((style) => {
        if (!style) return;
        deckStyle = style;
        // DRAWN, NOT RENDERED. renderPreview arms Auto-update, and this read
        // can land long after a chart was opened: a chart nobody had edited was
        // rewritten with the deck's style, depending only on whether the read
        // or the person's click came first. The pane is learning here, not
        // editing, as when a chart is opened (applyConfig draws with
        // drawPreview for the same reason).
        drawPreview();
      });
    try {
      localizePane(Office.context.displayLanguage);
    } catch {
      /* no display language available */
    }
  });
} else {
  harnessReady = wireInsert();
  localizePane(new URLSearchParams(location.search).get("lang") ?? undefined);
}
