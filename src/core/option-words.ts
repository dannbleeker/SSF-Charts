import type { ChartConfig, Series } from "./types";

/**
 * The options of a config that are one of a few words, or a switch, and the one place where they are read. A config is written by hand and
 * by other programs, and each layout used to compare the word itself, some with the default and some with another one: a misspelled
 * one landed in whichever branch was left over ("Tukey" drew min-max whiskers, "bars" drew dots, and "false" was on).
 */

type WordsOf<V> = NonNullable<V> extends infer U ? (U extends string ? (string extends U ? never : U) : never) : never;
type WordFields<T> = { [K in keyof T]-?: [WordsOf<T[K]>] extends [never] ? never : K }[keyof T];
type ListedWords<V> = NonNullable<V> extends readonly (infer U)[] ? WordsOf<U> : never;
type ListFields<T> = { [K in keyof T]-?: [ListedWords<T[K]>] extends [never] ? never : K }[keyof T];
type SwitchFields<T> = { [K in keyof T]-?: [Extract<NonNullable<T[K]>, boolean>] extends [never] ? never : K }[keyof T];

/**
 * Every word option, every list of words and every switch of `T`: the type names each one, and each word, that the table lacks. An entry
 * of a list that is none of its words is left out, or is `unknown` where each place in the list has a meaning.
 */
type Options<T> = {
  words: { [K in WordFields<T>]: Record<WordsOf<T[K]>, true> };
  switches: Record<SwitchFields<T>, true>;
} & ([ListFields<T>] extends [never] ? unknown : { lists: Lists<T> });
type Lists<T> = { [K in ListFields<T>]: { words: Record<ListedWords<T[K]>, true>; unknown?: ListedWords<T[K]> } };
type PartsWithOptions = {
  [K in keyof ChartConfig]-?: NonNullable<ChartConfig[K]> extends readonly unknown[]
    ? never
    : NonNullable<ChartConfig[K]> extends object
      ? [
          | WordFields<NonNullable<ChartConfig[K]>>
          | ListFields<NonNullable<ChartConfig[K]>>
          | SwitchFields<NonNullable<ChartConfig[K]>>,
        ] extends [never]
        ? never
        : K
      : never;
}[keyof ChartConfig];

/** The options of the config itself. A `kind` no version knows is refused whole, and is not read here. */
const OWN: Options<Omit<ChartConfig, "kind">> = {
  words: {
    segmentOrder: { sheet: true, reverse: true, ascending: true, descending: true },
    categorySort: { ascending: true, descending: true },
    map: { us: true, eu: true, europe: true, world: true },
    render: { shapes: true, image: true },
  },
  switches: { horizontal: true, secondaryAxis: true, logScale: true, pareto: true },
};

/** `decimals` is a number or "auto" and is read by `authoredDecimalsCount`. */
type Part<K extends PartsWithOptions> = K extends "numberFormat"
  ? Omit<NonNullable<ChartConfig["numberFormat"]>, "decimals">
  : K extends "decorations"
    ? Omit<NonNullable<ChartConfig["decorations"]>, "plotKept">
    : NonNullable<ChartConfig[K]>;

const PARTS: { [K in PartsWithOptions]: Options<Part<K>> } = {
  data: { words: {}, switches: { dates: true } },
  decorations: {
    words: {
      tightLabelPriority: { columns: true, line: true },
      valueAxis: { datamarks: true },
      tickMode: { nice: true, data: true },
      gridShape: { polygon: true, circle: true },
      marginals: { x: true, y: true, both: true },
      barStyle: { bar: true, lollipop: true, dot: true, range: true },
      stepped: { before: true, after: true, center: true },
    },
    lists: { labelContent: { words: { value: true, percent: true, series: true, category: true } } },
    switches: {
      segmentLabels: true,
      seriesLabels: true,
      totals: true,
      grandTotal: true,
      categoryAxis: true,
      valueAxis: true,
      gridlines: true,
      connectors: true,
      hundredPercentNote: true,
      smooth: true,
      bridgeGaps: true,
      bump: true,
      slope: true,
      trajectory: true,
      summaryBars: true,
      criticalPath: true,
      sparkline: true,
      radarBand: true,
    },
  },
  numberFormat: { words: {}, switches: { forceSign: true, grouping: true, autoWhole: true, ownUnderTen: true } },
  pie: { words: {}, switches: { semi: true, variableRadius: true } },
  boxplot: {
    words: {
      whiskers: { tukey: true, minmax: true },
      quartileMethod: { exclusive: true, inclusive: true },
    },
    switches: { showMean: true, jitter: true, notch: true, meanSd: true },
  },
  heatmap: {
    words: {
      mode: { sequential: true, diverging: true, auto: true },
      totals: { row: true, column: true, both: true },
      symbols: { sign: true },
    },
    switches: { calendar: true, sizeEncode: true, cluster: true },
  },
  tilemap: { words: { shape: { square: true, hex: true }, glyph: { bars: true } }, switches: {} },
  scatter: {
    words: { spread: { x: true, y: true } },
    lists: {
      markers: {
        words: { circle: true, square: true, diamond: true, triangle: true, plus: true },
        // A place in the list is a group's.
        unknown: "circle",
      },
    },
    switches: {},
  },
  gantt: { words: { lanes: { owner: true } }, switches: { workdays: true } },
  radar: { words: {}, switches: { perSpoke: true, bars: true, stacked: true } },
  combo: {
    words: {
      columns: { stacked: true, clustered: true, stacked100: true, waterfall: true, mekko: true, area: true },
      lineAxes: { shared: true, independent: true },
    },
    switches: {},
  },
};

/** The two decorations that are objects with options of their own. */
const VARIANCE: Options<NonNullable<NonNullable<ChartConfig["decorations"]>["variance"]>> = {
  words: { mode: { absolute: true, percent: true } },
  switches: { goodIsUp: true },
};
const DIFFERENCE: Options<NonNullable<NonNullable<ChartConfig["decorations"]>["difference"]>> = {
  words: {},
  switches: { percent: true },
};

const SERIES: Options<Series> = {
  words: {
    pattern: { diagonal: true, crosshatch: true, dots: true, horizontal: true },
    type: { column: true, line: true, marker: true },
    scenario: { AC: true, PY: true, PL: true, BU: true, FC: true },
  },
  switches: {},
};

type List = { words: object; unknown?: string };
type Table = {
  words: Record<string, object | undefined>;
  lists?: Record<string, List | undefined>;
  switches: Record<string, true | undefined>;
};

/** Longer than any option word with the spaces around it: a text of megabytes is not trimmed to find that out. */
const MAX_WORD = 40;

/** What an option written as `v` says: one of its words or a switch's yes or no, however it is spelled, or undefined for none of them. */
function read(v: unknown, words: object | undefined, isSwitch: boolean): unknown {
  if (typeof v !== "string") return isSwitch ? v : undefined;
  const said = v.length > MAX_WORD ? "" : v.trim().toLowerCase();
  const word = Object.keys(words ?? {}).find((w) => w.toLowerCase() === said);
  if (word !== undefined || !isSwitch) return word;
  return said === "true" ? true : said === "false" ? false : undefined;
}

/** Whether a switch written as `v` is on. */
export const saysYes = (v: unknown): boolean => read(v, undefined, true) === true;

/** A list of words as `v` says it; one word is a list of one. Undefined when it says none of them; a list written empty stays so. */
function readList(v: unknown, { words, unknown }: List): unknown {
  if (Array.isArray(v) && v.length === 0) return v;
  const given: unknown[] = Array.isArray(v) ? v : [v];
  const said = given.map((e) => read(e, words, false));
  if (said.every((e) => e === undefined)) return undefined;
  const kept = said.map((e) => e ?? unknown).filter((e) => e !== undefined);
  return Array.isArray(v) && kept.length === v.length && kept.every((e, i) => e === v[i]) ? v : kept;
}

/** `rec` with its word options and switches read; one that says nothing is taken out, so the default holds. The SAME object when all are fine. */
function readOptions(rec: Record<string, unknown>, { words, lists = {}, switches }: Table): Record<string, unknown> {
  let out: Record<string, unknown> | undefined;
  for (const k of [...Object.keys(words), ...Object.keys(lists), ...Object.keys(switches)]) {
    const v = rec[k];
    if (v == null) continue;
    const list = lists[k];
    const said = list ? readList(v, list) : read(v, words[k], switches[k] === true);
    if (said === v) continue;
    out ??= { ...rec };
    if (said === undefined) delete out[k];
    else out[k] = said;
  }
  return out ?? rec;
}

/** The options of the config itself, of one of its parts, or of a decoration that is an object. */
export const readOwnOptions = (cfg: Record<string, unknown>): Record<string, unknown> => readOptions(cfg, OWN);
export const readSeriesOptions = (s: Record<string, unknown>): Record<string, unknown> => readOptions(s, SERIES);
export function readPartOptions(part: string, rec: Record<string, unknown>): Record<string, unknown> {
  const table = Object.keys(PARTS).includes(part) ? PARTS[part as PartsWithOptions] : undefined;
  let out = table ? readOptions(rec, table) : rec;
  if (part !== "decorations") return out;
  for (const [k, t] of [
    ["variance", VARIANCE],
    ["difference", DIFFERENCE],
  ] as const) {
    const v = out[k];
    if (!v || typeof v !== "object" || Array.isArray(v)) continue;
    const said = readOptions(v as Record<string, unknown>, t);
    if (said !== v) out = { ...out, [k]: said };
  }
  return out;
}
