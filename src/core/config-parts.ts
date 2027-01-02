import { maxOf } from "./agg";
import { finiteNumber } from "./authored-number";
import { labelText } from "./authored-text";
import { MAX_CATEGORIES, MAX_DECORATION_ITEMS, MAX_SERIES } from "./node-estimate";
import { readOwnOptions, saysYes, readPartOptions, readSeriesOptions } from "./option-words";
import type { ChartConfig, ChartData } from "./types";

/**
 * An object of named fields. A list is none: spread or copied as one, it is a field for each entry, and a list of fifteen million
 * zeros in place of a series cost eighteen seconds a build.
 */
export const isRecord = (v: unknown): v is Record<string, unknown> => !!v && typeof v === "object" && !Array.isArray(v);

/**
 * The most characters a chart's config may have as JSON; no reader opens a longer one, and the scripts refuse to write it (what the pane can hold is far below). The largest the
 * engine accepts is 4096 categories x 256 series, 1,048,576 numbers of at most 25 characters each, so 26.2 MB; labels, names and
 * options fit in the margin up to 32 MiB.
 */
export const MAX_CONFIG_CHARS = 32 * 1024 * 1024;

/** Is the config longer than any reader opens? */
export const tooLong = (cfg: unknown): boolean => (JSON.stringify(cfg) ?? "").length > MAX_CONFIG_CHARS;

/** Levels of lists and objects inside one another in a chart's config; a real one has five or six. */
export const MAX_CONFIG_LEVELS = 32;

/**
 * Is the config nested deeper than any chart is? A field no one reads, a hundred thousand lists inside one another, is 200 KB and
 * loads, and then no `JSON.stringify` can write the chart: Insert and the exports ended in "Maximum call stack size exceeded". A
 * deck's chart is asked before it is parsed (`configTagValue`).
 */
export function tooDeep(value: unknown, levels = MAX_CONFIG_LEVELS): boolean {
  if (typeof value !== "object" || value === null) return false;
  if (levels === 0) return true;
  return (Array.isArray(value) ? value : Object.values(value)).some((v: unknown) => tooDeep(v, levels - 1));
}

/** The most lists, objects and named fields a config may hold: a chart at every limit has some thousands, and going over millions of them costs seconds. */
export const MAX_CONFIG_PARTS = 500_000;

/**
 * Does the config hold more lists, objects and named fields than any chart does? No reader opens one (`configTagValue`). Asked before
 * `tooDeep`, which goes over every one of them.
 */
export function tooManyParts(cfg: unknown): boolean {
  const open: unknown[] = [cfg];
  for (let n = 0; open.length;) {
    const part = open.pop();
    if (typeof part !== "object" || part === null) continue;
    const fields = Array.isArray(part) ? 0 : Object.keys(part).length;
    n += 1 + fields;
    if (n > MAX_CONFIG_PARTS) return true;
    for (const v of Array.isArray(part) ? part : Object.values(part))
      if (typeof v === "object" && v !== null) open.push(v);
  }
  return false;
}

/** More fields than any part of a chart's settings has (the most is about 40). */
const MAX_FIELDS = 200;

/** More label nudges than a person makes: they are one field a label, and a million of them cost seconds at every build. */
const MAX_OFFSETS = 10_000;

/**
 * An object of settings with its first `max` fields; the SAME object when it has no more. Settings are copied at
 * every step of a build, so a million stray fields in a deck's chart cost up to fourteen seconds each time it was drawn.
 */
export function fewFields<T>(rec: T, max = MAX_FIELDS): T {
  if (!isRecord(rec)) return rec;
  const keys = Object.keys(rec);
  if (keys.length <= max) return rec;
  return Object.fromEntries(keys.slice(0, max).map((k) => [k, (rec as Record<string, unknown>)[k]])) as T;
}

/** Points; nobody nudges a label past the largest chart. */
const MAX_NUDGE = 10_000;
const isNudge = (d: number | undefined): d is number => d !== undefined && Math.abs(d) <= MAX_NUDGE;

/** The label nudges `cleanOffsets` has returned, which it does not go over again. */
const cleanedOffsets = new WeakSet<object>();

/**
 * Drop label nudges (of `plainParts`, so not too many) that are no number or longer than `MAX_NUDGE` (they corrupt a node's coords): the label stays where it was laid.
 *
 * What it returns is remembered and handed back as it is when it comes in again, since small multiples normalise the
 * same entries once per panel. The result is not changed after it is returned: it belongs to a config this module built.
 */
export function cleanOffsets(
  offs: Record<string, { dx: number; dy: number }>,
): Record<string, { dx: number; dy: number }> {
  if (cleanedOffsets.has(offs)) return offs;
  // With no prototype, so that a nudge named "__proto__" is one more name.
  const out = Object.create(null) as Record<string, { dx: number; dy: number }>;
  for (const [k, o] of Object.entries(offs)) {
    const [dx, dy] = [finiteNumber(o?.dx), finiteNumber(o?.dy)];
    if (isNudge(dx) && isNudge(dy)) out[k] = dx === o.dx && dy === o.dy ? o : { dx, dy };
  }
  cleanedOffsets.add(out);
  return out;
}

/** The fields of `T` that hold an object or a list. */
export type ObjectFields<T> = { [K in keyof T]-?: NonNullable<T[K]> extends object ? K : never }[keyof T];

/**
 * The parts of a config that are objects, each read field by field. The type names every such field of `ChartConfig` that this
 * list lacks, so a new part cannot be forgotten. `data` and `style` have checks of their own.
 */
const OBJECT_PARTS: Record<Exclude<ObjectFields<ChartConfig>, "data" | "style">, true> = {
  numberFormat: true,
  labels: true,
  pie: true,
  waterfall: true,
  decorations: true,
  scale: true,
  axisBreak: true,
  boxplot: true,
  heatmap: true,
  combo: true,
  multiples: true,
  scatter: true,
  radar: true,
  gantt: true,
  butterfly: true,
  tilemap: true,
  otherBucket: true,
  labelOffsets: true,
};

/** The decorations with no more entries in a list than are drawn, and few fields in each; the SAME object when nothing is cut. */
function fewDecorations(decor: object): object {
  const out: Record<string, unknown> = { ...decor };
  for (const [k, v] of Object.entries(decor)) {
    if (!Array.isArray(v)) out[k] = fewFields(v);
    else {
      // Entries that are no object do not count, as they do not for the engine.
      const entries = v.length > MAX_DECORATION_ITEMS ? v.filter(isRecord) : v;
      const kept = entries.slice(0, MAX_DECORATION_ITEMS).map((e: unknown) => fewFields(e));
      if (kept.length < v.length || kept.some((e, i) => e !== v[i])) out[k] = kept;
    }
  }
  return Object.entries(decor).some(([k, v]) => out[k] !== v) ? out : decor;
}

/** A series' `stack` is a number written any way a config may write one; anything else is no stack of its own. */
function readStack(s: Record<string, unknown>): Record<string, unknown> {
  if (s.stack == null || typeof s.stack === "number") return s;
  return { ...s, stack: finiteNumber(s.stack) };
}

/** `data` with the options of the series that are drawn read; the SAME object when all are fine. */
function dataOptions(given: Record<string, unknown>): Record<string, unknown> {
  const data = readPartOptions("data", given);
  if (!Array.isArray(data.series)) return data;
  const all: unknown[] = data.series;
  const drawn = all.slice(0, MAX_SERIES);
  const read = drawn.map((s) => (isRecord(s) ? readStack(readSeriesOptions(s)) : s));
  return read.every((s, i) => s === drawn[i]) ? data : { ...data, series: read.concat(all.slice(MAX_SERIES)) };
}

/**
 * The config with every object-valued part that is not a plain object taken out, and with no more fields and list entries than are
 * read: the ONE place where that is judged, for the engine, the pane and the scripts. `"numberFormat": "0.0%"` is an easy slip by
 * hand, and text spread as an object is one entry a character. The options that are a word or a switch are read here too
 * (`option-words.ts`). The SAME object comes back when every part is fine.
 */
export function plainParts(cfg: ChartConfig): ChartConfig {
  if (!cfg || typeof cfg !== "object") return cfg;
  let out: Record<string, unknown> | undefined;
  for (const k of Object.keys(OBJECT_PARTS)) {
    const given = (cfg as unknown as Record<string, unknown>)[k];
    // All of small multiples' own options may be left out, so a plain "on" says it all.
    const v = k === "multiples" && saysYes(given) ? {} : given;
    if (v == null || cleanedOffsets.has(v)) continue;
    const plain = isRecord(v);
    let kept: object | undefined = plain ? fewFields(v, k === "labelOffsets" ? MAX_OFFSETS : undefined) : undefined;
    if (kept && k === "decorations") kept = fewDecorations(kept);
    if (kept) kept = readPartOptions(k, kept as Record<string, unknown>);
    if (kept === given) continue;
    out ??= { ...cfg } as unknown as Record<string, unknown>;
    if (plain) out[k] = kept;
    else delete out[k];
  }
  const own = (out ?? cfg) as unknown as Record<string, unknown>;
  const data = isRecord(own.data) ? dataOptions(own.data) : own.data;
  return readOwnOptions(data === own.data ? own : { ...own, data }) as unknown as ChartConfig;
}

/**
 * The lists of a config that hold more entries than are drawn, by their name in it: only the first `drawn` count. For the scripts,
 * which have no pane to say it. An entry the engine passes over (no object in a list of objects, no number in a list of indices)
 * does not count here either, so a list that is drawn whole is never named.
 */
export function partsCut(cfg: ChartConfig): { part: string; given: number; drawn: number }[] {
  const objects = (v: unknown) => (Array.isArray(v) ? v.filter(isRecord).length : 0);
  const indices = (v: unknown) => (Array.isArray(v) ? v.filter((i) => finiteNumber(i) !== undefined).length : 0);
  const { waterfall, pie } = plainParts(cfg);
  const groups: unknown = waterfall?.detailGroups;
  const lists: [string, number, number][] = [
    ["categories", Array.isArray(cfg.data?.categories) ? cfg.data.categories.length : 0, MAX_CATEGORIES],
    ["series", Array.isArray(cfg.data?.series) ? cfg.data.series.length : 0, MAX_SERIES],
    ...Object.entries(isRecord(cfg.decorations) ? cfg.decorations : {}).map(([k, v]): [string, number, number] => [
      k,
      objects(v),
      MAX_DECORATION_ITEMS,
    ]),
    ["totalIndices", indices(waterfall?.totalIndices), MAX_DECORATION_ITEMS],
    ["spacerIndices", indices(waterfall?.spacerIndices), MAX_DECORATION_ITEMS],
    ["detailGroups", objects(groups), MAX_DECORATION_ITEMS],
    [
      "indices",
      maxOf(Array.isArray(groups) ? groups.map((g: { indices?: unknown }) => indices(g?.indices)) : [], 0),
      MAX_DECORATION_ITEMS,
    ],
    ["explode", indices(pie?.explode), MAX_DECORATION_ITEMS],
    ["breakout", indices(pie?.breakout), MAX_DECORATION_ITEMS],
    ["labelOffsets", isRecord(cfg.labelOffsets) ? Object.keys(cfg.labelOffsets).length : 0, MAX_OFFSETS],
  ];
  return lists.flatMap(([part, given, drawn]) => (given > drawn ? [{ part, given, drawn }] : []));
}

/** The rows of `data` that hold one value a category beside the series. Every check of value cells walks these too. */
export const VALUE_ROWS = ["hundredPercent", "xExtent"] as const;

/** The series and value rows that hold values past the last category, which no chart draws; blanks there are nothing lost. */
export function valuesPastCategories(data: ChartData | undefined): { name: string; given: number }[] {
  if (!Array.isArray(data?.series) || !Array.isArray(data.categories)) return [];
  const n = data.categories.length;
  const rows: [string, unknown][] = [
    ...data.series.map((s, i): [string, unknown] => [labelText(s?.name).trim() || `Series ${i + 1}`, s?.values]),
    ...VALUE_ROWS.map((row): [string, unknown] => [row, data[row]]),
  ];
  return rows.flatMap(([name, values]) => {
    if (!Array.isArray(values) || values.length <= n || !values.slice(n).some((v) => v != null && v !== "")) return [];
    return [{ name, given: values.length }];
  });
}

/** The part of a chart's `data` that keeps it from being a chart: a list that is none, or the first series that is no object with a list of values. */
export type DataFault = { part: "categories" | "series" } | { part: "entry"; at: number };

/** The one rule for the pane, which refuses such a chart, and the skill's scripts, which would write one it cannot open. */
export function dataFault(data: Record<string, unknown>): DataFault | null {
  const { categories, series } = data;
  if (!Array.isArray(categories)) return { part: "categories" };
  if (!Array.isArray(series)) return { part: "series" };
  const at = series.findIndex((s) => !isRecord(s) || !Array.isArray(s.values));
  return at < 0 ? null : { part: "entry", at };
}
