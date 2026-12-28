import { finiteNumber } from "./authored-number";
import { MAX_CATEGORIES, MAX_DECORATION_ITEMS, MAX_SERIES } from "./node-estimate";
import type { ChartConfig } from "./types";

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

/**
 * The config with every object-valued part that is not a plain object taken out, and with no more fields and list entries than are
 * read: the ONE place where that is judged, for the engine, the pane and the scripts. `"numberFormat": "0.0%"` is an easy slip by
 * hand, and text spread as an object is one entry a character. The SAME object comes back when every part is fine.
 */
export function plainParts(cfg: ChartConfig): ChartConfig {
  if (!cfg || typeof cfg !== "object") return cfg;
  let out: Record<string, unknown> | undefined;
  for (const k of Object.keys(OBJECT_PARTS)) {
    const v = (cfg as unknown as Record<string, unknown>)[k];
    if (v == null || cleanedOffsets.has(v)) continue;
    const plain = isRecord(v);
    let kept: object | undefined = plain ? fewFields(v, k === "labelOffsets" ? MAX_OFFSETS : undefined) : undefined;
    if (kept && k === "decorations") kept = fewDecorations(kept);
    if (kept === v) continue;
    out ??= { ...cfg } as unknown as Record<string, unknown>;
    if (plain) out[k] = kept;
    else delete out[k];
  }
  return (out as unknown as ChartConfig | undefined) ?? cfg;
}

/** The parts of a config that hold more entries than are drawn, by their name in it: only the first `drawn` count. For the scripts, which have no pane to say it. */
export function partsCut(cfg: ChartConfig): { part: string; given: number; drawn: number }[] {
  const lists: [string, unknown, number][] = [
    ["categories", cfg.data?.categories, MAX_CATEGORIES],
    ["series", cfg.data?.series, MAX_SERIES],
    ...(isRecord(cfg.decorations) ? Object.entries(cfg.decorations) : []).map(([k, v]): [string, unknown, number] => [
      k,
      v,
      MAX_DECORATION_ITEMS,
    ]),
    ["labelOffsets", isRecord(cfg.labelOffsets) ? Object.keys(cfg.labelOffsets) : undefined, MAX_OFFSETS],
  ];
  return lists.flatMap(([part, list, drawn]) =>
    Array.isArray(list) && list.length > drawn ? [{ part, given: list.length, drawn }] : [],
  );
}
