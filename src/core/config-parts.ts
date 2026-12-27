import { MAX_DECORATION_ITEMS } from "./node-estimate";
import type { ChartConfig } from "./types";

/**
 * An object of named fields. A list is none: spread or copied as one, it is a field for each entry, and a list of fifteen million
 * zeros in place of a series cost eighteen seconds a build.
 */
export const isRecord = (v: unknown): v is Record<string, unknown> => !!v && typeof v === "object" && !Array.isArray(v);

/**
 * The most characters a chart's config may have as JSON; no reader opens a longer one, so no writer may store it. The largest the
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
export const MAX_OFFSETS = 10_000;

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
    if (v == null) continue;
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
