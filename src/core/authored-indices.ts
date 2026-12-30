import { finiteNumber } from "./authored-number";
import { isRecord } from "./config-parts";
import { MAX_DECORATION_ITEMS } from "./node-estimate";
import type { ChartConfig } from "./types";

/**
 * A list of category or series indices read from authored JSON: a LIST, or nothing. The layouts iterate these, so a scalar
 * would throw. A single number becomes a one-entry list rather than dropped: writing one index without its brackets
 * (`"totalIndices": 5`) is the natural slip and its reading is not in doubt.
 */
export function authoredIndices(v: unknown): number[] | undefined {
  if (!Array.isArray(v)) {
    const one = finiteNumber(v);
    return one === undefined ? undefined : [one];
  }
  const kept = v
    .map(finiteNumber)
    .filter((i): i is number => i !== undefined)
    .slice(0, MAX_DECORATION_ITEMS);
  return kept.length === v.length && kept.every((i, k) => i === v[k]) ? (v as number[]) : kept;
}

/**
 * `waterfall.detailGroups` as the layout can read it: groups with a finite `of` (the parent) and `indices` (read as
 * `authoredIndices` does). A bare group is a list of one; a group with no parent or no members is dropped.
 */
export function authoredDetailGroups(v: unknown): unknown[] | undefined {
  const list = Array.isArray(v) ? v : isRecord(v) ? [v] : undefined;
  if (!list) return undefined;
  const kept = list.slice(0, MAX_DECORATION_ITEMS).flatMap((g: unknown) => {
    if (!isRecord(g)) return [];
    const indices = authoredIndices(g.indices);
    const of = finiteNumber(g.of);
    if (of === undefined || !indices) return [];
    return [indices === g.indices && of === g.of ? g : { ...g, of, indices }];
  });
  return list === v && kept.length === list.length && kept.every((g, i) => g === list[i]) ? list : kept;
}

/** The mode a value line is drawn in, however it is spelled: a line of any other spelling, or of none, is at its value. */
function valueLineMode(mode: unknown): "mean" | "value" {
  return typeof mode === "string" && /^(mean|average)$/i.test(mode.trim()) ? "mean" : "value";
}

/** A value line in the mode it is drawn in, or null for one at a value that has none: it is not drawn, and is no line a difference arrow counts. */
export function drawnValueLine<T extends Record<string, unknown>>(line: T): T | null {
  const mode = valueLineMode(line.mode);
  if (mode === "value" && finiteNumber(line.value) === undefined) return null;
  return line.mode === mode ? line : { ...line, mode };
}

/** The axis a band is drawn over, however it is spelled: one that does not say it is over the categories is one of values. */
export function bandAxis(axis: unknown): "x" | "y" {
  return typeof axis === "string" && axis.trim().toLowerCase() === "x" ? "x" : "y";
}

/** The kinds whose bars a Pareto sorts. On another one `pareto` is not read. */
export const isPareto = (cfg: Pick<ChartConfig, "kind" | "pareto">): boolean =>
  !!cfg.pareto && (cfg.kind === "clustered" || cfg.kind === "combo");

type Read = (v: unknown) => unknown;
/** An object or a list is no index: the pane does sums with what it is handed, and some objects cannot be summed. */
const unread = (v: unknown) => (typeof v === "object" ? undefined : v);
/** The category a number names, as `categoryAt` reads it; one past the end is left there. */
const category: Read = (v) => {
  const n = finiteNumber(v);
  return n === undefined ? unread(v) : Math.max(0, Math.round(n));
};
const series: Read = (v) => finiteNumber(v) ?? unread(v);

/** `part` with each of `fields` read; a null is no index, and is left out. Anything that is no object comes back as it is. */
function reread(part: unknown, fields: Record<string, Read>): unknown {
  if (!isRecord(part)) return part;
  const out = { ...part };
  for (const [key, read] of Object.entries(fields)) {
    if (out[key] == null) delete out[key];
    else out[key] = read(out[key]) ?? undefined;
  }
  return out;
}

/** A band over categories with its ends in order, as it is drawn. */
function orderedBand(b: unknown): unknown {
  if (!isRecord(b) || bandAxis(b.axis) !== "x") return b;
  const band = reread(b, { axis: bandAxis, from: category, to: category }) as { from: number; to: number };
  return band.from > band.to ? { ...band, from: band.to, to: band.from } : band;
}

/** A value line in the mode and at the value it is drawn; null for one that is not. */
const settledLine: Read = (v) => (isRecord(v) ? drawnValueLine(reread(v, { value: series }) as typeof v) : v);

/**
 * A config whose every index into the categories and series is the number the engine reads there ("2", 1.6, a band from 3 to 1), and
 * whose value lines are in the mode the engine draws them. The pane takes a chart in through this: it moves the indices along with the
 * sheet's rows and columns, can move only a number, and shows the value lines in its own boxes.
 */
export function withReadIndices(cfg: ChartConfig): ChartConfig {
  const d = cfg.decorations as unknown;
  const each = (list: unknown, read: Read) => (Array.isArray(list) ? list.map(read) : list);
  const arrow = { from: category, to: category, series };
  const valueBands = cfg.kind === "scatter" || cfg.kind === "bubble";
  const decorations = reread(d, {
    cagr: (v) => reread(v, arrow),
    difference: (v) => reread(v, { ...arrow, fromValueLine: series }),
    variance: (v) => reread(v, { actual: series, reference: series }),
    callouts: (v) => each(v, (c) => reread(c, { category, series })),
    bands: (v) => (valueBands ? v : each(v, orderedBand)),
    valueLines: (v) => (Array.isArray(v) ? v.map(settledLine).filter((line) => line !== null) : v),
    valueLine: settledLine,
    forecastFrom: category,
    fillBetween: (v) => (Array.isArray(v) ? authoredIndices(v) : v),
  });
  const waterfall = reread(cfg.waterfall, {
    totalIndices: authoredIndices,
    spacerIndices: authoredIndices,
    detailGroups: authoredDetailGroups,
  });
  const pie = reread(cfg.pie, { explode: authoredIndices, breakout: authoredIndices });
  const butterfly = reread(cfg.butterfly, { split: series });
  return { ...cfg, decorations, waterfall, pie, butterfly } as ChartConfig;
}
