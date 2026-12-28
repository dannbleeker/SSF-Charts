import { asksForPanels, carriedRowRoles } from "../core/chart";
import { isRecord } from "../core/config-parts";
import { comboColumns } from "../core/layout/combo-base";
import { paletteColor } from "../core/style";
import type { ChartConfig, Series } from "../core/types";
import { nameAxes } from "./nudge-names";
import { stackOrder } from "./sheet-model";

const isLine = (s: Series): boolean => s.type === "line" || s.type === "marker";

/** Whether a chart stands its stacks side by side; every other one takes its series in their order and reads no `stack`. */
function readsStacks(cfg: ChartConfig): boolean {
  const kind = cfg.kind ?? "stacked";
  if (asksForPanels(kind, cfg.multiples)) return false;
  return kind === "stacked" || (kind === "combo" && comboColumns(cfg) === "stacked");
}

/** The label nudges, with every number that counts series moved to the series' new place among the drawn ones. */
function movedNudges(cfg: ChartConfig, to: Map<number, number>): ChartConfig["labelOffsets"] {
  const offsets: unknown = cfg.labelOffsets;
  if (!isRecord(offsets)) return cfg.labelOffsets;
  const next: Record<string, unknown> = Object.create(null);
  for (const [key, value] of Object.entries(offsets)) {
    const hit = nameAxes(cfg.kind ?? "stacked", key);
    const name = hit?.axes.reduce<string>((acc, axis, i) => {
      const n = Number(hit.m[2 * i + 2]);
      return acc + (axis === "series" ? (to.get(n) ?? n) : n) + hit.m[2 * i + 3];
    }, hit.m[1]);
    next[name ?? key] = value;
  }
  return next as ChartConfig["labelOffsets"];
}

/** The decorations that name a series by its place in the list, following it to the new one. */
function movedDecorations(d: ChartConfig["decorations"], to: (i: unknown) => unknown): ChartConfig["decorations"] {
  if (!isRecord(d)) return d;
  const out: Record<string, unknown> = { ...d };
  const follow = (v: unknown, ...fields: string[]): unknown => {
    if (!isRecord(v)) return v;
    const moved = fields.filter((f) => v[f] !== undefined).map((f) => [f, to(v[f])] as const);
    return { ...v, ...Object.fromEntries(moved) };
  };
  for (const key of ["cagr", "difference"]) if (key in out) out[key] = follow(out[key], "series");
  if ("variance" in out) out.variance = follow(out.variance, "actual", "reference");
  if (Array.isArray(out.callouts)) out.callouts = out.callouts.map((c) => follow(c, "series"));
  return out as ChartConfig["decorations"];
}

/**
 * The chart with its series in an order the sheet can say. The sheet tells which series stack together by putting them next to each
 * other, the leftmost stack first, so a config that lists them another way has to be reordered to be shown, and all that names a
 * series by its place has to come along: the arrows, the callouts, the variance pair, the label nudges, and the palette's colour,
 * which is written on a series whose place changed. The same object when the order can stand.
 *
 * Rows of no stack (a combo's lines, error bars, targets) go last. A chart that reads no stacks keeps its order and loses the marks.
 */
export function withStacksInOrder(cfg: ChartConfig, paletteOf: () => string[]): ChartConfig {
  const { series } = cfg.data;
  if (!stackOrder(series.map((s) => s.stack))) return cfg;
  if (!readsStacks(cfg)) {
    const plain = series.map((s) => {
      const rest = { ...s };
      delete rest.stack;
      return rest;
    });
    return { ...cfg, data: { ...cfg.data, series: plain } };
  }
  const roles = carriedRowRoles(
    cfg.kind ?? "stacked",
    series.map((s) => String(s.name ?? "")),
  );
  const rows = series.map((_, i) => i);
  const overlay = (i: number) => cfg.kind === "combo" && isLine(series[i]);
  const stacked = rows.filter((i) => !roles[i] && !overlay(i));
  const riders = rows.filter((i) => !stacked.includes(i));
  const byStack = stackOrder(stacked.map((i) => series[i].stack))?.map((k) => stacked[k]) ?? stacked;
  const order = [...byStack, ...riders];
  const last = byStack.length ? series[byStack[byStack.length - 1]].stack : undefined;

  // Labels and palette colours count the drawn series: the columns, then a combo's lines.
  const drawn = (list: number[]) =>
    [...list.filter((i) => !overlay(i)), ...list.filter(overlay)].filter((i) => !roles[i]);
  const [was, now] = [drawn(rows), drawn(order)];
  const slot = new Map(was.map((i, at) => [i, at]));
  const moved = new Set(now.filter((i, at) => slot.get(i) !== at));
  const place = new Map(order.map((i, at) => [i, at]));
  const next = order.map((i) => {
    const s = riders.includes(i) ? { ...series[i], stack: last } : series[i];
    return moved.has(i) && !s.color ? { ...s, color: paletteColor(paletteOf(), slot.get(i)!) } : s;
  });
  return {
    ...cfg,
    data: { ...cfg.data, series: next },
    decorations: movedDecorations(cfg.decorations, (i) => (typeof i === "number" ? (place.get(i) ?? i) : i)),
    labelOffsets: movedNudges(cfg, new Map(now.map((i, at) => [slot.get(i)!, at]))),
  };
}
