import { maxOf, minOf, settle } from "../agg";
import type { ChartKind, Series } from "../types";

/**
 * Per-category column sums shared by the stacked-bar family (column, mekko,
 * radar, butterfly). Missing cells count as 0. Factored out of the four layouts
 * that each inlined the identical reduce — one definition to keep them in step.
 */

/** Sum of the positive parts of category column `c` (the stack's upward reach). */
export const columnPositiveTotal = (series: Series[], c: number): number =>
  series.reduce((a, s) => a + Math.max(0, s.values[c] ?? 0), 0);

/** Sum of the negative parts of category column `c` (the stack's downward reach). */
export const columnNegativeTotal = (series: Series[], c: number): number =>
  series.reduce((a, s) => a + Math.min(0, s.values[c] ?? 0), 0);

/**
 * The stack a series is drawn in: only a stacked chart (a combo's stacked columns are laid out as one) sets stacks side by side.
 * Clustered and 100% columns read none, whatever marks their series carry.
 */
export const drawnStack = (kind: ChartKind, s: Series): number => (kind === "stacked" ? (s.stack ?? 0) : 0);

/** How far the columns reach down and up, zero included: every stack of a clustered-stacked chart on its own, not their sum. */
export function stackExtent(series: Series[], nCats: number): { min: number; max: number } {
  const stacks = new Map<number, Series[]>();
  for (const s of series) stacks.set(s.stack ?? 0, [...(stacks.get(s.stack ?? 0) ?? []), s]);
  const sums = (total: typeof columnPositiveTotal) =>
    [...stacks.values()].flatMap((list) => Array.from({ length: nCats }, (_, c) => total(list, c)));
  return { min: minOf(sums(columnNegativeTotal), 0), max: maxOf(sums(columnPositiveTotal), 0) };
}

/** Signed sum of category column `c` — positives and negatives net out. */
export const columnSignedTotal = (series: Series[], c: number): number => {
  const cells = series.map((s) => s.values[c] ?? 0);
  return settle(
    cells.reduce((a, v) => a + v, 0),
    cells.reduce((a, v) => a + Math.abs(v), 0),
  );
};

/**
 * Whether category `c` has ANY measured cell — the question the sums above
 * cannot answer.
 *
 * "Missing cells count as 0" is right for every sum here: a stack's reach is
 * the sum of what it has, and an absent segment is the right drawing. It stops
 * being right the moment a sum becomes a LABEL. A category whose every series
 * is blank sums to 0 and printed `total-3 = "0"`, which tells the reader the
 * business measured nothing when the truth is that nobody filled the cells in
 * — and a reader cannot tell those apart from the slide. Stacked and combo both
 * did it, on the most ordinary input there is: one empty column.
 *
 * So the arithmetic above is unchanged and the label asks this first. Only the
 * assertion is withheld, never the drawing. `test/blank-is-not-zero.test.ts`
 * sweeps every kind the engine ships for exactly this.
 */
export const columnHasData = (series: Series[], c: number): boolean =>
  series.some((s) => {
    const v = s.values[c];
    return typeof v === "number" && Number.isFinite(v);
  });

/** The same for a total of the whole chart, asked of the series it sums: a grand total, the number in a doughnut or under a gauge. */
export const anyColumnHasData = (series: Series[], nCats: number): boolean =>
  Array.from({ length: nCats }, (_, c) => c).some((c) => columnHasData(series, c));
