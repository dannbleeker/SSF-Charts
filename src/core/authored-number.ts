import type { ChartConfig } from "./types";

/**
 * Plain decimal or exponent syntax. Unambiguous: every digit run is matched by exactly one quantifier, so a failing match is
 * linear (`\d+\.?\d*` can split one run of digits two ways at every position).
 */
const PLAIN_NUMBER = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;
/** No number anyone writes is longer (a double needs at most ~330 digits); a longer text is not tested and is no number. Documented in the manual's Limits. */
const MAX_NUMBER_CHARS = 400;

/** The number a text spells, or NaN: hex, "Infinity", thousands separators and the empty text are no number. */
function spelled(text: string): number {
  if (text.length > MAX_NUMBER_CHARS * 4) return NaN;
  const t = text.trim();
  return t.length <= MAX_NUMBER_CHARS && PLAIN_NUMBER.test(t) ? Number(t) : NaN;
}

/**
 * A number out of authored JSON, or undefined when what was written is not one: the ONE reader of every cell, size, limit and
 * index, so that a number written as text is read alike in each. Only NaN is refused, as it passes through every
 * `Math.max`/`Math.min` clamp; an Infinity is a number the clamps bound (an explicit "no limit" works as written).
 */
export function authoredNumber(v: unknown): number | undefined {
  const n = typeof v === "number" ? v : typeof v === "string" ? spelled(v) : NaN;
  return Number.isNaN(n) ? undefined : n;
}

/** `authoredNumber` where an Infinity is no answer either: a cell, a bound, an index. */
export function finiteNumber(v: unknown): number | undefined {
  const n = authoredNumber(v);
  return Number.isFinite(n) ? n : undefined;
}

/**
 * The category a decoration's index names: ROUNDED to a whole one and clamped into range, or null when it is no number at all.
 * A fractional index (the pane's spinner is a plain number input) reads `undefined` from every anchor array, and on a kind
 * with no `valueToY` that left `y1: undefined`, which `finiteNodes` cannot see. An out-of-range number still clamps (`to: 99`
 * means "the last"), and a numeric string reads as the number it spells.
 */
export function categoryAt(index: unknown, n: number): number | null {
  const v = finiteNumber(index);
  return v === undefined ? null : Math.max(0, Math.min(n - 1, Math.round(v)));
}

/** The kinds whose bars a Pareto sorts. On another one `pareto` is not read. */
export const isPareto = (cfg: Pick<ChartConfig, "kind" | "pareto">): boolean =>
  !!cfg.pareto && (cfg.kind === "clustered" || cfg.kind === "combo");
