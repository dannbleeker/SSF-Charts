/**
 * A number out of authored JSON, or undefined when what was written is not one. Only NaN is refused, as it passes
 * through every `Math.max`/`Math.min` clamp; a numeric string is read as the number it spells, and an Infinity is a
 * number the clamps bound. Not `typeof v === "number" && isFinite(v)`, which would replace the numeric string and the
 * explicit "no limit" that work as written.
 */
export function authoredNumber(v: unknown): number | undefined {
  const n = typeof v === "number" ? v : typeof v === "string" && v.trim() !== "" ? Number(v) : NaN;
  return Number.isNaN(n) ? undefined : n;
}

/**
 * The category a decoration's index names: ROUNDED to a whole one and clamped into range, or null when it is no number at all.
 * A fractional index (the pane's spinner is a plain number input) reads `undefined` from every anchor array, and on a kind
 * with no `valueToY` that left `y1: undefined`, which `finiteNodes` cannot see. An out-of-range number still clamps (`to: 99`
 * means "the last"), and a numeric string reads as the number it spells.
 */
export function categoryAt(index: unknown, n: number): number | null {
  const v = authoredNumber(index) ?? NaN;
  return !Number.isFinite(v) ? null : Math.max(0, Math.min(n - 1, Math.round(v)));
}
