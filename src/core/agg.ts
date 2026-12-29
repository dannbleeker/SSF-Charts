/**
 * Fold- and loop-based replacements for the spread-into-a-call forms.
 *
 * `Math.max(seed, ...arr)` and `dst.push(...arr)` pass every element as a
 * separate call ARGUMENT, which throws `RangeError: Maximum call stack size
 * exceeded` once the array exceeds V8's argument limit (~1.2x10^5 on Node,
 * lower in a browser). That is reachable with a valid, within-cap data grid:
 * `normalizeData` allows up to MAX_CATEGORIES x MAX_SERIES ~ 10^6 cells, the
 * extent/format passes flatten the whole grid before taking a min/max, and a
 * layout that returns one node per cell (connectors, ribbons, error bars, a
 * small-multiples panel) hands the whole list to one `push`. A large-but-legal
 * chart crashed instead of rendering.
 *
 * A reduce with the SAME two-argument `Math.max`/`Math.min` is byte-identical to
 * the spread (both are order-independent and share `NaN`/`+-0` semantics, and an
 * empty array gives the same +-Infinity) and can't overflow the argument list;
 * `pushAll` appends the same elements in the same order one at a time. Use these
 * for any array that scales with the data, in `src/` that is every array: the
 * source guard `test/no-spread-into-a-call.test.ts` forbids the spread forms
 * outright, because "provably small" is a claim a later edit silently breaks.
 */
export const maxOf = (arr: readonly number[], seed = -Infinity): number => arr.reduce((m, v) => Math.max(m, v), seed);

/**
 * `v`, or zero where it is only what adding up numbers of the size of `scale` leaves behind: 1.1 + 2.2 - 3.3 is 4.4e-16. Taken for a
 * number of its own, it is printed with twelve decimals and a percentage of it runs to quadrillions. Every sum that can come back to
 * zero goes through here.
 */
export const settle = (v: number, scale: number): number => (Math.abs(v) <= Math.abs(scale) * 1e-14 ? 0 : v);

/** The sum of `values`, zero where they cancel out (see `settle`): the size to judge it by is that of all that went in. */
export const settledSum = (values: readonly number[]): number =>
  settle(
    values.reduce((a, v) => a + v, 0),
    Math.min(
      Number.MAX_VALUE,
      values.reduce((a, v) => a + Math.abs(v), 0),
    ),
  );

export const minOf = (arr: readonly number[], seed = Infinity): number => arr.reduce((m, v) => Math.min(m, v), seed);

/**
 * `dst.push(...src)` without the argument list. Elements are appended in order;
 * `src.length` is read once, so pushing an array onto itself appends a copy of
 * it rather than looping forever. A hole in `src` is appended as `undefined`,
 * as the spread would have.
 */
export function pushAll<T>(dst: T[], src: readonly T[]): void {
  const n = src.length;
  for (let i = 0; i < n; i++) dst.push(src[i]);
}

/**
 * `map.set(key, [...(map.get(key) ?? []), value])` without the copy. That form re-copies the whole list on every append, so a
 * key that gathers n values costs n squared; this appends in place and costs n. Returns the list the value went into.
 */
export function appendTo<K, V>(map: Map<K, V[]> | WeakMap<K & object, V[]>, key: K, value: V): V[] {
  const m = map as Map<K, V[]>;
  let list = m.get(key);
  if (!list) {
    list = [];
    m.set(key, list);
  }
  list.push(value);
  return list;
}
