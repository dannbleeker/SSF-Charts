import { state, type AppState } from "./pane-state";

/**
 * Config fields that are an INDEX into the datasheet's categories or series, kept
 * pointing at the same column or row when the grid inserts or deletes one.
 *
 * `seriesColors` / `seriesMeta` have always followed a row or column edit (see
 * `sheet-history.ts`). The fields below are positional in exactly the same way
 * and did not: a CAGR arrow set from category 2 to 5 stayed on index 2 and 5
 * after a column was added in front, so it now measured a different pair of
 * years under the same label, and a waterfall spacer, an "of which" group, an
 * exploded pie slice and a callout slid one place off the thing they marked.
 * Nothing flagged it; the chart just drew something else.
 *
 * An index that pointed AT a removed column or row cannot follow it, so what it
 * carried goes: an arrow loses an end and is dropped, a callout is dropped, a
 * spacer is dropped, a band and a detail group keep what is left of them.
 */

type Edit = { insert: boolean; at: number };

/** Where index `i` lands after the edit, or null when it pointed at the removed one. Non-integers are not ours to move. */
function move(i: number, e: Edit): number | null {
  if (!Number.isInteger(i)) return i;
  if (e.insert) return i >= e.at ? i + 1 : i;
  return i === e.at ? null : i > e.at ? i - 1 : i;
}

/** A list of indices: moved, with those that pointed at a removed one dropped. */
function moveList(list: unknown, e: Edit): number[] | undefined {
  if (!Array.isArray(list)) return undefined;
  const out: number[] = [];
  for (const v of list) {
    const m = typeof v === "number" ? move(v, e) : v;
    if (m !== null) out.push(m as number);
  }
  return out;
}

const isObj = (v: unknown): v is Record<string, any> => !!v && typeof v === "object" && !Array.isArray(v);

/** A range [from, to] over the axis: an end on a removed index slides inward, and the range is gone when nothing is left of it. */
function moveRange(from: number, to: number, e: Edit): [number, number] | null {
  const f = move(from, e) ?? from;
  const t = move(to, e) ?? to - 1;
  return f > t ? null : [f, t];
}

function shiftArrow(d: AppState["decorations"], key: "cagr" | "difference", field: "category" | "series", e: Edit) {
  const v = d[key];
  if (!isObj(v)) return;
  if (field === "series") {
    if (v.series === undefined) return;
    const s = move(v.series, e);
    // The arrow measured THAT series; without it the number would be a different one.
    if (s === null) delete d[key];
    else d[key] = { ...v, series: s } as never;
    return;
  }
  const from = move(v.from, e);
  const to = move(v.to, e);
  if (from === null || to === null) delete d[key];
  else d[key] = { ...v, from, to } as never;
}

function shiftCategoryFields(s: AppState, e: Edit) {
  const d = s.decorations;
  shiftArrow(d, "cagr", "category", e);
  shiftArrow(d, "difference", "category", e);
  if (Array.isArray(d.callouts)) {
    d.callouts = d.callouts.flatMap((c) => {
      if (!isObj(c)) return [c];
      const category = move(c.category, e);
      return category === null ? [] : [{ ...c, category }];
    });
  }
  // Scatter and bubble bands are in value units, not category indices.
  if (Array.isArray(d.bands) && s.kind !== "scatter" && s.kind !== "bubble") {
    d.bands = d.bands.flatMap((b) => {
      if (!isObj(b) || b.axis !== "x") return [b];
      const r = moveRange(b.from, b.to, e);
      return r ? [{ ...b, from: r[0], to: r[1] }] : [];
    });
  }
  if (typeof d.forecastFrom === "number" && Number.isInteger(d.forecastFrom)) {
    // The first forecast category being deleted hands the boundary to the next one.
    d.forecastFrom = move(d.forecastFrom, e) ?? d.forecastFrom;
  }
  const w = s.extras.waterfall;
  if (isObj(w)) {
    const next = { ...w };
    if (Array.isArray(w.spacerIndices)) next.spacerIndices = moveList(w.spacerIndices, e);
    if (Array.isArray(w.detailGroups)) {
      next.detailGroups = w.detailGroups.flatMap((g) => {
        if (!isObj(g)) return [g];
        const of = move(g.of, e);
        const indices = moveList(g.indices, e);
        return of === null || !indices?.length ? [] : [{ ...g, of, indices }];
      });
    }
    s.extras.waterfall = next;
  }
  const p = s.extras.pie;
  if (isObj(p) && Array.isArray(p.breakout)) s.extras.pie = { ...p, breakout: moveList(p.breakout, e) };
  // The pane holds the exploded slices as the user types them: 1-based, comma-separated.
  if (s.pieExplode) {
    s.pieExplode = s.pieExplode
      .split(",")
      .flatMap((tok) => {
        const n = Number(tok.trim());
        if (!tok.trim() || !Number.isInteger(n)) return [tok];
        const m = move(n - 1, e);
        return m === null ? [] : [String(m + 1)];
      })
      .join(",");
  }
}

function shiftSeriesFields(s: AppState, e: Edit) {
  const d = s.decorations;
  shiftArrow(d, "cagr", "series", e);
  shiftArrow(d, "difference", "series", e);
  if (Array.isArray(d.callouts)) {
    d.callouts = d.callouts.map((c) => {
      if (!isObj(c) || c.series === undefined) return c;
      // Anchored to a series that is gone: the comment stays, on the column top.
      return { ...c, series: move(c.series, e) ?? undefined };
    });
  }
  const v = d.variance;
  if (isObj(v)) {
    const actual = move(v.actual, e);
    const reference = move(v.reference, e);
    if (actual === null || reference === null) delete d.variance;
    else d.variance = { ...v, actual, reference } as never;
  }
  const f = d.fillBetween;
  if (Array.isArray(f) && f.length === 2) {
    const a = typeof f[0] === "number" ? move(f[0], e) : f[0];
    const b = typeof f[1] === "number" ? move(f[1], e) : f[1];
    if (a === null || b === null) delete d.fillBetween;
    else d.fillBetween = [a, b] as never;
  }
}

/** A row or column edit the grid reported: carry every index-valued field along with it. */
export function shiftIndexFields(change: { kind: string; index?: number }): void {
  if (change.index === undefined) return;
  const e: Edit = { insert: change.kind.endsWith("insert"), at: change.index };
  if (change.kind.startsWith("category")) shiftCategoryFields(state, e);
  else if (change.kind.startsWith("series")) shiftSeriesFields(state, e);
}

/** The index-bearing fields as a JSON-safe value, for the undo snapshot. */
export function indexFieldsOf(s: AppState): unknown {
  const d = s.decorations;
  const dec: Record<string, unknown> = {};
  for (const k of ["cagr", "difference", "callouts", "bands", "forecastFrom", "variance", "fillBetween"] as const) {
    if (d[k] !== undefined) dec[k] = d[k];
  }
  const w = s.extras.waterfall;
  return {
    dec,
    spacer: isObj(w) ? w.spacerIndices : undefined,
    groups: isObj(w) ? w.detailGroups : undefined,
    breakout: isObj(s.extras.pie) ? s.extras.pie.breakout : undefined,
    explode: s.pieExplode,
  };
}

/** Put a snapshot's index fields back — only what `indexFieldsOf` wrote, and only when the snapshot has them. */
export function restoreIndexFields(snap: unknown): void {
  if (!isObj(snap)) return;
  const d = state.decorations as Record<string, unknown>;
  for (const k of ["cagr", "difference", "callouts", "bands", "forecastFrom", "variance", "fillBetween"]) {
    if (isObj(snap.dec) && snap.dec[k] !== undefined) d[k] = snap.dec[k];
    else delete d[k];
  }
  if (isObj(state.extras.waterfall)) {
    const w = { ...state.extras.waterfall, spacerIndices: snap.spacer, detailGroups: snap.groups };
    if (w.spacerIndices === undefined) delete w.spacerIndices;
    if (w.detailGroups === undefined) delete w.detailGroups;
    state.extras.waterfall = w;
  } else if (snap.spacer !== undefined || snap.groups !== undefined) {
    state.extras.waterfall = { spacerIndices: snap.spacer, detailGroups: snap.groups } as never;
  }
  if (isObj(state.extras.pie)) {
    const p = { ...state.extras.pie, breakout: snap.breakout };
    if (p.breakout === undefined) delete p.breakout;
    state.extras.pie = p;
  } else if (snap.breakout !== undefined) state.extras.pie = { breakout: snap.breakout } as never;
  if (typeof snap.explode === "string") state.pieExplode = snap.explode;
}
