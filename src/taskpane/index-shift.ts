import { finiteNumber } from "../core/authored-number";
import { isRecord } from "../core/config-parts";
import { asksForPanels, carriedRowRoles } from "../core/chart";
import type { ChartKind } from "../core/types";
import { pointColumns, seriesNamesOf } from "./sheet-model";
import { EXPLODE_SEPARATORS, state, type AppState } from "./pane-state";

/**
 * Config fields that are an index into the datasheet's categories or series, kept pointing at the same column or row
 * when the grid inserts or deletes one (as `seriesColors` / `seriesMeta` are, see `sheet-history.ts`): a CAGR arrow,
 * a waterfall spacer, an "of which" group, an exploded pie slice and a callout would otherwise slide one place off
 * the thing they marked.
 *
 * An index that pointed at a removed column or row cannot follow it, so what it carried goes: an arrow loses an end and
 * is dropped, a callout and a spacer are dropped, a band and a detail group keep what is left of them.
 */

/**
 * `point`: for an insert, whether the column it brings back carries a scatter point (the inverse of a removal does).
 * `points`: `pointColumns` of the sheet before the edit, when the edit says so (the grid reports a column edit after its splice).
 */
type Edit = { insert: boolean; at: number; point?: boolean; points?: boolean[]; names?: string[] };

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

const isObj = (v: unknown): v is Record<string, any> => isRecord(v);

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
    // The arrow measured that series; without it the number would be a different one.
    if (s === null) delete d[key];
    else d[key] = { ...v, series: s } as never;
    return;
  }
  const from = move(v.from, e);
  const to = move(v.to, e);
  if (from === null || to === null) delete d[key];
  else d[key] = { ...v, from, to } as never;
}

type Axis = "series" | "category";

/**
 * One shape of the node names a label nudge can be keyed on (`labelOffsets`). `re` captures alternating literals and
 * numbers (literal, number, literal, ..., literal), and `axes` says what each number counts along (null: a counter of
 * something else, which a grid edit does not move). `kinds` limits the rule to the kinds whose layouts emit the name
 * with this meaning: the same name is a series in one kind and a group or a category in another.
 */
interface NodeName {
  re: RegExp;
  axes: (Axis | null)[];
  kinds?: ChartKind[];
}

/**
 * The names are the engine's (the `name:` of each text node in `core/layout`). A key of any other shape is left as it
 * is. The first rule that matches the key and admits the chart's kind decides.
 */
const NODE_NAMES: NodeName[] = [
  // Scatter and bubble legend a group (a value of the "Group" row), a boxplot a "| group" suffix of the series
  // names: neither is a row of the grid.
  { re: /^(legend(?:-chip)?-)(\d+)()$/, axes: [null], kinds: ["scatter", "bubble", "boxplot"] },
  // A waffle legends its categories.
  { re: /^(legend-(?:chip|label)-)(\d+)()$/, axes: ["category"], kinds: ["waffle"] },
  { re: /^((?:label|seg|marker|stem)-)(\d+)(-)(\d+)()$/, axes: ["series", "category"] },
  // A stacked waterfall's segment label: category, then the series the segment is of.
  { re: /^(label-)(\d+)(-s)(\d+)()$/, axes: ["category", "series"], kinds: ["waterfall"] },
  // `li` counts the lines of a combo, not the series.
  { re: /^(combo-label-)(\d+)(-)(\d+)()$/, axes: [null, "category"] },
  {
    re: /^((?:label|category|median-label|variance-label|stage-value|target-gap-label)-)(\d+)()$/,
    axes: ["category"],
  },
  // `sN` is the position of the stack, not a series.
  { re: /^(total-)(\d+)(-s\d+|)$/, axes: ["category"] },
  { re: /^(stage-label-)(\d+)(-)(\d+)()$/, axes: ["category", null] },
  // Counted along the datasheet's rows and columns, in the kinds that emit them. A heatmap's rows are the series.
  { re: /^(bar-label-)(\d+)()$/, axes: ["category"], kinds: ["gantt"] },
  { re: /^((?:col|col-total)-)(\d+)()$/, axes: ["category"], kinds: ["heatmap"] },
  { re: /^((?:row|row-total)-)(\d+)()$/, axes: ["series"], kinds: ["heatmap"] },
  { re: /^(cell-label-)(\d+)(-)(\d+)()$/, axes: ["series", "category"], kinds: ["heatmap"] },
  // A cascade's group label is numbered by the stage the group starts at.
  { re: /^((?:drop-label|drop-value|group-label)-)(\d+)()$/, axes: ["category"], kinds: ["cascade"] },
  { re: /^(tile-)(\d+)(-(?:label|value))$/, axes: ["category"], kinds: ["treemap"] },
  { re: /^(conversion-)(\d+)()$/, axes: ["category"], kinds: ["funnel"] },
  { re: /^(breakout-label-)(\d+)()$/, axes: ["category"] },
  { re: /^(period-)(\d+)()$/, axes: ["category"], kinds: ["line"] },
  { re: /^(slope-(?:left|right)-)(\d+)()$/, axes: ["series"], kinds: ["line"] },
  { re: /^(bump-label-[lr]-)(\d+)()$/, axes: ["series"], kinds: ["line"] },
  // Counted by something that is neither a row nor a column (a group, a name's rank in the gutter, a combo's line, a
  // flank header, a tick, a size-legend step, a place in a list: see `renumberListed`): an edit to the grid renumbers none of them.
  { re: /^(group-label-)(\d+)()$/, axes: [null], kinds: ["treemap", "sunburst"] },
  {
    re: /^((?:value-line-label|callout-text|band-label|series-label|combo-series-label|header|tick|size-legend-label)-)(\d+)((?:-[lr])?)$/,
    axes: [null],
  },
  { re: /^((?:legend|legend-chip)-)(\d+)()$/, axes: ["series"] },
];

/** The axis each number of a nudge key counts along for a chart of `kind`, or null when the key is not one of the engine's shapes. */
function nameAxes(kind: ChartKind, key: string): { m: RegExpExecArray; axes: (Axis | null)[] } | null {
  for (const { re, axes, kinds } of NODE_NAMES) {
    if (kinds && !kinds.includes(kind)) continue;
    const m = re.exec(key);
    if (m) return { m, axes };
  }
  return null;
}

/** Which axis each number of a nudge key follows for a chart of `kind`; null when the key is not a shape the engine emits. */
export const nudgeAxes = (kind: ChartKind, key: string): (Axis | null)[] | null => nameAxes(kind, key)?.axes ?? null;

/**
 * Where a scatter's point label lands after a column edit, or null when it cannot be told. The label number counts
 * the points that have an X and a Y (`readScatterPoints` in `core/layout/scatter`); `points` says which columns are
 * points as they were before the edit, and `cols` lists them. An inserted column is blank, so no point; a removed one takes its point with
 * it and renumbers the points behind it.
 */
function movePoint(points: boolean[], cols: number[], n: number, e: Edit): number | null {
  const col = cols[n];
  if (col === undefined) return null;
  // The inverse of a removal brings back a column that had a point, and the points behind it move up by one.
  if (e.insert) return n + (e.point && e.at <= col ? 1 : 0);
  if (col === e.at) return null;
  return n - (e.at < col && points[e.at] ? 1 : 0);
}

/**
 * The nudge of a scatter point that is none for now (its X or Y was cleared), by its column, until it is a point
 * again: a cell reports every keystroke, so retyping X passes through "no point". Moved with the columns, gone with a
 * new chart (`forgetParkedNudges`).
 */
const parked = new Map<number, unknown>();

/** A new chart: no cell of the last one is waiting for its point. */
export function forgetParkedNudges(): void {
  parked.clear();
}

/** The parked nudges, for a chart the history holds. */
export const heldNudges = (): [number, unknown][] => [...parked];

/** Put back what `heldNudges` took, over a chart that has just come into the pane. */
export function restoreHeldNudges(list: [number, unknown][] | undefined): void {
  parked.clear();
  for (const [col, value] of list ?? []) parked.set(col, value);
}

const POINT_KEY = /^label-(\d+)$/;

/** Whether a scatter or bubble chart holds a nudge that a change of its points has to carry. */
export const followsPoints = (s: AppState): boolean =>
  (s.kind === "scatter" || s.kind === "bubble") &&
  (parked.size > 0 ||
    (isObj(s.extras.labelOffsets) && Object.keys(s.extras.labelOffsets).some((k) => POINT_KEY.test(k))));

/** The categories that are points, in order: what a scatter's `label-N` counts. */
const pointCategories = (points: boolean[]): number[] => points.flatMap((p, c) => (p ? [c] : []));

/**
 * A typed cell or a paste changed which columns are points: every `label-N` moves to its point's new place among them.
 * A point that is none now parks its nudge by column, one that is back takes it again. Same for undo and redo.
 */
function followPoints(s: AppState, from: boolean[], to: boolean[]): void {
  if (!followsPoints(s)) return;
  const was = pointCategories(from);
  const place = new Map(pointCategories(to).map((c, n) => [c, n]));
  const offsets = isObj(s.extras.labelOffsets) ? s.extras.labelOffsets : {};
  const next: Record<string, unknown> = Object.create(null);
  const moved: [number, unknown][] = [];
  for (const [key, value] of Object.entries(offsets)) {
    const m = POINT_KEY.exec(key);
    const col = m ? was[Number(m[1])] : undefined;
    if (col === undefined) next[key] = value;
    else if (place.has(col)) moved.push([place.get(col)!, value]);
    else parked.set(col, value);
  }
  for (const [n, value] of moved) next[`label-${n}`] = value;
  for (const [col, value] of [...parked]) {
    if (!place.has(col)) continue;
    next[`label-${place.get(col)}`] = value;
    parked.delete(col);
  }
  s.extras.labelOffsets = next as never;
}

/** The nudges, with every key that counts along `axis` moved by the edit, and those on the removed one dropped. */
function shiftOffsets(s: AppState, e: Edit, axis: Axis): void {
  const offsets = s.extras.labelOffsets;
  if (!isObj(offsets)) return;
  // Every panel of small multiples draws one series, numbered 0: a row that comes or goes renumbers no label.
  if (axis === "series" && asksForPanels(s.kind, s.extras.multiples)) return;
  const next: Record<string, unknown> = Object.create(null);
  // The live sheet is the one before the edit only when undo or redo moves the fields; the grid says it itself otherwise.
  let points: boolean[] | undefined = e.points;
  let cols: number[] | undefined;
  const pointsOf = () => (points ??= pointColumns(s.sheet.cells) ?? []);
  for (const [key, value] of Object.entries(offsets)) {
    let name: string | null = key;
    const point =
      axis === "category" && (s.kind === "scatter" || s.kind === "bubble") ? /^label-(\d+)$/.exec(key) : null;
    if (point) {
      // A scatter's label is numbered among the points that have both coordinates.
      const moved = movePoint(pointsOf(), (cols ??= pointCategories(pointsOf())), Number(point[1]), e);
      if (moved !== null) next[`label-${moved}`] = value;
      continue;
    }
    const hit = nameAxes(s.kind, key);
    if (hit) {
      const { m, axes } = hit;
      const nums = axes.map((a, i) => (a === axis ? move(Number(m[2 * i + 2]), e) : Number(m[2 * i + 2])));
      name = nums.includes(null) ? null : nums.reduce<string>((acc, n, i) => acc + n + m[2 * i + 3], m[1]);
    }
    if (name !== null) next[name] = value;
  }
  s.extras.labelOffsets = next as never;
}

/** The nudges of a list's texts (`callout-text-N`, `band-label-N`, `value-line-label-N`), by their place in the list. */
export function listedNudges(s: AppState, prefix: string): Map<number, unknown> {
  const offsets = isObj(s.extras.labelOffsets) ? s.extras.labelOffsets : {};
  const listed = Object.entries(offsets).filter(([key]) => key.startsWith(prefix));
  return new Map(listed.map(([key, value]) => [Number(key.slice(prefix.length)), value]));
}

/** Put the nudges `was` of a list's texts where its entries stand now: `to` answers the new place of an old one, or -1 for one that is gone. */
export function placeListedNudges(
  s: AppState,
  prefix: string,
  was: Map<number, unknown>,
  to: (place: number) => number,
): void {
  const offsets = s.extras.labelOffsets;
  if (!isObj(offsets)) return;
  const next: Record<string, unknown> = Object.create(null);
  for (const [key, value] of Object.entries(offsets)) {
    if (!key.startsWith(prefix)) next[key] = value;
  }
  for (const [place, value] of was) if (to(place) >= 0) next[prefix + to(place)] = value;
  s.extras.labelOffsets = next as never;
}

/** The same after the list lost some entries: `kept` holds the old places of those left. */
const renumberListed = (s: AppState, prefix: string, kept: number[]): void =>
  placeListedNudges(s, prefix, listedNudges(s, prefix), (place) => kept.indexOf(place));

/**
 * Whether the panels of small multiples number their callouts each on its own: with two series or more, a callout that names one of them
 * is on that series' panel only (`panelDecorations`). One nudge is then for the callouts at that place in every panel.
 */
function panelsNumberTheirCallouts(s: AppState): boolean {
  if (!asksForPanels(s.kind, s.extras.multiples)) return false;
  const roles = carriedRowRoles(s.kind, seriesNamesOf(s.sheet));
  const named = (s.decorations.callouts ?? []).some((c) => isObj(c) && roles[c.series ?? -1] === null);
  return named && roles.filter((role) => role === null).length > 1;
}

/** The column a waterfall carries the mark of: an opening total with a value in it (`stateFromConfig`). */
export const openingMark = (s: AppState): number | undefined =>
  s.kind === "waterfall" && isObj(s.extras.waterfall) && Array.isArray(s.extras.waterfall.totalIndices)
    ? s.extras.waterfall.totalIndices[0]
    : undefined;

/** That mark, taken away: a new sheet has no opening total yet. */
function dropOpeningMark(s: AppState) {
  if (openingMark(s) === undefined) return;
  const rest = { ...s.extras.waterfall };
  delete rest.totalIndices;
  s.extras.waterfall = rest as never;
}

function shiftCategoryFields(s: AppState, e: Edit) {
  const d = s.decorations;
  shiftOffsets(s, e, "category");
  // Built whole before the map is refilled, so an entry cannot land on a neighbour not yet moved.
  const moved: [number, unknown][] = [];
  for (const [col, value] of parked) {
    const to = move(col, e);
    if (to !== null) moved.push([to, value]);
  }
  parked.clear();
  for (const [to, value] of moved) parked.set(to, value);
  shiftArrow(d, "cagr", "category", e);
  shiftArrow(d, "difference", "category", e);
  if (Array.isArray(d.callouts)) {
    const kept: number[] = [];
    d.callouts = d.callouts.flatMap((c, i) => {
      const category = isObj(c) ? move(c.category, e) : undefined;
      if (category === null) return [];
      kept.push(i);
      return [isObj(c) ? { ...c, category: category as number } : c];
    });
    if (!panelsNumberTheirCallouts(s)) renumberListed(s, "callout-text-", kept);
  }
  // Scatter and bubble bands are in value units, not category indices.
  if (Array.isArray(d.bands) && s.kind !== "scatter" && s.kind !== "bubble") {
    const kept: number[] = [];
    d.bands = d.bands.flatMap((b, i) => {
      const along = isObj(b) && b.axis === "x";
      const r = along ? moveRange(b.from, b.to, e) : null;
      if (along && !r) return [];
      kept.push(i);
      return [r ? { ...b, from: r[0], to: r[1] } : b];
    });
    renumberListed(s, "band-label-", kept);
  }
  if (typeof d.forecastFrom === "number" && Number.isInteger(d.forecastFrom)) {
    // The first forecast category being deleted hands the boundary to the next one.
    d.forecastFrom = move(d.forecastFrom, e) ?? d.forecastFrom;
  }
  const w = s.extras.waterfall;
  if (isObj(w)) {
    const next = { ...w };
    if (Array.isArray(w.spacerIndices)) next.spacerIndices = moveList(w.spacerIndices, e);
    // A waterfall holds only the opening column's mark here (other totals are "e" cells that move with the sheet), and
    // `currentConfig` leaves it idle while another column is drawn before it. A combo's list is all positions.
    if (Array.isArray(w.totalIndices)) {
      next.totalIndices = moveList(w.totalIndices, e);
      if (s.kind === "waterfall" && !next.totalIndices?.length) delete next.totalIndices;
    }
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
  // The pane holds the exploded slices as typed: 1-based, comma-separated.
  if (s.pieExplode) {
    s.pieExplode = s.pieExplode
      .split(EXPLODE_SEPARATORS)
      .flatMap((tok) => {
        const n = finiteNumber(tok);
        // An empty part (a leading space, a doubled comma) is not a slice.
        if (!tok.trim()) return [];
        if (n === undefined || !Number.isInteger(n)) return [tok];
        const m = move(n - 1, e);
        return m === null ? [] : [String(m + 1)];
      })
      .join(",");
  }
}

/** `fillBetween` counts what the engine draws, which the engine does not remap. */
function shiftFill(d: AppState["decorations"], eng: Edit) {
  const f = d.fillBetween;
  if (!Array.isArray(f) || f.length !== 2) return;
  const a = typeof f[0] === "number" ? move(f[0], eng) : f[0];
  const b = typeof f[1] === "number" ? move(f[1], eng) : f[1];
  if (a === null || b === null) delete d.fillBetween;
  else d.fillBetween = [a, b] as never;
}

/** The series rows the engine draws, by the sheet's own index; a row it takes out is false. */
const drawnRows = (kind: ChartKind, names: string[]) => carriedRowRoles(kind, names).map((r) => !r);

/**
 * Whether a rename changed which rows the engine draws. One name can change another row's role (Target and A, A
 * renamed Error), so every row is compared, not only the edited one.
 */
export function rolesDiffer(kind: ChartKind, was: string[], names: string[]): boolean {
  if (was.length !== names.length) return false;
  const before = drawnRows(kind, was);
  return drawnRows(kind, names).some((d, i) => d !== before[i]);
}

/**
 * Move what counts series as the engine does: node names and `fillBetween` count the drawn rows, where the sheet's
 * index (and the decorations the engine remaps itself: callouts, cagr, variance) counts every row. Each row that came
 * or went from the drawn ones, by `was` and `now` over the same rows, is an insert or a remove.
 */
function shiftDrawn(s: AppState, was: boolean[], now: boolean[]) {
  if (was.length !== now.length) return;
  let at = 0;
  now.forEach((insert, i) => {
    if (was[i] !== insert) {
      shiftOffsets(s, { insert, at }, "series");
      shiftFill(s.decorations, { insert, at });
    }
    if (insert) at++;
  });
}

/** A row that came or went, as the engine counts. It can change another row's role too ("+ Row" beside a lone Target), so the rows are compared with it and without it. */
function shiftDrawnForRow(s: AppState, e: Edit) {
  if (!e.names || e.at >= e.names.length) {
    shiftOffsets(s, e, "series");
    shiftFill(s.decorations, e);
    return;
  }
  const withRow = drawnRows(s.kind, e.names);
  const without = drawnRows(
    s.kind,
    e.names.filter((_, i) => i !== e.at),
  );
  without.splice(e.at, 0, false);
  if (e.insert) shiftDrawn(s, without, withRow);
  else shiftDrawn(s, withRow, without);
}

function shiftSeriesFields(s: AppState, e: Edit) {
  const d = s.decorations;
  shiftDrawnForRow(s, e);
  // `butterfly.split` is a count of series (the left flank's), not an index.
  const b = s.extras.butterfly;
  if (isObj(b) && typeof b.split === "number" && Number.isInteger(b.split) && e.at < b.split) {
    s.extras.butterfly = { ...b, split: Math.max(0, b.split + (e.insert ? 1 : -1)) };
  }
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
}

/** A row or column edit the grid reported: carry every index-valued field along with it. */
export function shiftIndexFields(change: StructureChange): void {
  if (change.kind === "series-roles") {
    if (change.names && change.was)
      shiftDrawn(state, drawnRows(state.kind, change.was), drawnRows(state.kind, change.names));
    return;
  }
  if (change.kind === "points") {
    if (change.from && change.to) followPoints(state, change.from, change.to);
    return;
  }
  // A transpose, or a paste over the first category, is a new sheet: no column is still the opening total.
  if (change.kind === "reset" || change.kind === "replace") dropOpeningMark(state);
  if (change.kind === "reset") parked.clear();
  if (change.index === undefined) return;
  const e: Edit = {
    insert: change.kind.endsWith("insert"),
    at: change.index,
    point: change.hadPoint,
    points: change.points,
    names: change.names,
  };
  // Said to the change itself, which the history keeps: the inverse of a removal has to know whether the column had a point.
  if (change.kind === "category-remove" && (state.kind === "scatter" || state.kind === "bubble"))
    change.hadPoint = (change.points ?? pointColumns(state.sheet.cells))?.[change.index] === true;
  if (change.kind.startsWith("category")) shiftCategoryFields(state, e);
  else if (change.kind.startsWith("series")) shiftSeriesFields(state, e);
}

/** One structure change the grid reported, as `shiftIndexFields` takes it. */
export type StructureChange = {
  kind: string;
  index?: number;
  hadPoint?: boolean;
  /** `pointColumns` before a column edit the grid reported (see `Edit`). */
  points?: boolean[];
  names?: string[];
  was?: string[];
  /** A `points` change: `pointColumns` before and after a typed cell or a paste. */
  from?: boolean[];
  to?: boolean[];
};

const DECORATION_KEYS = ["cagr", "difference", "callouts", "bands", "forecastFrom", "variance", "fillBetween"] as const;

/** The index-bearing fields, one entry per field: `dec.<name>` for decorations, the rest by their own name. */
export type IndexFields = Record<string, unknown>;

// A JSON copy, not `structuredClone`, which Safari 15.0 to 15.3 lacks.
const copy = <T>(v: T): T => (v === undefined ? v : (JSON.parse(JSON.stringify(v)) as T));

/** The index-bearing fields as a JSON-safe value, for the undo snapshot. */
export function indexFieldsOf(s: AppState): IndexFields {
  const d = s.decorations;
  const w = s.extras.waterfall;
  const out: IndexFields = {};
  for (const k of DECORATION_KEYS) out["dec." + k] = copy(d[k]);
  out.spacerIndices = copy(isObj(w) ? w.spacerIndices : undefined);
  out.detailGroups = copy(isObj(w) ? w.detailGroups : undefined);
  out.totalIndices = copy(isObj(w) ? w.totalIndices : undefined);
  out.breakout = copy(isObj(s.extras.pie) ? s.extras.pie.breakout : undefined);
  out.pieExplode = s.pieExplode;
  out.labelOffsets = copy(s.extras.labelOffsets);
  out.butterflySplit = isObj(s.extras.butterfly) ? s.extras.butterfly.split : undefined;
  // The parked nudges go with their column; undo has to bring them back after a removal or transpose.
  out.parked = copy(heldNudges());
  return out;
}

/** Write one field of `indexFieldsOf` back; `undefined` removes it. */
function setIndexField(k: string, v: unknown): void {
  const value = copy(v);
  if (k.startsWith("dec.")) {
    const d = state.decorations as Record<string, unknown>;
    if (value === undefined) delete d[k.slice(4)];
    else d[k.slice(4)] = value;
  } else if (k === "spacerIndices" || k === "detailGroups" || k === "totalIndices") {
    const w: Record<string, unknown> = isObj(state.extras.waterfall) ? { ...state.extras.waterfall } : {};
    if (value === undefined) delete w[k];
    else w[k] = value;
    if (isObj(state.extras.waterfall) || value !== undefined) state.extras.waterfall = w as never;
  } else if (k === "breakout") {
    const p: Record<string, unknown> = isObj(state.extras.pie) ? { ...state.extras.pie } : {};
    if (value === undefined) delete p.breakout;
    else p.breakout = value;
    if (isObj(state.extras.pie) || value !== undefined) state.extras.pie = p as never;
  } else if (k === "pieExplode") {
    if (typeof value === "string") state.pieExplode = value;
  } else if (k === "labelOffsets") {
    if (value === undefined) delete state.extras.labelOffsets;
    else state.extras.labelOffsets = value as never;
  } else if (k === "parked") {
    restoreHeldNudges(Array.isArray(value) ? (value as [number, unknown][]) : undefined);
  } else if (k === "butterflySplit") {
    const b: Record<string, unknown> = isObj(state.extras.butterfly) ? { ...state.extras.butterfly } : {};
    if (value === undefined) delete b.split;
    else b.split = value;
    if (isObj(state.extras.butterfly) || value !== undefined) state.extras.butterfly = b as never;
  }
}

/** Put a snapshot's index fields back: only what `indexFieldsOf` wrote, and only when the snapshot has them. */
export function restoreIndexFields(snap: unknown): void {
  if (!isObj(snap)) return;
  for (const k of Object.keys(indexFieldsOf(state))) setIndexField(k, snap[k]);
}

/** The opening column's mark of a waterfall, put back from a snapshot: a paste or transpose of the same shape took it without a shift to undo. */
export function restoreOpeningMark(snap: unknown): void {
  if (state.kind === "waterfall" && isObj(snap)) setIndexField("totalIndices", snap.totalIndices);
}

const inverseOf = (c: StructureChange): StructureChange =>
  c.kind === "series-roles"
    ? { ...c, names: c.was, was: c.names }
    : c.kind === "points"
      ? { ...c, from: c.to, to: c.from }
      : {
          ...c,
          // The sheet an undo moves the fields over is the one after the edit, not the one the grid read.
          points: undefined,
          kind: c.kind.endsWith("insert") ? c.kind.replace("insert", "remove") : c.kind.replace("remove", "insert"),
        };

/**
 * Whether a step of structure changes can be undone by moving the live fields: every change is a plain insert or
 * remove, a rename of roles, or a paste of another table (`replace`, whose one effect is the opening mark `pre` gives back).
 */
export function isShiftable(changes: StructureChange[]): boolean {
  return (
    changes.length > 0 &&
    changes.every(
      (c) =>
        c.kind === "series-roles" ||
        c.kind === "points" ||
        c.kind === "replace" ||
        (/^(series|category)-(insert|remove)$/.test(c.kind) && c.index !== undefined),
    )
  );
}

/**
 * Undo a structure edit on the fields as they are now: the inverse is a shift applied to what is there, because the
 * snapshot's copy predates what the user did in the panel since (a CAGR arrow ticked after the step). A field the
 * edit dropped cannot come back by shifting, so a field still exactly as the edit left it is put back as it was (`pre`).
 */
export function undoStructureStep(changes: StructureChange[], pre: IndexFields, post: IndexFields): void {
  const now = indexFieldsOf(state);
  for (const c of [...changes].reverse()) if (c.kind !== "replace") shiftIndexFields(inverseOf(c));
  for (const k of new Set([...Object.keys(pre), ...Object.keys(post)])) {
    if (JSON.stringify(now[k]) === JSON.stringify(post[k])) setIndexField(k, pre[k]);
  }
}

/** Redo a structure edit: the same shift the grid applied the first time, on the fields as they are now. */
export function redoStructureStep(changes: StructureChange[]): void {
  for (const c of changes) shiftIndexFields(c);
}
