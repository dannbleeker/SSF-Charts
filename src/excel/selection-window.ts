/**
 * READ A LARGE EXCEL SELECTION IN A WINDOW, AND KNOW HOW FAR THE WINDOW MUST REACH.
 *
 * A chart holds `rowNeed` x `colNeed` visible cells AFTER the blank leading edge, but the cells of a
 * selection are not asked for until it is known how far the window has to extend to find them:
 * hidden and filtered rows and columns sit inside it, and so does a blank edge. Two things used to
 * go wrong. Each pass widened by the number of visible rows still missing, as if every row in the
 * way were visible, so a table filtered to 6% visible took four passes to find a quarter of its
 * series. And a blank first window doubled BOTH axes every pass, asking for tens of millions of
 * cells, each three times over (values, number format, text).
 *
 * So: which rows and columns are hidden is asked first, and cheaply (a range reports hidden for
 * all, none or some of its rows, and only a mixed span is split further), which says exactly how
 * far the window reaches to hold N visible ones. The rows and the columns are asked in the same
 * round trips, so an ordinary selection costs the host its size, one look at hidden-ness and its
 * cells, and nothing more. Cells are read once, as strips added to the window
 * rather than the window again, and the total asked for is capped. Where the cap, or the length of
 * the hidden run, stops the reading short of what the chart could hold, that is reported as such.
 */
import { keepVisible, leadingBlank } from "./cell-text";

/** How often the window is widened for the blank edge before it is taken as it is. */
export const WIDEN_PASSES = 4;
/** How many rows or columns of one axis are looked at for hidden-ness before the search gives up. */
const HIDDEN_SCAN_MAX = 262144;
/** The first span asked about as a whole, and how many parts a mixed span is split into. */
const SPAN = 256;
const SPLIT = 16;
/** The most one round of the hidden search looks at beyond what it has seen. */
const ROUND_MAX = 65536;

/** One window of cells as the host handed it over, with which of its rows and columns are visible. */
export interface Grids {
  values: unknown[][] | null;
  numberFormat?: unknown[][];
  text?: unknown[][];
  keepRow: boolean[];
  keepCol: boolean[];
}

/** What reading a selection produced. `stopped` is true when the window could not reach what the chart holds. */
export interface Reading {
  grids: Grids;
  stopped: boolean;
  /** Cells asked for, summed over everything read (each asked for as values, number format and text). */
  cells: number;
}

interface Size {
  rows: number;
  cols: number;
}
type Axis = "row" | "col";
interface Scan {
  axis: Axis;
  size: number;
  flags: boolean[];
  visible: number;
}
interface Cells {
  values: unknown[][] | null;
  numberFormat?: unknown[][];
  text?: unknown[][];
}

/** The cap on the cells asked for across a whole read: twice what a full chart's window is. */
export const cellCap = (rowNeed: number, colNeed: number) => 2 * rowNeed * colNeed;

/** A one-cell-wide (or one-cell-high) span of `axis` from `a` up to, not including, `b`. */
function spanRange(range: Excel.Range, axis: Axis, a: number, b: number): Excel.Range {
  const at = (i: number) => (axis === "row" ? range.getCell(i, 0) : range.getCell(0, i));
  return b - a === 1 ? at(a) : at(a).getBoundingRect(at(b - 1));
}

/** One axis's stretch to ask about: the rows or columns `from` up to, not including, `to`. */
interface Look {
  axis: Axis;
  from: number;
  to: number;
}
interface Pending {
  look: Look;
  out: boolean[];
  spans: [number, number][];
}

/**
 * The spans a look starts with. The first SPAN entries of an axis are where nearly every selection is
 * decided, so they start in SPLIT-sized spans: a plain table is answered by the first round, and one
 * with hidden rows by the second, where a start of one 256-span would need a third.
 */
function startSpans({ from, to }: Look): [number, number][] {
  const fine = from === 0 ? Math.min(to, SPAN) : from;
  const spans: [number, number][] = [];
  for (let a = from; a < fine; a += SPLIT) spans.push([a, Math.min(fine, a + SPLIT)]);
  for (let a = fine; a < to; a += SPAN) spans.push([a, Math.min(to, a + SPAN)]);
  return spans;
}

/**
 * Which of the rows or columns of each look are visible, the looks of both axes asked in the SAME
 * round trips. A span is asked about whole (`rowHidden` is true for all, false for none, null for
 * some) and only a mixed one is split, so a selection with nothing hidden costs a handful of requests
 * and a filtered one costs a few per visible row, not one per row.
 */
async function scanSpans(
  context: Excel.RequestContext,
  range: Excel.Range,
  looks: Look[],
  modern: boolean,
): Promise<boolean[][]> {
  const all: Pending[] = looks.map((look) => ({
    look,
    out: Array.from({ length: look.to - look.from }, () => true),
    spans: modern ? startSpans(look) : [],
  }));
  while (all.some((p) => p.spans.length)) {
    const probes = all.map((p) =>
      p.spans.map(([a, b]) => {
        const r = spanRange(range, p.look.axis, a, b);
        if (p.look.axis === "row") r.load("rowHidden");
        else r.load("columnHidden");
        return r;
      }),
    );
    await context.sync();
    all.forEach((p, k) => {
      const { axis, from } = p.look;
      const next: [number, number][] = [];
      p.spans.forEach(([a, b], i) => {
        const hidden = axis === "row" ? probes[k][i].rowHidden : probes[k][i].columnHidden;
        if (hidden === true || (b - a === 1 && hidden)) p.out.fill(false, a - from, b - from);
        else if (hidden !== false && b - a > 1) {
          const step = Math.ceil((b - a) / SPLIT);
          for (let s = a; s < b; s += step) next.push([s, Math.min(b, s + step)]);
        }
      });
      p.spans = next;
    });
  }
  return all.map((p) => p.out);
}

/** The next look `s` needs to hold `need` visible ones, sized by the density of visible ones seen so far. */
function nextLook(s: Scan, need: number): Look | undefined {
  const limit = Math.min(s.size, HIDDEN_SCAN_MAX);
  if (s.visible >= need || s.flags.length >= limit) return undefined;
  const have = s.flags.length;
  const density = have ? Math.max(s.visible, 0.5) / have : 1;
  const want = Math.ceil(((need - s.visible) / density) * 1.2) + 1;
  return { axis: s.axis, from: have, to: Math.min(limit, have + Math.min(ROUND_MAX, Math.max(want, SPAN))) };
}

/** How far `s` reaches to hold `need` visible ones, and whether its look was complete. */
function reached(s: Scan, need: number): { n: number; complete: boolean } {
  if (s.visible < need) return { n: s.flags.length, complete: s.flags.length >= s.size };
  let seen = 0;
  return { n: s.flags.findIndex((k) => k && ++seen === need) + 1, complete: true };
}

/**
 * HOW FAR THE WINDOW MUST REACH ON BOTH AXES TO HOLD `needR` VISIBLE ROWS AND `needC` VISIBLE COLUMNS.
 * Asks about hidden-ness further only as far as it has to, and asks about the rows and the columns
 * in the same round trip: the two used to be asked one after the other, which cost an ordinary
 * selection a round trip it did not need. `complete` is false when the look gave up before finding them.
 */
async function reachBoth(
  context: Excel.RequestContext,
  range: Excel.Range,
  scans: [Scan, Scan],
  needs: [number, number],
  modern: boolean,
): Promise<{ n: number; complete: boolean }[]> {
  for (;;) {
    const asked = scans.map((s, i) => ({ s, look: nextLook(s, needs[i]) })).filter((a) => a.look);
    if (!asked.length) break;
    const parts = await scanSpans(
      context,
      range,
      asked.map((a) => a.look!),
      modern,
    );
    asked.forEach(({ s }, i) => {
      s.flags.push(...parts[i]);
      s.visible += parts[i].filter(Boolean).length;
    });
  }
  return scans.map((s, i) => reached(s, needs[i]));
}

/** The rectangle of `range` from (r0, c0), `rows` x `cols`; the range itself when that is all of it. */
function rect(range: Excel.Range, size: Size, r0: number, c0: number, rows: number, cols: number): Excel.Range {
  if (r0 === 0 && c0 === 0 && rows >= size.rows && cols >= size.cols) return range;
  return range.getCell(r0, c0).getBoundingRect(range.getCell(r0 + rows - 1, c0 + cols - 1));
}

/** Add the strip of rows below, and the strip of columns to the right, to what was read. */
function grow(have: Cells | undefined, right: Cells | undefined, below: Cells | undefined): Cells {
  const join = (k: "values" | "numberFormat" | "text") => {
    const base = have?.[k] ?? [];
    const wide = base.map((row, i) => (right?.[k]?.[i] ? row.concat(right[k]![i]) : row));
    return below?.[k] ? wide.concat(below[k]!) : wide;
  };
  return { values: join("values"), numberFormat: join("numberFormat"), text: join("text") };
}

/** The largest window, between what is read and what is wanted, that stays within `cap` cells. */
function fit(wr: number, wc: number, nr: number, nc: number, cap: number): [number, number] {
  if (nr * nc <= cap) return [nr, nc];
  let [lo, hi] = [0, 1];
  const at = (t: number): [number, number] => [wr + Math.floor(t * (nr - wr)), wc + Math.floor(t * (nc - wc))];
  for (let i = 0; i < 30; i++) {
    const mid = (lo + hi) / 2;
    const [r, c] = at(mid);
    if (r * c <= cap) lo = mid;
    else hi = mid;
  }
  return at(lo);
}

/** Load the cells of the listed rectangles in one round trip. */
async function load(context: Excel.RequestContext, rects: Excel.Range[]): Promise<Cells[]> {
  rects.forEach((r) => r.load("values,numberFormat,text"));
  await context.sync();
  return rects.map((r) => ({
    values: r.values as unknown[][] | null,
    numberFormat: r.numberFormat as unknown[][] | undefined,
    text: r.text as unknown[][] | undefined,
  }));
}

/** What the window still lacks, in visible rows and columns counted from the first, given what it holds. */
function wanted(g: Grids, rowNeed: number, colNeed: number): { r: number; c: number } {
  const kept = keepVisible(g.values ?? [], g.keepRow, g.keepCol);
  const edge = leadingBlank(kept);
  const keptCols = kept[0]?.length ?? 0;
  // A window with nothing in it says nothing about where the data starts: ask for as much again.
  if (!kept.length || edge.rows === kept.length) {
    return { r: Math.max(kept.length * 2, kept.length + rowNeed), c: Math.max(keptCols * 2, keptCols + colNeed) };
  }
  return { r: rowNeed + edge.rows, c: colNeed + edge.cols };
}

/**
 * Read the top-left window of `range` that holds `rowNeed` x `colNeed` visible cells after the blank
 * edge, growing it by strips. Null when the host hands over no cell data for the range (a whole
 * column or row: the caller finds the used range inside it and asks again).
 */
export async function readSized(
  context: Excel.RequestContext,
  range: Excel.Range,
  size: Size,
  modern: boolean,
  rowNeed: number,
  colNeed: number,
): Promise<Reading | null> {
  const rs: Scan = { axis: "row", size: size.rows, flags: [], visible: 0 };
  const cs: Scan = { axis: "col", size: size.cols, flags: [], visible: 0 };
  const cap = cellCap(rowNeed, colNeed);
  let cells: Cells | undefined;
  let [wr, wc, requested] = [0, 0, 0];
  let [needR, needC] = [rowNeed, colNeed];
  let stopped: boolean | undefined;
  for (let pass = 0; ; pass++) {
    const [re, ce] = await reachBoth(context, range, [rs, cs], [needR, needC], modern);
    const [nr, nc] = fit(wr, wc, Math.max(wr, re.n), Math.max(wc, ce.n), cap);
    stopped = nr < Math.max(wr, re.n) || nc < Math.max(wc, ce.n) || !re.complete || !ce.complete;
    if (nr === wr && nc === wc) break;
    if (pass >= WIDEN_PASSES + 1) {
      stopped = true;
      break;
    }
    const rights = wc < nc && wr ? rect(range, size, 0, wc, wr, nc - wc) : undefined;
    const belows = wr < nr ? rect(range, size, wr, 0, nr - wr, nc) : undefined;
    const got = await load(
      context,
      [rights, belows].filter((r): r is Excel.Range => !!r),
    );
    const right = rights ? got[0] : undefined;
    const below = belows ? got[rights ? 1 : 0] : undefined;
    if (!cells && below?.values == null) return null;
    cells = grow(cells, right, below);
    requested += (rights ? (nc - wc) * wr : 0) + (belows ? (nr - wr) * nc : 0);
    [wr, wc] = [nr, nc];
    const g = view(cells, rs, cs, wr, wc);
    ({ r: needR, c: needC } = wanted(g, rowNeed, colNeed));
  }
  return { grids: view(cells ?? { values: [] }, rs, cs, wr, wc), stopped: !!stopped, cells: requested };
}

/** The window's cells with the visibility of the rows and columns it covers. */
function view(cells: Cells, rs: Scan, cs: Scan, wr: number, wc: number): Grids {
  return { ...cells, keepRow: rs.flags.slice(0, wr), keepCol: cs.flags.slice(0, wc) };
}

/** A host that reports no size: the range is read whole, and visibility asked of what came back. */
export async function readUnsized(
  context: Excel.RequestContext,
  range: Excel.Range,
  modern: boolean,
): Promise<Reading | null> {
  const [cells] = await load(context, [range]);
  if (cells.values == null) return null;
  const rows = cells.values.length;
  const cols = cells.values[0]?.length ?? 0;
  const [keepRow, keepCol] = await scanSpans(
    context,
    range,
    [
      { axis: "row", from: 0, to: rows },
      { axis: "col", from: 0, to: cols },
    ],
    modern,
  );
  return { grids: { ...cells, keepRow, keepCol }, stopped: false, cells: rows * cols };
}
