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
 * rather than the window again, and the total asked for is capped.
 *
 * A blank lead-in is the one thing the hidden-ness cannot say, and on a wide selection growing both
 * axes in proportion to find the data spends the cap on blank cells. When the window is blank, or
 * the next step would pass the cap, the selection's used range is asked for ONCE (it says where the
 * data starts and ends), and if the data starts away from the corner the window grows toward it and
 * only the part of each strip inside it is read: the rest is blank by definition and is filled in.
 * The blank in front of the box is not built at all: the grids start at the box's row and column
 * (`ro`, `co` of `Grids`), so a small table far from the corner costs what it holds, and the cells
 * held stay within the same cap as the cells read: a window read blind before the box was known is
 * cut at the box's far edges, and nothing is held past them.
 * A selection whose data starts at the corner is read as it was, and so is a host that cannot say.
 * The used range counts HIDDEN cells, so its start is only a hint: a stray cell in a hidden column or
 * row makes the box begin where nothing shows. A window that has reached the box's start and still
 * holds nothing visible keeps growing toward the box's far edge (`wanted`), and `Reading.past` says
 * when it ended with used cells still unread, so a chart that came out empty is reported as a stop.
 *
 * Where the cap, or the length of
 * the hidden run, stops the reading short of what the chart could hold, that is reported as such.
 * A selection in which the hidden-ness shows nothing visible at all is not read: there is nothing for
 * the cells to add, and reading them is the price of the whole window for one sentence.
 */
import { keepVisible, leadingBlank } from "./cell-text";
import { pushAll } from "../core/agg";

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
  /** The cells of the window from row `ro` and column `co` on: what lies before them is blank and is not held. */
  values: unknown[][] | null;
  numberFormat?: unknown[][];
  text?: unknown[][];
  ro: number;
  co: number;
  keepRow: boolean[];
  keepCol: boolean[];
}

/** What a cell that was not read holds, in each of the three grids. */
export const BLANK = { values: "", numberFormat: "General", text: "" } as const;

const countTrue = (k: boolean[], n = k.length) => k.slice(0, n).filter(Boolean).length;

/**
 * HOW MUCH OF THE WINDOW'S LEADING EDGE IS BLANK, from the cells held (which start at row `ro`, column
 * `co`; everything before is blank and not held). The same answer `leadingBlank` gives the whole window:
 * the visible rows before `ro` are all blank rows, and the visible columns before `co` are blank
 * columns, of which one stands in for them (a blank column in front of a headed data column is kept as
 * the series-name column, however many there are) and the rest are added back.
 */
export function leadEdge(values: unknown[][], keepRow: boolean[], keepCol: boolean[], ro: number, co: number) {
  const [lr, lc] = [countTrue(keepRow, ro), countTrue(keepCol, co)];
  const held = keepVisible(values, keepRow.slice(ro), keepCol.slice(co));
  const shown = lc ? held.map((row) => [BLANK.values, ...row]) : held;
  const edge = leadingBlank(shown);
  const blank = edge.rows === held.length;
  return {
    rows: lr + edge.rows,
    cols: edge.cols + (lc > 1 && !blank ? lc - 1 : 0),
    blank,
    /** The visible rows and columns of the window, and the held cells with one blank column for the lead. */
    shownRows: lr + held.length,
    shownCols: lr + held.length ? countTrue(keepCol) : 0,
    shown,
  };
}

/** What reading a selection produced. `stopped` is true when the window could not reach what the chart holds. */
export interface Reading {
  grids: Grids;
  stopped: boolean;
  /** Cells asked for, summed over everything read (each asked for as values, number format and text). */
  cells: number;
  /** True when the used range says cells lie past the window's far edge: what was read is not all there is. */
  past?: boolean;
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

/**
 * Whether any column of `range` before its column `to` is visible: the columns a used range leaves out of a selection of
 * whole columns, which the same cells selected as a rectangle would have read as a blank column in front of the data.
 */
export async function anyColumnVisibleBefore(
  context: Excel.RequestContext,
  range: Excel.Range,
  to: number,
  modern: boolean,
): Promise<boolean> {
  if (!(to > 0)) return false;
  const [flags] = await scanSpans(context, range, [{ axis: "col", from: 0, to }], modern);
  return flags.some(Boolean);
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
      pushAll(s.flags, parts[i]);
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

/** The largest window, between what is read and what is wanted, that `ok` accepts (the one read, if none is). */
function fit(wr: number, wc: number, nr: number, nc: number, ok: (r: number, c: number) => boolean): [number, number] {
  if (ok(nr, nc)) return [nr, nc];
  let [lo, hi] = [0, 1];
  const at = (t: number): [number, number] => [wr + Math.floor(t * (nr - wr)), wc + Math.floor(t * (nc - wc))];
  for (let i = 0; i < 30; i++) {
    const mid = (lo + hi) / 2;
    if (ok(...at(mid))) lo = mid;
    else hi = mid;
  }
  return at(lo);
}

/** Load the cells of the listed rectangles in one round trip. */
async function load(context: Excel.RequestContext, rects: Excel.Range[]): Promise<Cells[]> {
  if (!rects.length) return [];
  rects.forEach((r) => r.load("values,numberFormat,text"));
  await context.sync();
  return rects.map((r) => ({
    values: r.values as unknown[][] | null,
    numberFormat: r.numberFormat as unknown[][] | undefined,
    text: r.text as unknown[][] | undefined,
  }));
}

/**
 * Where the data of the selection lies inside it, in rows and columns from its top-left (the end
 * excluded). Known only once the window has shown a blank lead-in or the cap would stop it.
 */
interface Box {
  r0: number;
  c0: number;
  r1: number;
  c1: number;
}

/** Everything one read of a selection carries from pass to pass. */
interface State {
  context: Excel.RequestContext;
  range: Excel.Range;
  size: Size;
  modern: boolean;
  rowNeed: number;
  colNeed: number;
  cap: number;
  rs: Scan;
  cs: Scan;
  cells?: Cells;
  /** The cells held start at this row and column of the window: the blank before the data's box is not built. */
  ro: number;
  co: number;
  /** The window read so far, and the cells asked for to read it. */
  wr: number;
  wc: number;
  requested: number;
  box?: Box;
  /** Whether the data's box has been asked for (once), and whether the window holds nothing visible. */
  asked: boolean;
  blank: boolean;
}

/** The cells of `[0, r) x [0, c)` that can hold data: all of them, or those inside the data's box. */
function inside(st: State, r: number, c: number): number {
  const b = st.box;
  if (!b) return r * c;
  return Math.max(0, Math.min(r, b.r1) - b.r0) * Math.max(0, Math.min(c, b.c1) - b.c0);
}

/** Whether a window of `r` x `c` keeps the cells asked for over the whole read within the cap. */
function affordable(st: State, r: number, c: number): boolean {
  return st.requested + inside(st, r, c) - inside(st, st.wr, st.wc) <= st.cap;
}

/** A strip of the window to add, and the part of it that is asked of the host. */
interface Strip {
  rows: number;
  cols: number;
  rect?: Excel.Range;
  /** Where the asked part sits in the strip, and how many cells it is. */
  dr: number;
  dc: number;
  asked: number;
}

/**
 * The strip of rows `r0..` and columns `c0..` and what of it the host is asked for: all of it, or where
 * it meets the data's box. What the box leaves out is blank, and is filled in rather than read.
 */
function strip(st: State, r0: number, c0: number, rows: number, cols: number): Strip {
  // Only what is at or past the held origin is built: the blank before the data's box never is.
  const [h0, g0] = [Math.max(r0, st.ro), Math.max(c0, st.co)];
  const [hr, hc] = [Math.max(0, r0 + rows - h0), Math.max(0, c0 + cols - g0)];
  const b = st.box;
  const [a0, a1] = b ? [Math.max(h0, b.r0), Math.min(h0 + hr, b.r1)] : [h0, h0 + hr];
  const [x0, x1] = b ? [Math.max(g0, b.c0), Math.min(g0 + hc, b.c1)] : [g0, g0 + hc];
  if (a0 >= a1 || x0 >= x1) return { rows: hr, cols: hc, dr: 0, dc: 0, asked: 0 };
  const part = rect(st.range, st.size, a0, x0, a1 - a0, x1 - x0);
  return { rows: hr, cols: hc, rect: part, dr: a0 - h0, dc: x0 - g0, asked: (a1 - a0) * (x1 - x0) };
}

/** A strip's cells: what the host gave for its asked part, set among the blanks of the rest. */
function filled(s: Strip, got: Cells | undefined): Cells {
  const blank = (fill: unknown) => Array.from({ length: s.rows }, () => new Array<unknown>(s.cols).fill(fill));
  const put = (k: "values" | "numberFormat" | "text", fill: unknown) => {
    const grid = blank(fill);
    got?.[k]?.forEach((row, i) => row.forEach((v, j) => (grid[s.dr + i][s.dc + j] = v)));
    return got && !got[k] ? undefined : grid;
  };
  if (got?.values == null && s.rect) return { values: null };
  return {
    values: put("values", BLANK.values) ?? [],
    numberFormat: put("numberFormat", BLANK.numberFormat),
    text: put("text", BLANK.text),
  };
}

/** Read the window out to `nr` x `nc`: the strip to the right of what is read, then the strip below. Null when the host hands over no cells. */
async function readTo(st: State, nr: number, nc: number): Promise<boolean> {
  const { wr, wc } = st;
  const right = wc < nc && wr ? strip(st, 0, wc, wr, nc - wc) : undefined;
  const below = wr < nr ? strip(st, wr, 0, nr - wr, nc) : undefined;
  const strips = [right, below].filter((s): s is Strip => !!s);
  const got = await load(
    st.context,
    strips.flatMap((s) => (s.rect ? [s.rect] : [])),
  );
  let k = 0;
  const cells = strips.map((s) => filled(s, s.rect ? got[k++] : undefined));
  const [r, b] = [right ? cells[0] : undefined, below ? cells[right ? 1 : 0] : undefined];
  if (!st.cells && b?.values == null) return false;
  st.cells = grow(st.cells, r, b);
  st.requested += strips.reduce((n, s) => n + s.asked, 0);
  [st.wr, st.wc] = [nr, nc];
  return true;
}

/** What the window still lacks, in visible rows and columns counted from the first, given what it holds. */
function wanted(st: State): { r: number; c: number } {
  const lead = st.box ?? { r0: 0, c0: 0 };
  if (!st.cells) return { r: st.rowNeed + lead.r0, c: st.colNeed + lead.c0 };
  const edge = leadEdge(st.cells.values ?? [], st.rs.flags.slice(0, st.wr), st.cs.flags.slice(0, st.wc), st.ro, st.co);
  st.blank = edge.blank;
  if (!st.blank) return { r: st.rowNeed + edge.rows, c: st.colNeed + edge.cols };
  // A window with nothing in it says nothing about where the data starts: where the data's box says it
  // starts, or else ask for as much again.
  const [keptRows, keptCols] = [edge.shownRows, edge.shownCols];
  if (st.box) {
    const [r, c] = [st.rowNeed + st.box.r0, st.colNeed + st.box.c0];
    // The window has gone as far as the box's start and still shows nothing visible: the used range
    // counts HIDDEN cells, so a stray one (in a hidden column, or a hidden row) made the box start where
    // nothing shows. Keep going toward the box's far edge, as a window with no box does.
    const short = (kept: number, need: number, wr: number, end: number) => kept < need && wr < end;
    if (short(keptRows, r, st.wr, st.box.r1) || short(keptCols, c, st.wc, st.box.c1)) return { r, c };
  }
  return {
    r: Math.max(keptRows * 2, keptRows + st.rowNeed),
    c: Math.max(keptCols * 2, keptCols + st.colNeed),
  };
}

/**
 * Where the data in `range` lies, from its used range: a box, "blank" when nothing in it holds a value,
 * or nothing when the host cannot say (no used range, no row and column index, a refusal). It is a hint
 * that makes a read smaller, so a host that cannot give it is read as it always was.
 */
async function dataBox(st: State): Promise<Box | "blank" | undefined> {
  try {
    const used = st.modern ? st.range.getUsedRange(true) : st.range.getUsedRange();
    used.load("rowIndex,columnIndex,rowCount,columnCount");
    st.range.load("rowIndex,columnIndex");
    await st.context.sync();
    const [r0, c0] = [used.rowIndex - st.range.rowIndex, used.columnIndex - st.range.columnIndex];
    const [r1, c1] = [r0 + used.rowCount, c0 + used.columnCount];
    const ok = [r0, c0, r1, c1].every(Number.isFinite) && r0 >= 0 && c0 >= 0 && r1 > r0 && c1 > c0;
    return ok ? { r0, c0, r1: Math.min(r1, st.size.rows), c1: Math.min(c1, st.size.cols) } : undefined;
  } catch (err) {
    return (err as { code?: string } | null)?.code === "ItemNotFound" ? "blank" : undefined;
  }
}

/**
 * Ask where the data lies and narrow the read to it. Used when the window shows a blank lead-in or the
 * cap would stop it, and only when the data starts away from the selection's corner: a window that
 * starts at the corner is what the read already assumes. True when the read now knows more.
 */
async function learnBox(st: State): Promise<boolean> {
  const found = await dataBox(st);
  if (!found) return false;
  const box =
    found === "blank"
      ? { r0: 0, c0: 0, r1: Math.min(st.size.rows, st.rowNeed), c1: Math.min(st.size.cols, st.colNeed) }
      : found;
  if (found !== "blank" && box.r0 === 0 && box.c0 === 0) return false;
  st.box = box;
  holdFrom(st, box.r0, box.c0);
  // A blank box says where to stop looking, not where the data's far edge is (there is none): cutting the window
  // to it would cut it to rows that may all be hidden, and say so, while the visible blank rows lie past them.
  if (found !== "blank") clipHeld(st, box);
  st.rs.size = Math.min(st.rs.size, box.r1);
  st.cs.size = Math.min(st.cs.size, box.c1);
  return true;
}

/** From here on only the cells at or past (r0, c0) are held; what was read before them was blank. */
function holdFrom(st: State, r0: number, c0: number): void {
  const [dr, dc] = [Math.min(r0, st.wr), Math.min(c0, st.wc)];
  if (st.cells) {
    const cut = (g?: unknown[][]) => g?.slice(dr).map((row) => row.slice(dc));
    st.cells = {
      values: cut(st.cells.values ?? []) ?? [],
      numberFormat: cut(st.cells.numberFormat),
      text: cut(st.cells.text),
    };
  }
  [st.ro, st.co] = [r0, c0];
}

/**
 * The window read blind before the box was known may reach past the box's far edges (a first window
 * 4097 columns wide over data 4 wide). What lies beyond the box is blank by definition and is never
 * read, so the window ends at the box and the held grids are cut to match: the cells held are inside
 * the box, which is what `affordable` counts against the cap. The flags of the rows and columns past
 * the box are cut from the grids that `view` hands over (`keepRow` and `keepCol` end at the window), so
 * they are not counted in what is reported hidden; the scans themselves are shortened to the box.
 */
function clipHeld(st: State, box: Box): void {
  const [wr, wc] = [Math.min(st.wr, box.r1), Math.min(st.wc, box.c1)];
  if (st.cells) {
    const [rows, cols] = [Math.max(0, wr - st.ro), Math.max(0, wc - st.co)];
    const cut = (g?: unknown[][]) => g?.slice(0, rows).map((row) => row.slice(0, cols));
    st.cells = {
      values: cut(st.cells.values ?? []) ?? [],
      numberFormat: cut(st.cells.numberFormat),
      text: cut(st.cells.text),
    };
  }
  [st.wr, st.wc] = [wr, wc];
}

/** Whether to ask where the data lies: once, when the window could grow and is blank or past the cap. */
function shouldAsk(st: State, tr: number, tc: number): boolean {
  return !st.asked && (tr > st.wr || tc > st.wc) && (st.blank || !affordable(st, tr, tc));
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
  const st: State = {
    context,
    range,
    size,
    modern,
    rowNeed,
    colNeed,
    cap,
    rs,
    cs,
    ro: 0,
    co: 0,
    wr: 0,
    wc: 0,
    requested: 0,
    asked: false,
    blank: false,
  };
  let [needR, needC] = [rowNeed, colNeed];
  let stopped: boolean;
  for (let pass = 0; ;) {
    const [re, ce] = await reachBoth(context, range, [rs, cs], [needR, needC], modern);
    // Not one visible row (or column) in all that could be looked at: there is nothing to read, and
    // reading the cells would only find that out at the price of the whole window.
    if (!rs.visible || !cs.visible) {
      const gaveUp = (!rs.visible && !re.complete) || (!cs.visible && !ce.complete);
      return { grids: view({ values: [] }, st, 0, 0), stopped: gaveUp, cells: st.requested };
    }
    // What the window must hold, and no more than the data's box reaches once that is known.
    const tr = Math.max(st.wr, st.box ? Math.min(re.n, st.box.r1) : re.n);
    const tc = Math.max(st.wc, st.box ? Math.min(ce.n, st.box.c1) : ce.n);
    if (shouldAsk(st, tr, tc)) {
      st.asked = true;
      if (await learnBox(st)) {
        ({ r: needR, c: needC } = wanted(st));
        continue;
      }
    }
    const [nr, nc] = fit(st.wr, st.wc, tr, tc, (r, c) => affordable(st, r, c));
    stopped = nr < tr || nc < tc || !re.complete || !ce.complete;
    if (nr === st.wr && nc === st.wc) break;
    if (pass++ >= WIDEN_PASSES + 1) {
      stopped = true;
      break;
    }
    if (!(await readTo(st, nr, nc))) return null;
    ({ r: needR, c: needC } = wanted(st));
  }
  const past = !!st.box && (st.wr < st.box.r1 || st.wc < st.box.c1);
  return { grids: view(st.cells ?? { values: [] }, st, st.wr, st.wc), stopped, cells: st.requested, past };
}

/** The window's cells with the visibility of the rows and columns it covers. */
function view(cells: Cells, st: State, wr: number, wc: number): Grids {
  return { ...cells, ro: st.ro, co: st.co, keepRow: st.rs.flags.slice(0, wr), keepCol: st.cs.flags.slice(0, wc) };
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
  return { grids: { ...cells, ro: 0, co: 0, keepRow, keepCol }, stopped: false, cells: rows * cols };
}
