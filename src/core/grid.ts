/**
 * Uniform spatial hash for axis-aligned box overlap queries.
 *
 * Exact for ANY cell size: a box is registered in every grid cell it overlaps,
 * and a query returns every item sharing a cell with the query box — so any true
 * overlap (whose non-empty intersection lies in some shared cell) is guaranteed
 * to be returned. The grid only PRUNES the candidate set; the caller still runs
 * the precise overlap test, so the decision is identical to a full scan, just
 * without the O(n²) `taken.some(...)` sweep the label/collision passes used.
 *
 * Cell size affects only speed (bigger cells → more candidates per query, more
 * cells spanned per big box), never correctness. Pick roughly the typical box
 * size so a query touches O(1) cells.
 */
export interface GridBox {
  x: number;
  y: number;
  w: number;
  h: number;
}

/**
 * Cells one box may occupy before it is treated as degenerate.
 *
 * The index sizes its cell to the largest label, so a real label covers a
 * handful of cells and a chart's worth of them covers a few hundred. Four
 * thousand is far past anything a layout produces and far short of anything
 * that costs time.
 */
const MAX_CELLS_PER_BOX = 4096;

/** One grid of cells: a box is registered in every cell it overlaps. */
class Cells<T> {
  private readonly inv: number;
  private readonly buckets = new Map<string, T[]>();

  constructor(cell: number) {
    this.inv = 1 / Math.max(1e-6, cell);
  }

  private forEachCell(b: GridBox, fn: (key: string) => void): void {
    const x0 = Math.floor(b.x * this.inv);
    const x1 = Math.floor((b.x + b.w) * this.inv);
    const y0 = Math.floor(b.y * this.inv);
    const y1 = Math.floor((b.y + b.h) * this.inv);
    // A box whose corners are not finite has no cells to visit, and a box
    // spanning more cells than any label could is not a label. Both used to be
    // enumerated one cell at a time: a label placed at 1e300 — which a value of
    // 1e308 in the datasheet produces — made this loop about 1e298 times,
    // allocating a Map key on each pass. Not slow: unbounded, in both time and
    // memory, from a number someone can type into a cell.
    if (!Number.isFinite(x0) || !Number.isFinite(x1) || !Number.isFinite(y0) || !Number.isFinite(y1)) return;
    // Past 2^52 cells a step of one no longer changes the index (`gx++` leaves it where it
    // was), so the loop below would never end: such a box gets the one cell degenerate
    // geometry gets. Reachable only by calling the index directly with coordinates near
    // 1e300, which no built chart passes it, but an unending loop is not a thing to leave in.
    const far = Math.max(Math.abs(x0), Math.abs(x1), Math.abs(y0), Math.abs(y1)) > 2 ** 52;
    if (far || (x1 - x0 + 1) * (y1 - y0 + 1) > MAX_CELLS_PER_BOX) {
      // Degenerate geometry still gets ONE cell, so it neither disappears from
      // the index nor drags the rest of the pass down with it. The cost is a
      // label that may overlap something — which is what it was already doing.
      fn(`${x0},${y0}`);
      return;
    }
    for (let gx = x0; gx <= x1; gx++) {
      for (let gy = y0; gy <= y1; gy++) fn(`${gx},${gy}`);
    }
  }

  insert(b: GridBox, item: T): void {
    this.forEachCell(b, (key) => {
      const arr = this.buckets.get(key);
      if (arr) arr.push(item);
      else this.buckets.set(key, [item]);
    });
  }

  some(b: GridBox, test: (item: T) => boolean): boolean {
    let hit = false;
    this.forEachCell(b, (key) => {
      if (hit) return;
      const arr = this.buckets.get(key);
      if (arr) {
        for (const item of arr) {
          if (test(item)) {
            hit = true;
            return;
          }
        }
      }
    });
    return hit;
  }
}

/**
 * The index. `cell` sizes the grid that `some` answers from; `neighbourhood` (default: the same) sizes a second,
 * coarser one that `nearby` answers from, so that "what shares a cell with this box" can mean the same thing
 * whatever `cell` is. Give them different sizes when one very wide box would otherwise make every cell hold the
 * whole chart (see `gridCellRobust`); with one size the two are one grid.
 */
export class BoxHash<T> {
  private readonly fine: Cells<T>;
  private readonly coarse: Cells<T> | null;

  constructor(cell: number, neighbourhood: number = cell) {
    this.fine = new Cells<T>(cell);
    this.coarse = neighbourhood === cell ? null : new Cells<T>(neighbourhood);
  }

  insert(b: GridBox, item: T): void {
    this.fine.insert(b, item);
    this.coarse?.insert(b, item);
  }

  /**
   * Run `test` against every item sharing a cell with `b`, short-circuiting on
   * the first truthy result — the pruned equivalent of `taken.some(test)`. An
   * item spanning several of the query's cells may be visited more than once;
   * the test is a pure predicate, so that only costs a repeat check, never a
   * wrong answer.
   */
  some(b: GridBox, test: (item: T) => boolean): boolean {
    return this.fine.some(b, test);
  }

  /**
   * `some`, but over the `neighbourhood` grid: every item sharing one of ITS cells with `b`, which is a
   * superset of what intersects `b`. For a caller that wants to look at the surroundings rather than test for
   * a hit. An item may be visited more than once.
   */
  nearby(b: GridBox, test: (item: T) => boolean): boolean {
    return (this.coarse ?? this.fine).some(b, test);
  }
}

/** A cell size ~ the largest box, so any overlapping pair lands within a step. */
export function gridCellFor(boxes: { w: number; h: number }[], min = 8): number {
  let m = min;
  for (const b of boxes) {
    if (b.w > m) m = b.w;
    if (b.h > m) m = b.h;
  }
  return m;
}

/**
 * The cell for the grid that answers overlap tests: `gridCellFor`, but not wider than most boxes need.
 *
 * `gridCellFor` sizes to the WIDEST box, which is the title, so every label of a chart shares a few cells with it
 * and a title 7000 px wide made 40,000 labels one bucket: 62 s, against 0.2 s with a cell the size of a label.
 * Here the cell is the size the 90th-percentile box needs, and never less than 1/48 of the widest, so the widest
 * box covers at most 49 x 49 cells, far under `MAX_CELLS_PER_BOX`, whatever else the chart holds. The cell only
 * prunes (a query still runs the exact test on what it finds), so the answers do not depend on it.
 */
export function gridCellRobust(boxes: { w: number; h: number }[], min = 8): number {
  const widest = gridCellFor(boxes, min);
  if (!Number.isFinite(widest)) return widest;
  const sizes: number[] = [];
  for (const b of boxes) {
    const m = Math.max(b.w, b.h);
    if (Number.isFinite(m)) sizes.push(m);
  }
  if (!sizes.length) return widest;
  sizes.sort((a, b) => a - b);
  const typical = sizes[Math.floor(0.9 * (sizes.length - 1))];
  return Math.min(widest, Math.max(min, typical, widest / 48));
}
