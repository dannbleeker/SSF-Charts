/**
 * Uniform spatial hash for axis-aligned box overlap queries.
 *
 * A box is registered in every grid cell it overlaps, and a query returns every item sharing a
 * cell with the query box, so any true overlap is returned. The grid only PRUNES candidates; the
 * caller still runs the precise test. Cell size affects only speed, so pick roughly the typical
 * box size. The one exception is a degenerate box (see `MAX_CELLS_PER_BOX`), which gets one cell.
 */
export interface GridBox {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** Cells one box may occupy before it is treated as degenerate: far past anything a layout produces. */
const MAX_CELLS_PER_BOX = 4096;

/** A cell's size: square, or its own width and height where the boxes are far from square (steep strokes). */
export type Cell = number | { w: number; h: number };

/** One grid of cells: a box is registered in every cell it overlaps. */
class Cells<T> {
  private readonly invX: number;
  private readonly invY: number;
  private readonly buckets = new Map<string, T[]>();

  constructor(cell: Cell) {
    const { w, h } = typeof cell === "number" ? { w: cell, h: cell } : cell;
    this.invX = 1 / Math.max(1e-6, w);
    this.invY = 1 / Math.max(1e-6, h);
  }

  private forEachCell(b: GridBox, fn: (key: string) => void): void {
    const x0 = Math.floor(b.x * this.invX);
    const x1 = Math.floor((b.x + b.w) * this.invX);
    const y0 = Math.floor(b.y * this.invY);
    const y1 = Math.floor((b.y + b.h) * this.invY);
    // A box whose corners are not finite has no cells to visit: a label at 1e300 (a datasheet value of 1e308)
    // would otherwise loop without bound.
    if (!Number.isFinite(x0) || !Number.isFinite(x1) || !Number.isFinite(y0) || !Number.isFinite(y1)) return;
    // Past 2^52 cells `gx++` no longer changes the index, so the loop below would never end.
    const far = Math.max(Math.abs(x0), Math.abs(x1), Math.abs(y0), Math.abs(y1)) > 2 ** 52;
    if (far || (x1 - x0 + 1) * (y1 - y0 + 1) > MAX_CELLS_PER_BOX) {
      // Degenerate geometry gets ONE cell, so it neither disappears from the index nor drags the pass down.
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

  /** Take `item` out again, from the cells `box` filed it in, so that no later question is asked of it. */
  remove(box: GridBox, item: T): void {
    this.forEachCell(box, (key) => {
      const bucket = this.buckets.get(key);
      const i = bucket ? bucket.indexOf(item) : -1;
      if (i < 0) return;
      bucket![i] = bucket![bucket!.length - 1];
      bucket!.pop();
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

  constructor(cell: Cell, neighbourhood: Cell = cell) {
    this.fine = new Cells<T>(cell);
    this.coarse = neighbourhood === cell ? null : new Cells<T>(neighbourhood);
  }

  insert(b: GridBox, item: T): void {
    this.fine.insert(b, item);
    this.coarse?.insert(b, item);
  }

  /** Take out an item filed with the box `b`. */
  remove(b: GridBox, item: T): void {
    this.fine.remove(b, item);
    this.coarse?.remove(b, item);
  }

  /**
   * Run `test` against every item sharing a cell with `b`, stopping at the first truthy result.
   * An item may be visited more than once, so `test` should be a pure predicate.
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
 * `gridCellFor` sizes to the WIDEST box (the title), so every label shares cells with it and one very wide
 * title puts all labels in one bucket. Here the cell fits the 90th-percentile box and is never less than 1/48
 * of the widest, so the widest box covers at most 49 x 49 cells, far under `MAX_CELLS_PER_BOX`.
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

/**
 * `gridCellRobust` for each axis by itself, for boxes far from square: the stretches of a steep line are narrow and
 * tall, and a square cell either files each in thousands of cells or puts the whole chart in one.
 */
export function gridCellsRobust(boxes: { w: number; h: number }[], min = 8): { w: number; h: number } {
  return {
    w: gridCellRobust(
      boxes.map((b) => ({ w: b.w, h: 0 })),
      min,
    ),
    h: gridCellRobust(
      boxes.map((b) => ({ w: 0, h: b.h })),
      min,
    ),
  };
}
