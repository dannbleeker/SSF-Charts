import { MIN_LABEL_FS, READABLE_FS } from "./frame";
import { minOf } from "../agg";
import { ownGapBudget, type LabelAnchor } from "./pie-labels";

/** Where each outside label is drawn: its size (`null` drops it) and how far it sits from its slice's own height. */
export interface LabelPlan {
  size: (number | null)[];
  dy: number[];
}

/** A label on one side, in the order of its slice down the side: where its slice wants it and how tall it is. */
interface Slot {
  target: number;
  h: number;
}

/** How far a label may sit from its own slice, in label boxes. A pointer that long still points; a longer one points past a neighbour. */
export const MAX_SHIFT_BOXES = 2;

/**
 * The heights the labels take when none of them may sit closer than the taller of two neighbours' boxes, held as near
 * their slices as the order and `lo`..`hi` allow, or `null` when that takes any of them further than `maxShift`: the
 * least-squares answer, which is the isotonic regression of the targets less the box offsets.
 */
function spreadSlots(slots: Slot[], lo: number, hi: number, maxShift: number): number[] | null {
  const off: number[] = [];
  let run = 0;
  slots.forEach((s, k) => {
    if (k) run += Math.max(slots[k - 1].h, s.h);
    off.push(run);
  });
  // Pool adjacent violators over the targets with the offsets taken out.
  const blocks: { sum: number; n: number }[] = [];
  slots.forEach((s, k) => {
    blocks.push({ sum: s.target - off[k], n: 1 });
    while (blocks.length > 1) {
      const b = blocks[blocks.length - 1];
      const a = blocks[blocks.length - 2];
      if (a.sum / a.n <= b.sum / b.n) break;
      blocks.splice(blocks.length - 2, 2, { sum: a.sum + b.sum, n: a.n + b.n });
    }
  });
  const top = hi - off[off.length - 1];
  if (lo > top) return null;
  const ys = blocks.flatMap((b) => Array.from({ length: b.n }, () => Math.min(Math.max(b.sum / b.n, lo), top)));
  const out = ys.map((z, k) => z + off[k]);
  return out.every((y, k) => Math.abs(y - slots[k].target) <= maxShift + 1e-9) ? out : null;
}

/** The sizes a crowd is tried at, from the full size down to the floor. */
function trialSizes(base: number): number[] {
  const out = [base];
  for (let s = base * 0.95; s > MIN_LABEL_FS; s *= 0.95) out.push(s);
  if (base > MIN_LABEL_FS) out.push(MIN_LABEL_FS);
  return out;
}

/** What a side is solved over: its labels in order down the side, and the frame they hang in. */
interface Side {
  anchors: LabelAnchor[];
  order: number[];
  boxRatio: number;
  lo: number;
  hi: number;
  maxShift: number;
  /** The sizes a crowd is tried at, largest first. */
  sizes: number[];
  /** Whether label `i`'s whole text fits at size `s` with its middle at height `y`. */
  fits: (i: number, y: number, s: number) => boolean;
}

/**
 * One size for the whole crowd, the largest at which every label in it fits where the spread puts it, and the heights
 * that go with it; `null` when none does down to the floor. `size` holds the labels outside the crowd at the sizes
 * they already have: they are part of the spread, so the crowd cannot be moved onto them.
 */
function solveCrowd(side: Side, crowd: Set<number>, size: (number | null)[]) {
  const idx = side.order.filter((i) => crowd.has(i) || size[i] !== null);
  // More labels than the side has room for at the smallest size: no need to try the others.
  const smallest = side.sizes[side.sizes.length - 1] * side.boxRatio;
  if ((idx.length - 1) * smallest > side.hi - side.lo + 1e-9) return null;
  for (const s of side.sizes) {
    const slots = idx.map((i) => ({
      target: side.anchors[i].y,
      h: (crowd.has(i) ? s : (size[i] as number)) * side.boxRatio,
    }));
    const y = spreadSlots(slots, side.lo, side.hi, side.maxShift);
    if (y && idx.every((i, k) => !crowd.has(i) || side.fits(i, y[k], s))) return { s, idx, y };
  }
  return null;
}

/** The runs of labels down a side whose slices are closer than a label box: the ones that cannot all stand at full size. */
function runsOf(side: Side, base: number): number[][] {
  const runs: number[][] = [];
  side.order.forEach((i, k) => {
    const near = k > 0 && side.anchors[i].y - side.anchors[side.order[k - 1]].y < base * side.boxRatio;
    if (near) runs[runs.length - 1].push(i);
    else runs.push([i]);
  });
  return runs;
}

/**
 * One side of the ring: every crowd that holds one of `dropped` is placed again as ONE group (see
 * `placeOutsideLabels`). Fills `size` and `dy`.
 */
function placeSide(side: Side, base: number, size: (number | null)[], dy: number[], dropped: Set<number>): void {
  const crowd = new Set<number>();
  for (const run of runsOf(side, base)) {
    if (!run.some((i) => dropped.has(i))) continue;
    // The label either side of a crowd joins it: a full-size name between two small ones reads as a mistake.
    const first = side.order.indexOf(run[0]);
    const last = side.order.indexOf(run[run.length - 1]);
    for (const i of side.order.slice(Math.max(0, first - 1), last + 2)) crowd.add(i);
  }
  if (!crowd.size) return;
  const span = (i: number) => side.anchors[i].span;
  for (let round = 0; round < 40 && crowd.size; round++) {
    const solved = solveCrowd(side, crowd, size);
    if (!solved) {
      // No size down to the floor holds them all: the smallest share goes.
      const worst = [...crowd].sort((a, b) => span(a) - span(b) || b - a)[0];
      crowd.delete(worst);
      size[worst] = null;
      continue;
    }
    // A label outside the crowd that the spread had to move is in the crowd now.
    const pushed = solved.idx.filter((i, k) => !crowd.has(i) && Math.abs(solved.y[k] - side.anchors[i].y) > 1e-6);
    if (pushed.length) {
      pushed.forEach((i) => crowd.add(i));
      continue;
    }
    // A label beside one that moved, at another size, belongs to the crowd too.
    const movedAt = new Set(
      solved.idx.filter((i, k) => crowd.has(i) && Math.abs(solved.y[k] - side.anchors[i].y) > 1e-6),
    );
    const beside = side.order.filter((i, k) => {
      if (crowd.has(i) || size[i] === null || Math.abs((size[i] as number) - solved.s) < 0.01) return false;
      return movedAt.has(side.order[k - 1]) || movedAt.has(side.order[k + 1]);
    });
    if (beside.length) {
      beside.forEach((i) => crowd.add(i));
      continue;
    }
    solved.idx.forEach((i, k) => {
      if (!crowd.has(i)) return;
      size[i] = solved.s;
      dy[i] = Math.abs(solved.y[k] - side.anchors[i].y) < 1e-6 ? 0 : solved.y[k] - side.anchors[i].y;
    });
    return;
  }
  for (const i of crowd) size[i] = null;
}

/** Whether sizes `a` name as many slices of a side as `b` does, with the smallest name larger. */
function betterSide(order: number[], a: (number | null)[], b: (number | null)[]): boolean {
  const drawn = (s: (number | null)[]) => order.flatMap((i) => s[i] ?? []);
  const [now, was] = [drawn(a), drawn(b)];
  return now.length >= was.length && minOf(now) > minOf(was) + 1e-9;
}

/**
 * The outside labels of a ring. The first pass sizes each from the gap to its nearest neighbour (`ownGapBudget`); a
 * label whose gap is under the floor is dropped by it, and so is its neighbour.
 *
 * A WEDGE WITH NO NAME is worse than a small name, and two slices 3pt apart on the ring fit no pair of labels at or
 * above the floor. So the crowd (the run of labels down a side whose slices are closer than a label box, that lost
 * one) is placed AGAIN, as one group: ONE SIZE for all of it, the largest at which they all fit, and where they will
 * not fit at their own heights the labels slide a little along the side, with a leader running to each. Where even
 * the floor holds them not all, the smallest share goes, never a larger one first.
 *
 * WHAT MAY MOVE, so that a name never lands beside the wrong wedge: only a crowd (and what it pushes), labels keep
 * their ORDER down the side, nobody is taken further than `MAX_SHIFT_BOXES` label boxes from its own slice, and
 * nothing leaves `lo`..`hi`, the height the ring's own labels already reach. The least-squares spread moves the crowd
 * by the least that clears it. A side that dropped nothing is placed again only where a name on it came out under
 * `READABLE_FS`, and keeps that only where the smallest name grows: a larger chart must not print smaller names.
 *
 * `cap` is the largest size a crowd is drawn at (the names inside the wedges, where there are any). `outside` says
 * which slices hang their label outside the ring; the others are inside their slice and take no part. `fits` says
 * whether a label's whole text fits where it would hang: a size is not taken that cuts a name its room would have
 * held in full.
 */
export function placeOutsideLabels(
  anchors: LabelAnchor[],
  base: number,
  boxRatio: number,
  lo: number,
  hi: number,
  outside: boolean[],
  fits: (i: number, y: number, s: number) => boolean = () => true,
  cap: number = base,
  shiftBoxes: number = MAX_SHIFT_BOXES,
): LabelPlan {
  const size = ownGapBudget(anchors, base, boxRatio);
  const dy = anchors.map(() => 0);
  const dropped = new Set(size.flatMap((s, i) => (s === null && anchors[i].span > 0 && outside[i] ? [i] : [])));
  for (const right of [true, false]) {
    const order = anchors
      .map((_, i) => i)
      .filter((i) => anchors[i].right === right && anchors[i].span > 0 && outside[i])
      .sort((a, b) => anchors[a].y - anchors[b].y || a - b);
    const side: Side = {
      anchors,
      order,
      boxRatio,
      lo,
      hi,
      maxShift: shiftBoxes * base * boxRatio,
      sizes: trialSizes(Math.min(base, cap)),
      fits,
    };
    // Labels that fit where they are, but too small to read: slid together where that draws the smallest of them larger.
    const tiny = order.filter(
      (i) => size[i] !== null && (size[i] as number) < Math.min(READABLE_FS, side.sizes[0]) - 1e-9,
    );
    const slid = { size: size.slice(), dy: dy.slice() };
    placeSide(side, base, size, dy, dropped);
    if (!tiny.length) continue;
    placeSide(side, base, slid.size, slid.dy, new Set([...dropped, ...tiny]));
    if (!betterSide(order, slid.size, size)) continue;
    for (const i of order) {
      size[i] = slid.size[i];
      dy[i] = slid.dy[i];
    }
  }
  return { size, dy };
}
