import { MIN_LABEL_FS } from "./frame";
import { neighbourBudget, type LabelAnchor } from "./pie-labels";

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
const MAX_SHIFT_BOXES = 2;

/**
 * The heights the labels take when none of them may move closer than its box
 * to the next, held as near their slices as the order and `lo`..`hi` allow, or
 * `null` when that takes any of them further than `maxShift` — the least-squares
 * answer, which is the isotonic regression of the targets less the box offsets.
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

/**
 * Where a side's labels go when a dropped one is put back among them: the labels
 * standing, in the order of their slices, with the new one among them at `size`.
 * The answer is the new heights, or `null` when they cannot all be held within
 * reach of their slices.
 */
function tryAdd(
  anchors: LabelAnchor[],
  size: (number | null)[],
  order: number[],
  add: number,
  addSize: number,
  boxRatio: number,
  lo: number,
  hi: number,
  maxShift: number,
): { idx: number[]; y: number[] } | null {
  const idx = order.filter((i) => i === add || size[i] !== null);
  const slots = idx.map((i) => ({ target: anchors[i].y, h: (i === add ? addSize : (size[i] as number)) * boxRatio }));
  const y = spreadSlots(slots, lo, hi, maxShift);
  return y ? { idx, y } : null;
}

/** The sizes a dropped label is tried at, from the full size down to the floor. */
const trialSizes = (base: number): number[] => [base, Math.max(MIN_LABEL_FS, base * 0.75), MIN_LABEL_FS];

/**
 * The outside labels of a ring: sized by `neighbourBudget` (shrink, then drop,
 * the smallest share first), and then every one still dropped is given a place
 * if there is one — LARGEST SHARE FIRST, so that when there is room for some of
 * them it is the larger that get it.
 *
 * WHY MOVE. A wedge with no name is worse than a small name. Nord 45, Syd 30,
 * Øst 20, Vest 3 and Udland 2 leaves "Vest" and "Udland" 3pt apart on the ring,
 * and no size at or above the floor puts two labels in that: the choice was
 * between naming one and naming neither, and neither was what drew. A name can
 * sit a little way along its side, with the leader running to it, though — and it
 * is the leader that says which wedge it is.
 *
 * WHAT MAY MOVE, so that a name never lands beside the wrong wedge: only on a
 * side that has a dropped label to place, labels keep their ORDER down the side,
 * nobody is taken further than `MAX_SHIFT_BOXES` label boxes from its own slice,
 * and nothing leaves `lo`..`hi` — the height the ring's own labels already reach,
 * so the layout's vertical extent is the one it had. The least-squares spread
 * moves the labels in a crowd by the least that clears them, so a side that
 * dropped nothing, and a chart that needed no move, are the scene they were.
 *
 * A label that cannot be placed within reach stays dropped: it collides with
 * ones that are kept. `outside` says which slices hang their label outside the
 * ring; the others are inside their slice, take no part, and never move.
 */
export function placeOutsideLabels(
  anchors: LabelAnchor[],
  base: number,
  boxRatio: number,
  lo: number,
  hi: number,
  outside: boolean[],
): LabelPlan {
  const size = neighbourBudget(anchors, base, boxRatio);
  const dy = anchors.map(() => 0);
  const maxShift = MAX_SHIFT_BOXES * base * boxRatio;
  for (const right of [true, false]) {
    const order = anchors
      .map((_, i) => i)
      .filter((i) => anchors[i].right === right && anchors[i].span > 0 && outside[i])
      .sort((a, b) => anchors[a].y - anchors[b].y || a - b);
    const dropped = order.filter((i) => size[i] === null).sort((a, b) => anchors[b].span - anchors[a].span || a - b);
    for (const add of dropped) {
      for (const trial of trialSizes(base)) {
        const put = tryAdd(anchors, size, order, add, trial, boxRatio, lo, hi, maxShift);
        if (!put) continue;
        size[add] = trial;
        put.idx.forEach((i, k) => (dy[i] = Math.abs(put.y[k] - anchors[i].y) < 1e-6 ? 0 : put.y[k] - anchors[i].y));
        break;
      }
    }
  }
  return { size, dy };
}
