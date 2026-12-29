import { MIN_LABEL_FS } from "./layout/frame";

/** What a number beside its bar has to go by, along the value axis: the lines that run through its row, and the ends of the room. */
export interface Lane {
  lines: readonly number[];
  from: number;
  to: number;
}

/** From `at` onwards (or back, where `step` is -1) the first place of a number `w` long that no line of the lane runs through. */
export function pastLines(at: number, w: number, lines: readonly number[], step: 1 | -1): number {
  let x = at;
  for (;;) {
    const hit = lines.find((l) => l > x && l < x + w);
    if (hit === undefined) return x;
    x = step > 0 ? hit + 2 : hit - 2 - w;
  }
}

/**
 * The place of a number that does not fit in its bar, which takes `start` to `end` of its row with whatever else lies there: after
 * it, or before it, and only where that is clear of every line of the lane; past the line next, and then a little smaller. Null where
 * no size a number has fits. `lengthAt` is the length of the number at a font size.
 */
export function besideBar(
  [start, end]: [number, number],
  lane: Lane,
  size: number,
  lengthAt: (fontSize: number) => number,
): { at: number; fontSize: number; before: boolean } | null {
  for (let fontSize = size; fontSize >= Math.min(size, MIN_LABEL_FS); fontSize -= 0.5) {
    const w = lengthAt(fontSize);
    const [after, before] = [end + 2, start - 2 - w];
    const [afterLine, beforeLine] = [pastLines(after, w, lane.lines, 1), pastLines(before, w, lane.lines, -1)];
    const fits = (x: number) => x >= lane.from && x + w <= lane.to;
    if (afterLine === after && fits(after)) return { at: after, fontSize, before: false };
    if (beforeLine === before && fits(before)) return { at: before, fontSize, before: true };
    if (fits(afterLine)) return { at: afterLine, fontSize, before: false };
    if (fits(beforeLine)) return { at: beforeLine, fontSize, before: true };
  }
  return null;
}
