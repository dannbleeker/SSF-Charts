/**
 * The last moves of numbers, once everything else has its place: a line's or a combo's off the zero line, beside its own
 * point (`stepNumbersOffLines`), and any mark's out from under a callout's bubble (`liftNumbersFromBubbles`).
 *
 * ONE STEP, AFTER EVERY NUMBER HAS ITS PLACE. The zero line is only better not stood on. Asked inside the passes that
 * place the numbers, a move made for that alone took the only place a later number had, and that number was dropped or
 * buried. So the zero-line step moves a number only to a spot that covers nothing, and it costs no other. The lift from
 * under a bubble may cross a callout's tail, and a line where the number would else not be read.
 */

import type { LineNode, RectNode, SceneNode, TextNode } from "../scene";
import { minOf } from "../agg";
import { BoxHash, gridCellRobust } from "../grid";
import { MAX_NUDGE_TRAVEL, overlaps, tightBox, type Box } from "../collide";
import { MAX_LABELS, lineMeetsBox, onZeroLine } from "./line-labels";

/** The air under a number lifted over a bubble. */
const AIR = 0.05;

/** Half a marker, with its air. */
const MARK_R = 3.4;

/** The numbers that name a point of a line, and the difference caption, which names no point. */
const NUMBER = /^(?:combo-label-\d+-\d+|label-\d+-\d+|diff-label)$/;

/** The frame a mark is drawn in; an arrowhead's, generously. None for text, a line, or a shape no chart of lines draws. */
const markBox = (n: SceneNode): Box | null => {
  if (n.kind === "rect" || n.kind === "chevron") return n;
  if (n.kind === "ellipse") return { x: n.cx - n.rx, y: n.cy - n.ry, w: 2 * n.rx, h: 2 * n.ry };
  if (n.kind === "symbol") return { x: n.cx - n.size, y: n.cy - n.size, w: 2 * n.size, h: 2 * n.size };
  if (n.kind === "arrowhead") return { x: n.x - n.size, y: n.y - n.size, w: 2 * n.size, h: 2 * n.size };
  return null;
};

export const lineBox = (n: LineNode): Box => ({
  x: Math.min(n.x1, n.x2),
  y: Math.min(n.y1, n.y2),
  w: Math.abs(n.x2 - n.x1),
  h: Math.abs(n.y2 - n.y1),
});

/**
 * What a number may lie on: gridlines, and the shading behind the plot. EVERYTHING ELSE DRAWN IS IN THE WAY, so a
 * decoration added later is kept off without anyone listing it here.
 */
const UNDER_NUMBERS = /^(?:gridline|band-\d|area-)/;

/** A column, stacked or clustered (`seg-`) or a waterfall's (`bar-`): a number stays on one or off them all. */
const COLUMN = /^(?:seg|bar)-/;

/** What a chart has standing, by where it is. */
interface Standing {
  marks: Map<string, Box>;
  /** Whether a box covers anything drawn but `label` itself and what `passable` lets by, or changes the column it lies on. */
  covers: (box: Box, label: TextNode, was: Box, passable?: (node: SceneNode) => boolean) => boolean;
  /** A number now stands at `box`, which the next to move keeps off. */
  put: (label: TextNode, box: Box) => void;
  /** Whether the zero line, the growth arrow or a waterfall's dashed rule runs through a box. */
  struck: (box: Box) => boolean;
  /** Whether a box lies across a column's top, half on the fill and half off it. */
  onTop: (box: Box) => boolean;
}

function standingOn(nodes: readonly SceneNode[]): Standing {
  const marks = new Map<string, Box>();
  const things: { box: Box; node: SceneNode }[] = [];
  const columns: Box[] = [];
  // The growth arrow is drawn after the numbers have their places: one it could not pass over steps off it too.
  // A waterfall's own dashed rules are read the same way.
  const arrows: LineNode[] = [];
  let zero: ((b: Box) => boolean) | undefined;
  for (const node of nodes) {
    const name = node.name ?? "";
    if (node.kind === "text") {
      if (node.text) things.push({ box: tightBox(node), node });
      continue;
    }
    if (/^(?:cagr-line$|connector-|(?:spacer|empty)-bridge-)/.test(name) && node.kind === "line") arrows.push(node);
    if (name === "baseline" && node.kind === "line")
      zero = node.y1 === node.y2 ? onZeroLine(node.y1, false) : onZeroLine(node.x1, true);
    else if (UNDER_NUMBERS.test(name)) continue;
    else if (node.kind === "line") things.push({ box: lineBox(node), node });
    else if (node.kind === "rect" && COLUMN.test(name)) columns.push(node);
    else {
      const box = markBox(node);
      if (!box) continue;
      if (/^(?:combo-)?marker-/.test(name)) marks.set(name, box);
      things.push({ box, node });
    }
  }
  const index = new BoxHash<(typeof things)[number]>(gridCellRobust(things.map((t) => t.box)));
  for (const t of things) index.insert(t.box, t);
  const tops = new BoxHash<Box>(32);
  for (const c of columns) tops.insert({ x: c.x, y: c.y, w: c.w, h: 0 }, c);
  const fills = new BoxHash<Box>(gridCellRobust(columns));
  for (const c of columns) fills.insert(c, c);
  const onTop = (b: Box) =>
    tops.some(b, (c) => b.x < c.x + c.w && b.x + b.w > c.x && b.y + 1 < c.y && b.y + b.h - 1 > c.y);
  // A number's colour is chosen for what it lies on, so a move keeps it on a column or off them all.
  const onColumn = (b: Box) => fills.some(b, (c) => overlaps(b, c));
  return {
    marks,
    put: (node, box) => index.insert(box, { box, node }),
    struck: (b) => !!zero?.(b) || arrows.some((l) => lineMeetsBox(l, { ...b, y: b.y + b.h * 0.2, h: b.h * 0.6 })),
    onTop,
    covers: (box, label, was, passable) => {
      const core = { x: box.x + 1, y: box.y + box.h * 0.1, w: box.w - 2, h: box.h * 0.8 };
      return (
        (onColumn(box) && !onColumn(was)) ||
        index.some(box, ({ box: b, node }) => {
          if (node === label || passable?.(node)) return false;
          if (node.kind === "line") return lineMeetsBox(node, core);
          // An arrowhead's frame reaches well past its ink, as a line's does.
          return overlaps(node.kind === "arrowhead" ? core : box, b);
        })
      );
    },
  };
}

/** Where a number beside its own point `mark` may stand instead, the nearest to where it is first. */
function spotsAround(box: Box, mark: Box | undefined, fs: number, sideways: boolean, zero: number): Box[] {
  const nudged = [-0.25, 0.25, -0.5, 0.5, -0.75, 0.75, -1, 1].map((k) => k * fs);
  if (!mark) return nudged.map((dy) => ({ ...box, y: box.y + dy }));
  const cx = mark.x + mark.w / 2;
  const cy = mark.y + mark.h / 2;
  if (sideways) {
    const beside = [cx - MARK_R - 1 - box.w, cx + MARK_R + 1];
    // Past the zero line, either way of it.
    const past = Number.isNaN(zero) ? [] : [zero + 2, zero - 2 - box.w];
    const xs = [...beside, ...past, ...nudged.map((dx) => box.x + dx)];
    // Level with its point first, then a little above or below it.
    const spots = [0, -0.5 * fs, 0.5 * fs, -fs, fs].flatMap((dy) => xs.map((x) => ({ ...box, x, y: box.y + dy })));
    // Its point's own side of the zero line first: across it, a positive number reads as a negative one.
    const across = (b: Box) => Number((b.x + b.w / 2 - zero) * (cx - zero) < 0);
    return Number.isNaN(zero) ? spots : spots.sort((a, b) => across(a) - across(b));
  }
  return [
    { ...box, y: mark.y + mark.h + 1 },
    { ...box, y: mark.y - box.h - 1 },
    ...nudged.map((dy) => ({ ...box, y: box.y + dy })),
    { ...box, x: cx - MARK_R - 1 - box.w, y: cy - box.h / 2 },
    { ...box, x: cx + MARK_R + 1, y: cy - box.h / 2 },
    // Level with where it is, to one side of its point: over a column's top there is no room lower down.
    { ...box, x: cx - MARK_R - 1 - box.w },
    { ...box, x: cx + MARK_R + 1 },
  ];
}

/** Whether `box` still reads as the number of the point at `own`: no other point stands nearer to it, or between. */
function readsAsItsOwn(box: Box, own: Box, marks: readonly Box[], sideways: boolean): boolean {
  // No farther from its point than a line of text: farther off, it is read with whatever is there.
  const gapX = Math.max(own.x - box.x - box.w, box.x - own.x - own.w, 0);
  const gapY = Math.max(own.y - box.y - box.h, box.y - own.y - own.h, 0);
  if (Math.hypot(gapX, gapY) > box.h) return false;
  const centre = (b: Box) => ({ x: b.x + b.w / 2, y: b.y + b.h / 2 });
  const at = centre(box);
  const mine = centre(own);
  const far = (p: { x: number; y: number }) => Math.hypot(p.x - at.x, p.y - at.y);
  return marks.every((m) => {
    const p = centre(m);
    if (Math.abs(p.x - mine.x) < 0.5 && Math.abs(p.y - mine.y) < 0.5) return true;
    // Sideways, a number past another point of its row reads as that point's.
    if (sideways && Math.abs(p.y - mine.y) < 0.5) return (p.x - mine.x) * (p.x - at.x) >= 0;
    // Upright, a lower line's number never stands over a higher line's point of the same category, nor the other way.
    if (!sideways && Math.abs(p.x - mine.x) < 0.5 && (p.y - mine.y) * (p.y - at.y) < 0) return false;
    return far(p) >= far(mine) - 0.5;
  });
}

/** Moves the numbers that stand on the zero line, a waterfall's dashed rule or under the growth arrow, where there is free room. In place. */
export function stepNumbersOffLines(nodes: readonly SceneNode[], width: number, height: number): void {
  const labels = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && NUMBER.test(n.name ?? ""));
  if (!labels.length || labels.length > MAX_LABELS) return;
  const stand = standingOn(nodes);
  const zeroLine = nodes.find((n) => n.name === "baseline");
  const sideways = zeroLine?.kind === "line" && zeroLine.y1 !== zeroLine.y2;
  const marks = [...stand.marks.values()];
  const zero = sideways && zeroLine?.kind === "line" ? zeroLine.x1 : NaN;
  for (const label of labels) {
    const own = stand.marks.get(label.name!.replace("label", "marker"));
    // A `label-` without a marker is another kind's: a slice's, a scatter point's.
    if (!own && label.name !== "diff-label") continue;
    if (label.name === "diff-label" && !zeroLine) continue;
    const box = tightBox(label);
    if (!stand.struck(box)) continue;
    const to = spotsAround(box, own, label.fontSize, sideways, zero).find(
      (b) =>
        b.x >= 0 &&
        b.y >= 0 &&
        b.x + b.w <= width &&
        b.y + b.h <= height &&
        !stand.struck(b) &&
        !stand.onTop(b) &&
        !stand.covers(b, label, box) &&
        (!own || readsAsItsOwn(b, own, marks, sideways)),
    );
    if (!to) continue;
    label.x += to.x - box.x;
    label.y += to.y - box.y;
    stand.put(label, to);
  }
}

const TAIL = (n: SceneNode) => /^callout-tail-/.test(n.name ?? "");
/** A tail, or any line but the arrows' (a combo's series line among them). */
const THIN = (n: SceneNode) => TAIL(n) || (n.kind === "line" && !/^(?:cagr-|diff-)/.test(n.name ?? ""));

/** A column's total or a waterfall step's value, or a line's number. */
const MARK_NUMBER = /^(?:total-\d|combo-label-|label-\d)/;

/**
 * A number over a mark that a callout's bubble covers goes up over the bubble, or a little higher, where that is free: of
 * everything drawn but the callouts' tails, which are trimmed afterwards only where they end on a number. Under an opaque
 * bubble a number is not read at all, so where nothing is free it may cross a line; never the growth or difference arrow.
 * A number
 * that stands IN a column stays in it: over the column it would read as its total.
 *
 * ONCE, after every bubble has its last place (they are cleared again round a growth arrow): a number lifted for a bubble
 * that then moved on was left hanging far above its column.
 */
export function liftNumbersFromBubbles(nodes: readonly SceneNode[]): void {
  const bubbles = nodes.filter((n): n is RectNode => n.kind === "rect" && /^callout-box-/.test(n.name ?? ""));
  if (!bubbles.length) return;
  const columns = nodes.filter((n): n is RectNode => n.kind === "rect" && COLUMN.test(n.name ?? ""));
  const stand = standingOn(nodes);
  for (const label of nodes) {
    if (label.kind !== "text" || !label.text || !MARK_NUMBER.test(label.name ?? "")) continue;
    const own = tightBox(label);
    const ink = { ...own, y: own.y + own.h * 0.2, h: own.h * 0.6 };
    const over = bubbles.filter((b) => overlaps(ink, b));
    if (!over.length) continue;
    const at = { x: own.x + own.w / 2, y: own.y + own.h / 2 };
    const inside = columns.find((c) => at.x > c.x && at.x < c.x + c.w && at.y > c.y && at.y < c.y + c.h);
    const low = minOf(over.map((b) => b.y)) - own.h - AIR;
    const spots = [0, 0.25, 0.5, 0.75, 1]
      .map((k) => ({ ...own, y: low - k * label.fontSize }))
      .filter((b) => b.y >= (inside?.y ?? 0) && own.y - b.y <= label.fontSize * MAX_NUDGE_TRAVEL);
    const to =
      spots.find((b) => !stand.covers(b, label, own, TAIL)) ?? spots.find((b) => !stand.covers(b, label, own, THIN));
    if (!to) continue;
    label.y += to.y - own.y;
    stand.put(label, to);
  }
}
