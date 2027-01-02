import { cutOf } from "./frame";

type Cut = NonNullable<ReturnType<typeof cutOf>>;
import type { LineNode, RectNode, SceneNode, TextNode } from "../scene";
import { minOf } from "../agg";
import { lineCount, textWidth } from "../scene";
import { movedPointLabels, SPACE, tightBox } from "../collide";
import { BoxHash, gridCellRobust, gridCellsRobust } from "../grid";

type Box = ReturnType<typeof tightBox>;

/** How far, in font sizes, a label may travel from where it hangs above its point. */
const MAX_TRAVEL = 4;

/**
 * The most labels in one category that are still separated. Past it the numbers are not legible anywhere, so the stack
 * is left where the layout put it and the pass costs nothing: placing each label against every one already placed is
 * quadratic in the series count.
 */
export const MAX_SEPARATED = 48;

/**
 * The most labels in one chart that are still separated: past it they stand closer side by side than a digit is wide
 * whatever is done above and below, and the pass costs seconds for numbers nobody can read.
 */
export const MAX_LABELS = 10_000;

/** The gap kept between stacked labels, so touching boxes are not read as overlapping. */
const AIR = 0.05;

/** The half extent of the largest marker (a highlighted point's), which a label must not stand on. */
const MARK_R = 3.4;

const overlap = (a: Box, b: Box) => a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y;

/** Whether a line's stretch (its 2pt stroke included) passes through a box: Liang-Barsky clipping of the segment. */
export function lineMeetsBox(l: { x1: number; y1: number; x2: number; y2: number }, b: Box): boolean {
  const dx = l.x2 - l.x1;
  const dy = l.y2 - l.y1;
  let t0 = 0;
  let t1 = 1;
  const edges = [
    [-dx, l.x1 - (b.x - 1)],
    [dx, b.x + b.w + 1 - l.x1],
    [-dy, l.y1 - (b.y - 1)],
    [dy, b.y + b.h + 1 - l.y1],
  ];
  for (const [p, q] of edges) {
    if (p === 0) {
      if (q < 0) return false;
    } else if (p < 0) {
      t0 = Math.max(t0, q / p);
    } else {
      t1 = Math.min(t1, q / p);
    }
  }
  return t0 <= t1;
}

/**
 * The nearest spot for `label` that no placed label covers and no other line's marker is under: below its own point,
 * just under the markers that lie below it (so a pack of close lines is numbered under the pack, in the lines' order),
 * or flush under a label already placed below it. Only when none of those is clear and inside the plot does it go
 * above, flush against the top of a placed label, since a lower line's number stacked above a higher line's reads as
 * the higher line's. Moves the label there and returns its box, or null with the label anywhere.
 */
function firstClearSpot(
  label: TextNode,
  base: Box,
  markY: number,
  home: { y: number; valign: TextNode["valign"] },
  fs: number,
  plotBottom: number,
  placed: Box[],
  struckByMark: (b: Box) => boolean,
  marksBelow: number[],
): Box | null {
  const spots: [number, TextNode["valign"]][] = [[markY + fs * 0.3, "top"]];
  // Never across its own point: a label below it starts under the point, one
  // above it ends over the spot where it hung.
  const below = markY + fs * 0.3;
  // Each label already placed under the pack is one more box to travel past.
  const reach = fs * MAX_TRAVEL + placed.length * label.h;
  for (const y of marksBelow) spots.push([Math.max(below, y + MARK_R + AIR), "top"]);
  // Only labels within reach can be flush against, or in the way of, a spot.
  const around = placed.filter((o) => o.y < home.y + label.h + reach && o.y + o.h > home.y - reach);
  for (const o of around) {
    spots.push([Math.max(below, o.y + o.h + AIR), "top"], [Math.min(home.y, o.y - AIR - label.h), "bottom"]);
  }
  const near = spots.filter(([y]) => Math.abs(y - home.y) <= reach);
  // Spots below the point first, each group nearest first.
  near.sort(
    (p, q) => (p[1] === q[1] ? 0 : p[1] === "top" ? -1 : 1) || Math.abs(p[0] - home.y) - Math.abs(q[0] - home.y),
  );
  for (const [y, valign] of near) {
    // `tightBox`, by hand: a top label's box starts at its y, a bottom one ends at y + h.
    const top = valign === "top" ? y : y + label.h - base.h;
    const cand = { x: base.x, y: top, w: base.w, h: base.h };
    if (cand.y < 0 || cand.y + cand.h > plotBottom) continue;
    if (around.some((o) => overlap(cand, o)) || struckByMark(cand)) continue;
    label.y = y;
    label.valign = valign;
    return cand;
  }
  return null;
}

/** Whether the zero line, level at `zero` upright and standing at x = `zero` sideways, runs through the box of a number. */
export const onZeroLine =
  (zero: number, sideways: boolean) =>
  (b: Box): boolean => {
    const [from, size] = sideways ? [b.x, b.w] : [b.y, b.h];
    return from + 1 < zero && from + size - 1 > zero;
  };

/**
 * Whether an upright point's number goes under it: the point is just under the zero line at `zero`, which would run
 * through a number over it, and there is room for one under it above `bottom`.
 */
export const underZero = (ptY: number, fs: number, zero: number, bottom: number): boolean =>
  // Over its point the digits reach from about 1.2 em above it to 0.45 em above it, and under it to 1.25 em below.
  ptY - fs * 0.45 > zero && ptY - fs * 1.2 < zero && ptY + fs * 1.25 <= bottom;

/**
 * The places beside its point for a number its own line runs through both over and under it, as on a steep climb: over the
 * point or under it, to the left or the right, half a number's width off and then a whole one, so that it still touches its point.
 */
export function besidePoint(home: Box, under: number): Box[] {
  const step = home.w / 2 + MARK_R + AIR;
  return [0.5, 1].flatMap((k) =>
    [home.y, under].flatMap((y) => [-k, k].map((side) => ({ ...home, x: home.x + side * step, y }))),
  );
}

/** The places a category's labels took, handed out again from the top in the order of the lines: a lower line's
 * number never stands over a higher line's. */
function inLineOrder(group: TextNode[], fixedAt?: (b: Box) => boolean): void {
  const was = group.map((t) => ({ y: t.y, valign: t.valign, met: !!fixedAt?.(tightBox(t)) }));
  const places = group.map((t) => ({ top: tightBox(t).y, y: t.y, valign: t.valign })).sort((a, b) => a.top - b.top);
  group.forEach((t, i) => {
    if (t.y !== places[i].y) movedPointLabels.add(t);
    t.y = places[i].y;
    t.valign = places[i].valign;
  });
  // Places are dealt only where no number lands on text that stands where it is, which would drop it.
  if (group.some((t, i) => !was[i].met && fixedAt?.(tightBox(t))))
    group.forEach((t, i) => {
      t.y = was[i].y;
      t.valign = was[i].valign;
    });
}

/**
 * Value labels of lines that run close together, kept off one another.
 *
 * Every label hangs over its own point, so two series within about a line of text of each other at one category would
 * print their numbers through each other. These labels are not in the de-collision pass's movable set: a line's number
 * names ITS point, and that pass only nudges upward, which would put the lower series' number above the upper
 * series' point.
 *
 * So per category, top series first: a label that lands on one already placed, or on another line's marker, goes
 * BELOW its own point instead (see `firstClearSpot`). Only a label that collides moves, and only to a spot that is
 * clear and inside the plot, so a chart whose lines are apart is untouched.
 *
 * `marks` maps a label's node name to the y of the point it names. `fixedAt` says whether a box meets text that stands
 * where it is (a combo's column labels and totals): a new spot must clear it, a label that is clear of it where it
 * hangs is not moved for it. A label that finds no clear spot stays where it hung.
 */
export function separatePointLabels(
  nodes: SceneNode[],
  marks: ReadonlyMap<string, number>,
  fs: number,
  plotBottom: number,
  fixedAt?: (b: Box) => boolean,
  avoid?: (b: Box) => boolean,
): void {
  if (marks.size > MAX_LABELS) return;
  const byCategory = new Map<string, TextNode[]>();
  for (const n of nodes) {
    if (n.kind !== "text" || !n.name || !marks.has(n.name)) continue;
    const c = n.name.slice(n.name.lastIndexOf("-") + 1);
    const group = byCategory.get(c);
    if (group) group.push(n);
    else byCategory.set(c, [n]);
  }
  // Every point of the category, one whose number was left out too.
  const points = new Map<string, number[]>();
  for (const [name, y] of marks) {
    const c = name.slice(name.lastIndexOf("-") + 1);
    const list = points.get(c);
    if (list) list.push(y);
    else points.set(c, [y]);
  }
  for (const [c, group] of byCategory) {
    if (group.length > MAX_SEPARATED) continue;
    const markOf = (t: TextNode) => marks.get(t.name!) ?? t.y;
    group.sort((a, b) => markOf(a) - markOf(b));
    const ys = points.get(c)!;
    const placed: Box[] = [];
    for (const label of group) {
      let box = tightBox(label);
      const markY = markOf(label);
      // On another line's marker (its own, and one at the very same place, are never under it).
      const struckByMark = (b: Box) =>
        ys.some((y) => Math.abs(y - markY) > 0.5 && b.y < y + MARK_R && b.y + b.h > y - MARK_R);
      const blocked = (b: Box) => struckByMark(b) || !!fixedAt?.(b);
      if (placed.some((o) => overlap(box, o)) || struckByMark(box)) {
        const home = { y: label.y, valign: label.valign };
        const under = ys.filter((y) => y > markY + 0.5);
        const spot = (no: (b: Box) => boolean) =>
          firstClearSpot(label, box, markY, home, fs, plotBottom, placed, no, under);
        // Clear of what is better not stood on where some spot is, and where none is, clear of the rest.
        let found = avoid && spot((b) => blocked(b) || avoid(b));
        if (!found) {
          Object.assign(label, home);
          found = spot(blocked);
        }
        if (found) {
          box = found;
          movedPointLabels.add(label);
        } else Object.assign(label, home);
      }
      placed.push(box);
    }
    inLineOrder(group, fixedAt);
  }
}

/** The most labels in one chart that step aside for their neighbours: past it they stand far closer than two rows
 * can hold. */
const MAX_NEIGHBOURS = 2000;

/** The most spots tried for one number, the nearest first. */
const MAX_SPOTS = 12;

/** Two numbers side by side closer than this, in font sizes, read as one ("2,1002,600"). */
const NEIGHBOUR_AIR = 0.15;

/** The lines' own stretches, by where they run. */
function strokesOf(nodes: SceneNode[], cell: number): BoxHash<LineNode> {
  const lines = nodes.filter((n): n is LineNode => n.kind === "line" && /^(?:combo-)?line-/.test(n.name ?? ""));
  const boxes = lines.map((n) => ({
    x: Math.min(n.x1, n.x2),
    y: Math.min(n.y1, n.y2),
    w: Math.abs(n.x2 - n.x1),
    h: Math.abs(n.y2 - n.y1),
  }));
  // Cells as tall as the stretches are: a steep one would otherwise be filed in thousands of label-sized cells.
  const strokes = new BoxHash<LineNode>({ w: cell, h: Math.max(cell, gridCellsRobust(boxes).h) });
  lines.forEach((n, i) => strokes.insert(boxes[i], n));
  return strokes;
}

/** How many categories closer than a digit is wide still have their numbers stacked: two or three close dates. */
const MAX_CLOSE = 3;

/** The labels no step aside makes readable: of a long run of categories closer than a digit is wide, or of too many lines. */
function unreadable(columns: readonly TextNode[][], fs: number): Set<TextNode> {
  const x = (c: TextNode[]) => c[0].x + c[0].w / 2;
  const stays = new Set<TextNode>();
  for (let from = 0, to = 1; from < columns.length; from = to++) {
    while (to < columns.length && x(columns[to]) - x(columns[to - 1]) < fs * 0.5) to++;
    for (const c of columns.slice(from, to))
      if (to - from > MAX_CLOSE || c.length > MAX_SEPARATED) for (const t of c) stays.add(t);
  }
  return stays;
}

/**
 * The numbers along one line, kept off one another where the points stand closer than a number is wide: from the
 * left, one that would touch the number before it goes under its own point, or over its neighbours where there is no
 * room below (or `below` is false: an area's fill is there). A spot that no line runs through first. One that finds
 * none stays where it hung.
 */
export function separateNeighbourLabels(
  nodes: SceneNode[],
  marks: ReadonlyMap<string, number>,
  fs: number,
  plotBottom: number,
  below: boolean,
  fixedAt?: (b: Box) => boolean,
  avoid?: (b: Box) => boolean,
): void {
  const labels = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && marks.has(n.name ?? ""));
  if (labels.length > MAX_NEIGHBOURS) return;
  const centre = (t: TextNode) => t.x + t.w / 2;
  labels.sort((a, b) => centre(a) - centre(b));
  // Categories closer than a digit is wide, or more lines than can be told apart: no step aside makes them readable,
  // and looking at everything around each number is costly. Those stay where they hang.
  const columns: TextNode[][] = [];
  for (const [i, t] of labels.entries())
    if (i && centre(t) - centre(labels[i - 1]) <= 0.01) columns[columns.length - 1].push(t);
    else columns.push([t]);
  if (columns.length < 2) return;
  const stays = unreadable(columns, fs);
  const boxes = new Map(labels.map((t) => [t, tightBox(t)] as const));
  const cell = gridCellRobust([...boxes.values()]);
  const homes = new BoxHash<TextNode>(cell);
  for (const [t, b] of boxes) homes.insert(b, t);
  const placed = new BoxHash<Box>(cell);
  const points = new BoxHash<Box>(cell);
  for (const t of labels) {
    const dot = { x: centre(t) - MARK_R, y: marks.get(t.name!)! - MARK_R, w: 2 * MARK_R, h: 2 * MARK_R };
    points.insert(dot, dot);
  }
  const strokes = strokesOf(nodes, cell);
  const settled = new Set<TextNode>();
  // Each number's box where it now stands, and those moved onto one still to come, on its promise to step aside.
  const at = new Map(boxes);
  const gambles: { label: TextNode; home: Box; was: { x: number; y: number } }[] = [];
  for (const label of labels) {
    const home = boxes.get(label)!;
    const wide = (b: Box) => ({ ...b, x: b.x - fs * NEIGHBOUR_AIR, w: b.w + 2 * fs * NEIGHBOUR_AIR });
    const touches = (b: Box) => placed.some(wide(b), (o) => overlap(wide(b), o));
    const struck = (b: Box) => strokes.some(b, (l) => lineMeetsBox(l, b));
    // At a dip both arms of the line run through the number over it. It goes under the point, or higher between the
    // arms where they stand wider apart, or it stays: over a neighbour is no better.
    const free = !stays.has(label);
    const inDip = free && below && struck({ ...home, x: home.x + fs * 0.1, w: home.w - fs * 0.2, h: home.h * 0.8 });
    let box = home;
    const crowded = free && touches(home);
    if (crowded || inDip) {
      const markY = marks.get(label.name!)!;
      const under = markY + fs * 0.3;
      const spots: Box[] = [];
      // Flush over a neighbour, never so far that it reads as another point's.
      homes.some({ ...home, y: home.y - 2 * home.h, h: 3 * home.h }, (t) => {
        const o = boxes.get(t)!;
        const y = o.y - home.h - AIR;
        if (t !== label && y < home.y && y > home.y - 2 * home.h) spots.push({ ...home, y });
        return false;
      });
      spots.sort((p, q) => q.y - p.y);
      spots.length = Math.min(spots.length, MAX_SPOTS);
      if (inDip && !crowded) {
        spots.length = 0;
        for (let k = 1; k <= 5; k++) spots.push({ ...home, y: home.y - k * 0.3 * home.h });
      }
      if (below) {
        // Right under its point, or under the neighbours' points where those stand lower (the foot of a dip).
        let foot = under;
        points.some({ ...home, y: under, h: 2 * home.h }, (d) => {
          // A label of several lines keeps to its own point: pushed past another line's at this category, it reads as that one's.
          const own = lineCount(label.text) > 1 && Math.abs(d.x + MARK_R - centre(label)) < 0.5;
          if (!own && d.x < home.x + home.w && d.x + d.w > home.x && d.y > markY - 2 * MARK_R && d.y < under + home.h)
            foot = Math.max(foot, d.y + d.h + AIR);
          return false;
        });
        for (const y of foot > under ? [foot, under] : [under])
          if (y + home.h <= plotBottom) spots.unshift({ ...home, y });
      }
      if (inDip) for (const b of besidePoint(home, under)) if (b.x >= 0 && b.y + b.h <= plotBottom) spots.push(b);
      const open = spots.filter(
        (b) => b.y >= 0 && !touches(b) && !points.some(b, (d) => overlap(b, d)) && !fixedAt?.(b),
      );
      const clear = open.filter(
        (b) => !homes.some(b, (t) => t !== label && !settled.has(t) && overlap(wide(b), boxes.get(t)!)),
      );
      // A spot only a number still to come hangs over is better than touching one that is down: that one steps aside
      // in its turn.
      const spot =
        clear.find((b) => !struck(b) && !avoid?.(b)) ??
        clear.find((b) => !struck(b)) ??
        (crowded ? (clear[0] ?? open[0]) : undefined);
      if (spot) {
        if (!clear.includes(spot)) gambles.push({ label, home, was: { x: label.x, y: label.y } });
        label.x += spot.x - home.x;
        label.y += spot.y - home.y;
        box = spot;
        movedPointLabels.add(label);
      }
    }
    settled.add(label);
    placed.insert(box, box);
    at.set(label, box);
  }
  takeBack(gambles, at);
}

const shared = (a: Box, b: Box) =>
  (Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x)) * (Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y));

/** A number another had no room to step away from goes back where it hung, where less of it is covered there. */
function takeBack(
  gambles: readonly { label: TextNode; home: Box; was: { x: number; y: number } }[],
  at: Map<TextNode, Box>,
): void {
  for (const { label, home, was } of gambles) {
    const now = at.get(label)!;
    /** How much of `box` lies under the other numbers. */
    const under = (box: Box) => {
      let area = 0;
      for (const [t, b] of at) if (t !== label && overlap(box, b)) area += shared(box, b);
      return area;
    };
    if (under(now) <= under(home)) continue;
    Object.assign(label, was);
    at.set(label, home);
  }
}

/** The first spot a little above or below `home`, inside its own row, at one of `xs`, that `fits`. */
function clearOfItsLine(home: Box, xs: number[], pitch: number, fits: (b: Box) => boolean): Box | undefined {
  return [-0.5, 0.5, -0.75, 0.75, -1, 1, -1.25, 1.25]
    .map((k) => k * home.h)
    .filter((dy) => Math.abs(dy) + home.h / 2 <= pitch / 2)
    .flatMap((dy) => xs.map((x) => ({ ...home, x, y: home.y + dy })))
    .find(fits);
}

/** The point labels of `nodes`, the ones `marks` names, together by the category their name ends in. */
function labelsByCategory(nodes: SceneNode[], marks: ReadonlyMap<string, number>): Map<string, TextNode[]> {
  const byCategory = new Map<string, TextNode[]>();
  for (const n of nodes) {
    if (n.kind !== "text" || !n.name || !marks.has(n.name)) continue;
    const c = n.name.slice(n.name.lastIndexOf("-") + 1);
    const group = byCategory.get(c);
    if (group) group.push(n);
    else byCategory.set(c, [n]);
  }
  return byCategory;
}

/**
 * `separatePointLabels` turned sideways: the lines' numbers of one category stand in one row, each beside its mark,
 * so two values closer than a number is wide would print one on the other. Per category, rightmost line first: a label
 * that lands on one already placed, or on another line's marker, goes to the other side of its own point, or flush
 * against a label placed there (never so far that it reads as another line's). Where none of those is clear it is
 * dropped: two numbers on each other are not read at all, and one clear number is. A number its line runs through, as
 * at a low point where both arms go right, goes to the other side of its point where nothing is in the way.
 *
 * `marks` maps a label's node name to the x of the point it names, and `fixedAt` says whether a box meets text that
 * stands where it is: a number its line runs through is not moved onto such text. Nodes are compacted in place.
 */
export function separateSidewaysLabels(
  nodes: SceneNode[],
  marks: ReadonlyMap<string, number>,
  fs: number,
  plotLeft: number,
  canvasW: number,
  canvasH: number,
  fixedAt?: (b: Box) => boolean,
): void {
  if (marks.size > MAX_LABELS) return;
  const byCategory = labelsByCategory(nodes, marks);
  const strokes = strokesOf(nodes, fs * 4);
  const struck = (b: Box) => {
    const core = { x: b.x + 1, y: b.y + b.h * 0.1, w: b.w - 2, h: b.h * 0.8 };
    return strokes.some(core, (l) => lineMeetsBox(l, core));
  };
  const dropped = new Set<SceneNode>();
  const gap = fs * NEIGHBOUR_AIR;
  const air = gap * 0.99;
  const rowYs = [...byCategory.values()].map(([t]) => t.y).sort((a, b) => a - b);
  const pitch = minOf(rowYs.slice(1).map((y, i) => y - rowYs[i]));
  const markBox = (x: number, row: Box): Box => ({
    x: x - MARK_R,
    y: row.y + row.h / 2 - MARK_R,
    w: MARK_R * 2,
    h: MARK_R * 2,
  });
  for (const group of byCategory.values()) {
    if (group.length > MAX_SEPARATED) continue;
    const markOf = (t: TextNode) => marks.get(t.name!)!;
    group.sort((a, b) => markOf(b) - markOf(a));
    const xs = group.map(markOf);
    const placed: Box[] = [];
    for (const label of group) {
      const markX = markOf(label);
      const ink = textWidth(label.text, label.fontSize, label.bold);
      const homeX = label.align === "left" ? label.x : label.x + label.w - ink;
      const home = { ...tightBox(label), x: homeX, w: ink };
      const others = xs.filter((x) => Math.abs(x - markX) > 0.5);
      // On another line's marker, or past one: a number beyond a mark reads as that line's.
      const struckByMark = (b: Box) =>
        others.some((x) => (b.x < x + MARK_R && b.x + b.w > x - MARK_R) || (x - markX) * (x - (b.x + b.w / 2)) < 0);
      const open = (b: Box) =>
        b.x >= 0 &&
        b.x + b.w <= canvasW &&
        b.y >= 0 &&
        b.y + b.h <= canvasH &&
        !placed.some((o) => overlap({ ...b, x: b.x - air, w: b.w + air * 2 }, o)) &&
        !struckByMark(b);
      // Nor on its own marker: level with its point, that is anywhere over it; above or below it, only the marker itself.
      const clear = (b: Box) => open(b) && !(b.x < markX + MARK_R && b.x + b.w > markX - MARK_R);
      const offMark = (b: Box) => open(b) && !overlap(b, markBox(markX, home));
      const overOrUnder = (xs: number[], fits: (b: Box) => boolean) =>
        clearOfItsLine(home, xs, pitch, (b) => b.x >= plotLeft - 1 && offMark(b) && !fixedAt?.(b) && fits(b));
      let box = home;
      const move = (to: Box) => {
        box = to;
        label.x = to.x;
        label.w = ink + 4;
        label.align = "left";
        movedPointLabels.add(label);
      };
      const left = { ...home, x: markX - 4 - ink };
      // Where it hangs it may stand on text that will not move, and be dropped for that later: then it moves as if taken.
      const free = clear(home);
      if (free && !fixedAt?.(home)) {
        if (left.x >= plotLeft - 1 && struck(home) && clear(left) && !struck(left) && !fixedAt?.(left)) move(left);
      } else {
        const reach = fs * MAX_TRAVEL + placed.length * ink;
        // Its own point's other side first, then flush against what stands there, nearest its point first.
        const flush = placed
          .flatMap((o) => [o.x - gap - ink, o.x + o.w + gap])
          // Not on its own mark either.
          .filter((x) => x >= markX + MARK_R || x + ink <= markX - MARK_R)
          .sort((p, q) => Math.abs(p - markX) - Math.abs(q - markX));
        // Its own point's right side too, where it hung on the left.
        const spots = [left.x, markX + MARK_R + AIR, ...flush].filter(
          (x) => x >= plotLeft - 1 && Math.abs(x - homeX) <= reach + ink,
        );
        const level = spots.map((x) => ({ ...home, x })).filter(clear);
        const found = level.find((b) => !fixedAt?.(b)) ?? (free ? undefined : level[0]);
        if (found) move(found);
        else if (!free) {
          // No room level with its point: over it or under it, inside its own row.
          const xs = [markX - ink / 2, homeX, left.x, markX + MARK_R + AIR];
          const aside = overOrUnder(xs, (b) => !struck(b)) ?? overOrUnder(xs, () => true);
          if (aside) {
            label.y += aside.y - home.y;
            move(aside);
          } else dropped.add(label);
        }
      }
      if (dropped.has(label)) continue;
      if (struck(box)) {
        // Its line runs through it on both sides: a little higher or lower, inside its own row.
        const better = overOrUnder([box.x, homeX, left.x, Math.min(markX - ink / 2, canvasW - ink)], (b) => !struck(b));
        if (better) {
          label.y += better.y - home.y;
          move(better);
        }
      }
      placed.push(box);
    }
  }
  if (dropped.size) {
    let k = 0;
    for (const n of nodes) if (!dropped.has(n)) nodes[k++] = n;
    nodes.length = k;
  }
}

/** The clear gap kept between a column's number and a mark of the line. */
const MARK_GAP = 1.5;

/** What stands in one category of a combo: the lines' marks, numbers and stretches, and a waterfall's bars. */
interface ColumnRow {
  marks: Box[];
  numbers: TextNode[];
  lines: LineNode[];
  bars: Box[];
}

/**
 * A sideways waterfall's number with no clear place in its bar goes along the row to the nearest one beside it, a line
 * higher or lower in its row where the zero line or a line's stretch runs through every place level with it.
 */
function stepBesideBar(label: TextNode, here: ColumnRow, plot: Box, ink: string, onRule: (b: Box) => boolean): void {
  const home = tightBox(label);
  const taken = [...here.bars, ...here.marks, ...here.numbers.map(tightBox)];
  const pad = Math.max(MARK_GAP + AIR, label.fontSize * SPACE);
  const [bar] = here.bars;
  const rows = [0, -home.h, home.h]
    .map((dy) => home.y + dy)
    .filter((y) => y === home.y || (y >= bar.y && y + home.h <= bar.y + bar.h));
  const spots = taken
    .flatMap((o) => [o.x - pad - home.w, o.x + o.w + pad])
    .filter((x) => x >= plot.x && x + home.w <= plot.x + plot.w)
    .sort((a, b) => Math.abs(a - home.x) - Math.abs(b - home.x))
    .flatMap((x) => rows.map((y) => ({ ...home, x, y })))
    .filter((b) => !taken.some((o) => overlap(b, { ...o, x: o.x - MARK_GAP, w: o.w + 2 * MARK_GAP })));
  const spot = spots.find((b) => !onRule(b) && !here.lines.some((l) => lineMeetsBox(l, b))) ?? spots[0];
  if (!spot) return;
  label.x += spot.x - home.x;
  label.y += spot.y - home.y;
  label.color = ink;
}

/**
 * An upright waterfall's number the line runs through, and no place in its short bar: under the bar or over it, where
 * that is clear. One line's number over its mark in the bar then goes up over the bar, a short step and clear of the
 * line.
 */
function stepOffBar(label: TextNode, here: ColumnRow, plot: Box, ink: string, cut?: Cut): boolean {
  const home = tightBox(label);
  const [bar] = here.bars;
  const taken = [...here.marks, ...here.numbers.map(tightBox)];
  const under = bar.y + bar.h + MARK_GAP;
  const over = bar.y - MARK_GAP - home.h;
  // Past an axis break's cut, where one is given and the place would stand in it.
  const inIt = (top: number) => !!cut && top + home.h * 0.8 > cut.from && top + home.h * 0.2 < cut.to;
  const y = [inIt(under) ? cut!.to - home.h * 0.2 : under, inIt(over) ? cut!.from - home.h * 0.8 : over].find((top) => {
    const b = { ...home, y: top };
    if (top < plot.y || top + home.h > plot.y + plot.h) return false;
    return (
      !here.lines.some((l) => lineMeetsBox(l, b)) &&
      !taken.some((o) =>
        overlap(b, { x: o.x - MARK_GAP, y: o.y - MARK_GAP, w: o.w + 2 * MARK_GAP, h: o.h + 2 * MARK_GAP }),
      )
    );
  });
  if (y === undefined) return false;
  label.y += y - home.y;
  label.color = ink;
  const [number, ...more] = here.numbers;
  if (y < bar.y || !number || more.length) return true;
  const box = tightBox(number);
  const up = box.y + box.h + MARK_GAP - bar.y;
  const lifted = { ...box, y: box.y - up };
  if (up > 0 && up <= number.fontSize * 1.2 && lifted.y >= plot.y && !here.lines.some((l) => lineMeetsBox(l, lifted)))
    number.y -= up;
  return true;
}

/** What stands in each category of a combo, its columns' segments by name, and the numbers of the columns. */
function columnRows(nodes: readonly SceneNode[], sideways: boolean) {
  const byCategory = new Map<string, ColumnRow>();
  const segments = new Map<string, RectNode>();
  const columnLabels: TextNode[] = [];
  // The zero line and the rules that carry a waterfall's level: no number moves onto one.
  const rules: LineNode[] = [];
  // The last category each line has a mark at, which is where its next stretch starts.
  const reached = new Map<string, number>();
  const entry = (c: string) => {
    let e = byCategory.get(c);
    if (!e) byCategory.set(c, (e = { marks: [], numbers: [], lines: [], bars: [] }));
    return e;
  };
  for (const n of nodes) {
    const name = n.name ?? "";
    if (n.kind === "line") {
      if (/^(?:baseline$|connector-|(?:spacer|empty)-bridge-)/.test(name)) rules.push(n);
      // The stretch named for category c runs to c from the mark before it (further than c - 1 where a gap is
      // bridged), so it crosses every column between.
      const stretch = /^combo-line-(\d+)-(\d+)$/.exec(name);
      if (stretch) {
        const to = Number(stretch[2]);
        for (let c = Math.min(to - 1, reached.get(stretch[1]) ?? to - 1); c <= to; c++) entry(String(c)).lines.push(n);
      }
    } else if (n.kind === "rect") {
      const mark = /^combo-marker-(\d+)-(\d+)$/.exec(name);
      if (mark) {
        reached.set(mark[1], Number(mark[2]));
        entry(mark[2]).marks.push({ x: n.x, y: n.y, w: n.w, h: n.h });
      } else if (/^(seg-\d+-\d+|bar-\d+(-s\d+)?)$/.test(name)) {
        segments.set(name.slice(4), n);
        if (name[0] === "b") entry(name.split("-")[1]).bars.push(n);
      }
    } else if (n.kind === "text" && n.text) {
      const number = /^combo-label-\d+-(\d+)$/.exec(name);
      if (number) entry(number[1]).numbers.push(n);
      else if (/^label-\d+(-s?\d+)?$/.test(name)) columnLabels.push(n);
    }
  }
  cutToVisible(segments, sideways);
  return { byCategory, segments, columnLabels, rules };
}

/**
 * With `overlap`, the next bar of the cluster lies over this one, so a number may only stand on the part that shows (as
 * `segmentLabelNode` centres it). Cut along the category axis only: stacked segments start at the same place there and are
 * left whole, and bars below zero do not start at the same place along the value axis.
 */
function cutToVisible(segments: Map<string, Box>, sideways: boolean): void {
  const at = sideways ? "y" : "x";
  const size = sideways ? "h" : "w";
  // Latest drawn first, which is what lies on top, whatever Segment order made of the series.
  const next = new Map<string, Box>();
  for (const [key, box] of [...segments].reverse()) {
    const category = /^\d+-(\d+)$/.exec(key)?.[1];
    if (category === undefined) continue;
    const over = next.get(category);
    next.set(category, box);
    // Bars that only touch share an edge, to within the float error of adding widths.
    if (over && over[at] > box[at] && over[at] < box[at] + box[size] - 0.01)
      segments.set(key, { x: box.x, y: box.y, w: box.w, h: box.h, [size]: over[at] - box[at] });
  }
}

/** Move `label` along its segment to the nearest place `clear` accepts, to the left of `home` or else to its right. */
function alongSegment(label: TextNode, home: Box, seg: Box, clear: (b: Box) => boolean): boolean {
  for (let d = 1; d <= seg.w; d++)
    for (const x of [home.x - d, home.x + d])
      if (x >= seg.x && x + home.w <= seg.x + seg.w && clear({ ...home, x })) {
        label.x += x - home.x;
        return true;
      }
  return false;
}

/**
 * Down or up and along at once, inside its bar, under first since a line's number hangs over its point: a line that slants under a number leaves no room straight over it or
 * level with it. A bounded number of places, so a column as tall or wide as a large canvas is stepped through coarsely.
 */
function intoCorner(label: TextNode, home: Box, seg: Box, clear: (b: Box) => boolean): boolean {
  const down = Math.max(2, seg.h / 40);
  const along = Math.max(1, seg.w / 60);
  for (let d = down; d <= seg.h; d += down)
    for (const y of [home.y + d, home.y - d]) {
      if (y < seg.y || y + home.h > seg.y + seg.h) continue;
      for (let e = 0; e <= seg.w; e += along)
        for (const x of [home.x - e, home.x + e]) {
          if (x < seg.x || x + home.w > seg.x + seg.w || !clear({ ...home, x, y })) continue;
          label.x += x - home.x;
          label.y += y - home.y;
          return true;
        }
    }
  return false;
}

/**
 * Along its bar, the lines no longer asked about. Where that leaves the number on a line's number, which would then be
 * dropped, a corner of the bar is taken instead. False where there is no place along the bar.
 */
function alongKeepingNumbers(
  label: TextNode,
  along: () => boolean,
  corner: () => boolean,
  onNumber: () => boolean,
): boolean {
  const { x } = label;
  if (!along()) return false;
  if (!onNumber()) return true;
  const moved = label.x;
  label.x = x;
  if (!corner()) label.x = moved;
  return true;
}

/** Sideways, a column's number that a line's number stands on goes along its bar to the nearest place clear of it, the marks and the lines. False where there is none. */
function besideLineNumbers(label: TextNode, here: ColumnRow, seg: Box): boolean {
  const home = tightBox(label);
  const space = label.fontSize * SPACE;
  const numbers = here.numbers.map(tightBox);
  const taken = [...numbers, ...here.marks];
  // A shade under a space, which is where a spot beside a number stands.
  const air = space * 0.99;
  const spot = taken
    .flatMap((o) => [o.x + o.w + space, o.x - space - home.w])
    .sort((a, b) => Math.abs(a - home.x) - Math.abs(b - home.x))
    .map((x) => ({ ...home, x }))
    .find(
      (b) =>
        b.x >= seg.x &&
        b.x + b.w <= seg.x + seg.w &&
        !here.marks.some((o) => overlap(b, o)) &&
        !numbers.some((o) => overlap(b, { ...o, x: o.x - air, w: o.w + 2 * air })) &&
        !here.lines.some((l) => lineMeetsBox(l, b)),
    );
  if (spot) label.x += spot.x - home.x;
  return !!spot;
}

/**
 * A combo line's mark stands where its value puts it, which can be the middle of a column's own number, and the
 * line's stretch can run through one. That number slides along its segment, to the left of the mark or else to its
 * right, to the first place that is inside the segment and clear of every mark and every line number of its category.
 * Where neither side has room it moves up or down inside its segment to the nearest place clear of the marks, the
 * line's stretches and the line's numbers. A segment with no such place keeps it, except in a sideways waterfall,
 * where a number with no clear place in its bar goes beside it, inside `plot` and in `ink` (`stepBesideBar`), and an upright one,
 * where it goes under or over its bar (`stepOffBar`). Upright, a number that no mark crosses but a line's number
 * stands on moves inside its segment too, where there is room. Upright the line's number hangs above its mark and
 * sideways it stands to the right, so the left is the free side in both.
 */
export function clearSegmentLabelsOfMarks(
  nodes: SceneNode[],
  sideways: boolean,
  plot: Box,
  ink: string,
  /** Whether a number may take a corner of its bar (`intoCorner`): a combo asks both ways, see `column-combo.ts`. */
  corners: boolean,
): void {
  const { byCategory, segments, columnLabels, rules } = columnRows(nodes, sideways);
  if (!byCategory.size) return;
  // The cut in a broken axis hides what stands in it: a number moves within its segment, never into the cut.
  const cut = cutOf(nodes);
  const inCut = (b: Box) => !!cut && b.y + b.h * 0.8 > cut.from && b.y + b.h * 0.2 < cut.to;
  // The digits only: a box that ends on the zero line stands on it, unstruck, over it or beside it.
  const onRule = (b: Box) =>
    rules.some((l) => lineMeetsBox(l, { x: b.x + 1.5, w: b.w - 3, y: b.y + b.h * 0.2, h: b.h * 0.6 }));
  for (const label of columnLabels) {
    const key = label.name!.slice(6);
    // A waterfall's are named by the category first (`label-2`, `label-2-s0`), the others' by the series (`label-0-2`).
    const here = byCategory.get(/^\d+-\d+$/.test(key) ? key.slice(key.indexOf("-") + 1) : key.split("-")[0]);
    const seg = segments.get(key);
    if (!here || !seg) continue;
    const home = tightBox(label);
    const near = (b: Box, m: Box) =>
      overlap(b, { x: m.x - MARK_GAP, y: m.y - MARK_GAP, w: m.w + 2 * MARK_GAP, h: m.h + 2 * MARK_GAP });
    const struck = here.marks.filter((m) => near(home, m));
    const crossed = struck.length || here.lines.some((l) => lineMeetsBox(l, home));
    // Sideways a number that ends where this one begins reads as part of it, so it takes a space between them.
    const air = sideways ? label.fontSize * SPACE : 0;
    const touches = (o: Box) => overlap(home, { ...o, x: o.x - air, w: o.w + 2 * air });
    if (!crossed && !here.numbers.some((n) => touches(tightBox(n)))) continue;
    // The row with the rules among its lines: what a number moves to, not what moves it.
    const off = { ...here, lines: [...here.lines, ...rules] };
    if (!crossed && sideways && besideLineNumbers(label, off, seg)) continue;
    // Only a waterfall has air beside its bars: in the other kinds the next segment, or its number, is there.
    if (sideways && here.bars.length && (home.x < seg.x || home.x + home.w > seg.x + seg.w)) {
      stepBesideBar(label, here, plot, ink, onRule);
      continue;
    }
    // Sideways the line's number stands beside its mark and is kept off. Upright it hangs over the mark and climbs
    // away from what stands beside it afterwards, so it counts only through `apart`: a gap a space wide.
    const numbers = here.numbers.map(tightBox);
    const space = label.fontSize * SPACE;
    const meetsNumber = (b: Box, pad: number) =>
      numbers.some((o) => overlap(b, { ...o, x: o.x - pad, w: o.w + 2 * pad }));
    // Off the line's stretches where it can be, and where that leaves no side, beside the mark all the same.
    const slide = (offLines: boolean, apart: boolean): boolean => {
      const pad = apart ? space : air * 0.99;
      const clear = (b: Box) =>
        b.x >= seg.x &&
        b.x + b.w <= seg.x + seg.w &&
        !here.marks.some((m) => near(b, m)) &&
        !onRule(b) &&
        !(offLines && here.lines.some((l) => lineMeetsBox(l, b))) &&
        !((sideways || apart) && meetsNumber(b, pad));
      for (const m of struck) {
        const left = m.x - MARK_GAP - AIR - home.w;
        const right = m.x + m.w + MARK_GAP + AIR;
        const spot = [left, right].map((x) => ({ ...home, x })).find(clear);
        if (spot) {
          label.x += spot.x - home.x;
          return true;
        }
      }
      return false;
    };
    // Where neither side has room it moves up or down inside its segment. The line's own numbers count at every angle
    // here: the one over a mark is placed after this and keeps off the result.
    const nudge = (offLines: boolean, apart: boolean): boolean => {
      const free = (b: Box) =>
        b.y >= seg.y &&
        b.y + b.h <= seg.y + seg.h &&
        !inCut(b) &&
        !here.marks.some((m) => near(b, m)) &&
        !onRule(b) &&
        !(offLines && here.lines.some((l) => lineMeetsBox(l, b))) &&
        !meetsNumber(b, apart ? space : air * 0.99);
      let dy: number | undefined;
      for (let d = 1; d <= seg.h && dy === undefined; d++) dy = [-d, d].find((k) => free({ ...home, y: home.y + k }));
      if (dy === undefined) return false;
      label.y += dy;
      return true;
    };
    if (!crossed) {
      // Only on a line's number: that has no other place over its mark, and this one has its whole segment.
      if (!nudge(true, true)) nudge(true, false);
      continue;
    }
    // A number that only the line runs through has no mark to stand beside: any place along its bar will do.
    const met = (b: Box, pad = air * 0.99) =>
      here.marks.some((m) => near(b, m)) || here.lines.some((l) => lineMeetsBox(l, b)) || meetsNumber(b, pad);
    const sweep = (apart: boolean): boolean =>
      alongSegment(label, home, seg, (b) => !onRule(b) && !met(b, apart ? space : air * 0.99));
    // A sideways move leaves a number at its height, so one in the cut goes under or over its bar first, where that clears.
    if (!sideways && here.bars.length === 1 && inCut(home) && stepOffBar(label, off, plot, ink, cut)) continue;
    const corner = () => corners && intoCorner(label, home, seg, (b) => !inCut(b) && !onRule(b) && !met(b, space));
    const onNumber = () => !sideways && meetsNumber(tightBox(label), 0);
    if (
      ![true, false].some((apart) => slide(true, apart) || nudge(true, apart) || sweep(apart)) &&
      !(!sideways && here.bars.length === 1 && stepOffBar(label, off, plot, ink)) &&
      !alongKeepingNumbers(label, () => slide(false, false), corner, onNumber) &&
      !(struck.length && nudge(false, false)) &&
      !corner() &&
      sideways &&
      here.bars.length === 1
    )
      stepBesideBar(label, here, plot, ink, onRule);
  }
}
