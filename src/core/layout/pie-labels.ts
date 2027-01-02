import type { ChartConfig, ChartStyle, Decorations } from "../types";
import {
  clipTextToFrame,
  cutName,
  extraLinesHeight,
  moreInkEm,
  polar,
  textWidth,
  type SceneNode,
  type TextNode,
} from "../scene";
import { clipToWidth } from "../elements";
import { authoredDecimals, resolveFormat, segmentLabel, shareDecimals } from "../format";
import { MIN_LABEL_FS, pointLabelLines } from "./frame";

/** A point held inside the chart's own box — for chrome that hangs off the ring. */
export function clampToFrame(p: { x: number; y: number }, cfg: ChartConfig): { x: number; y: number } {
  return { x: Math.min(Math.max(p.x, 0), cfg.width), y: Math.min(Math.max(p.y, 0), cfg.height) };
}

/**
 * A `valign: middle` label's INK, in multiples of its font size: 0.44 above the line through the middle of its box and
 * 0.57 below. A box is `fs * 1.5` tall, and two boxes overlapping says nothing about whether any ink does.
 */
const INK_UP = 0.44;
const INK_DOWN = 0.57;
/** How snugly a label shrunk to a gap fills it: just inside, as the sunburst's gap pass takes it. */
const SNUG = 0.95;

/**
 * The largest size a breakout name can be drawn at in the `room` beside the bar: `fs` where it already fits , otherwise the size at which it just does, as
 * `fitSliceLabel` measures it, continuous like the neighbour fit, and the floor where no size does.
 */
function fitToRoom(text: string, fs: number, room: number): number {
  const w = textWidth(text, fs);
  if (w <= room) return fs;
  let f = (fs * room) / w;
  while (f > MIN_LABEL_FS && textWidth(text, f) > room) f *= 0.999;
  return Math.max(f, MIN_LABEL_FS);
}

/**
 * The size each label beside the breakout bar is drawn at, in `breakout` order (top segment first). `null` drops it.
 * Each segment's middle is worked out with the bar's own arithmetic, so the centres judged here are the centres drawn.
 *
 * Nothing moves: these labels have no leader line, so a name sits beside its segment and nowhere else, and spreading
 * names apart would set one beside its neighbour's segment. Instead SHRINK, THEN DROP: a pair whose ink meets is shrunk
 * to the gap between their centres, and where even the floor cannot fit that gap ONE goes, the smaller share's (ties to
 * the lower), so the survivor keeps its room. The segment itself is always drawn.
 *
 * Each name is also fitted to the width beside the bar (`room`), after the neighbour check. Only names that are drawn
 * take part: one that cannot show even a letter and an ellipsis at `fs` is emptied by the frame clip, and stays at
 * `fs`, because shrinking it would invent a stub the clip lets through.
 */
export function breakoutLabelSizes(
  segs: { v: number; text: string }[],
  top: number,
  barH: number,
  total: number,
  fs: number,
  room: number,
): (number | null)[] {
  const values = segs.map((s) => s.v);
  const size: (number | null)[] = values.map(() => fs);
  // The largest size each name can be drawn at in the room beside the bar.
  const fit: number[] = values.map(() => fs);
  // The labels still standing, in bar order: each new one is checked against
  // the last of them, and checked again against the one before if that goes.
  const kept: { j: number; cy: number }[] = [];
  let y = top;
  values.forEach((v, j) => {
    const h = (v / total) * barH;
    const cy = y + h / 2;
    y += h;
    if (!clipToWidth(segs[j].text, fs, room)) return;
    fit[j] = fitToRoom(segs[j].text, fs, room);
    while (kept.length) {
      const prev = kept[kept.length - 1];
      const gap = cy - prev.cy;
      const upper = size[prev.j] as number;
      const lower = size[j] as number;
      // The upper label's ink hangs INK_DOWN below its centre, the lower one's
      // rises INK_UP above its own: clear when the two fit in the gap.
      // Each by all its lines.
      const [down, up] = [INK_DOWN + moreInkEm(segs[prev.j].text), INK_UP + moreInkEm(segs[j].text)];
      if (upper * down + lower * up <= gap) break;
      const fit = (gap / (down + up)) * SNUG;
      if (fit >= MIN_LABEL_FS) {
        size[prev.j] = Math.min(upper, fit);
        size[j] = Math.min(lower, fit);
        break;
      }
      if (values[prev.j] >= v) {
        size[j] = null;
        break;
      }
      // The one above is the smaller share and goes; this label is then judged
      // against whatever stands above THAT.
      size[prev.j] = null;
      kept.pop();
    }
    if (size[j] !== null) kept.push({ j, cy });
  });
  return size.map((sz, j) => (sz === null ? sz : Math.min(sz, fit[j])));
}

/** A ring label as drawn, with what it takes to draw it again smaller. */
export interface RingLabel {
  node: TextNode;
  /** The whole label, before it was clipped to `room`. */
  text: string;
  /** Inside its slice (centred on `px`, no leader) rather than outside it. */
  inside: boolean;
  rightHalf: boolean;
  /** The point on the ring it runs away from (or is centred on), and the middle of its box. */
  px: number;
  cy: number;
  room: number;
  /** The slice's value: of two labels that cannot both stay, the smaller share's goes. */
  v: number;
  /** The label at size `f` in `room`, with the NAME cut and its number kept; the plain clip where this is not set. */
  clip?: (f: number, room: number) => string;
  /** Moved along its side off its slice's height, to make room: it reads as one group with its neighbours. */
  moved?: boolean;
}

/**
 * A text node's ink as the frame clip will leave it, or `null` when the clip
 * empties it — such a label is not drawn, so it is in nobody's way.
 */
function drawnInk(node: TextNode, width: number) {
  const t = clipTextToFrame([{ ...node }], width)[0];
  if (!t) return null;
  const w = textWidth(t.text, t.fontSize);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const [mid, more] = [t.y + t.h / 2, moreInkEm(t.text)];
  return { x0: x, x1: x + w, y0: mid - t.fontSize * (INK_UP + more), y1: mid + t.fontSize * (INK_DOWN + more) };
}

/** Whether two labels' drawn ink meets, in both directions. */
function inkMeets(a: TextNode, b: TextNode, width: number): boolean {
  const p = drawnInk(a, width);
  const q = drawnInk(b, width);
  if (!p || !q) return false;
  return Math.min(p.x1, q.x1) > Math.max(p.x0, q.x0) && Math.min(p.y1, q.y1) > Math.max(p.y0, q.y0);
}

/**
 * Every label checked against its neighbours where it is drawn, and the scene
 * without the ones that had to go: the outside labels (`clearDrawnRingLabels`)
 * and the inside ones (`clearInsideLabels`).
 */
export function clearDrawnLabels(nodes: SceneNode[], labels: RingLabel[], width: number): SceneNode[] {
  const kept = clearInsideLabels(
    nodes,
    labels.filter((l) => l.inside),
    width,
  );
  return clearDrawnRingLabels(
    kept,
    labels.filter((l) => !l.inside),
    width,
  );
}

/**
 * A ring label drawn again at font size `f`: re-clipped to its room — a smaller
 * font fits more of the name into the same room — and placed from the point it
 * hangs off, `left` giving the box's x for its new width.
 */
function redrawRingLabel(l: RingLabel, f: number, left: (w: number) => number): void {
  const text = l.clip ? l.clip(f, l.room) : clipToWidth(l.text, f, l.room);
  const w = textWidth(text, f) + 4;
  Object.assign(l.node, { x: left(w), y: l.cy - f * 0.75, w, h: f * 1.5, text, fontSize: f });
}

/**
 * The one loop both clearing passes run: every pair of labels whose ink meets
 * is handed to `settle`, and where that cannot shrink them apart the smaller
 * share's label goes. Passes repeat until nothing meets, because a label that
 * was cleared against one neighbour can still meet another.
 *
 * `settle` answers true when it shrank the pair clear, false when it could not
 * (and has left both labels as they were).
 */
function settleMeetingPairs(
  labels: RingLabel[],
  meet: (a: RingLabel, b: RingLabel) => boolean,
  settle: (a: RingLabel, b: RingLabel) => boolean,
): Set<RingLabel> {
  const gone = new Set<RingLabel>();
  for (let changed = true; changed;) {
    changed = false;
    for (let i = 0; i < labels.length; i++)
      for (let j = i + 1; j < labels.length; j++) {
        const [a, b] = [labels[i], labels[j]];
        if (gone.has(a) || gone.has(b) || !meet(a, b)) continue;
        changed = true;
        if (!settle(a, b)) gone.add(a.v < b.v ? a : b);
      }
  }
  return gone;
}

/**
 * Inside labels checked against each other, and the scene without the ones that had to go. Each inside label is
 * fitted to the chord of its own slice and to nothing beside it, so on a small frame, where the shared size has reached
 * the floor, two names can meet.
 *
 * SHRINK, THEN DROP, nothing moves: the pair is drawn smaller half a point at a time (re-clipped to its chord at each
 * size) until their ink clears, and where even the floor will not do it the smaller share's label goes and the other
 * returns to the size it had. Measured through the frame clip: a label it empties takes no part.
 */
function clearInsideLabels(nodes: SceneNode[], labels: RingLabel[], width: number): SceneNode[] {
  const gone = settleMeetingPairs(
    labels,
    (a, b) => inkMeets(a.node, b.node, width),
    (a, b) => {
      const before = [{ ...a.node }, { ...b.node }];
      let cleared = false;
      for (let f = Math.min(a.node.fontSize, b.node.fontSize) - 0.5; f >= MIN_LABEL_FS && !cleared; f -= 0.5) {
        for (const l of [a, b]) if (l.node.fontSize > f) redrawRingLabel(l, f, (w) => l.px - w / 2);
        cleared = !inkMeets(a.node, b.node, width);
      }
      if (cleared) return true;
      Object.assign(a.node, before[0]);
      Object.assign(b.node, before[1]);
      return false;
    },
  );
  if (!gone.size) return nodes;
  const names = new Set([...gone].map((l) => l.node.name));
  return nodes.filter((n) => !names.has(n.name));
}

/**
 * A label that was moved to make room reads as one group with the labels beside
 * it down its side, so they are drawn at one size: the smaller of the two, made
 * so one pair at a time until nothing beside a moved label differs. Shrinking
 * only takes ink away, so what cleared stays clear.
 */
function unifyMovedCrowds(labels: RingLabel[]): void {
  for (const rightHalf of [true, false]) {
    const side = labels.filter((l) => l.rightHalf === rightHalf).sort((a, b) => a.cy - b.cy);
    for (let changed = true; changed;) {
      changed = false;
      for (let k = 1; k < side.length; k++) {
        const [a, b] = [side[k - 1], side[k]];
        if (!(a.moved || b.moved) || Math.abs(a.node.fontSize - b.node.fontSize) < 0.01) continue;
        const f = Math.min(a.node.fontSize, b.node.fontSize);
        for (const l of [a, b]) if (l.node.fontSize > f) redrawRingLabel(l, f, (w) => (l.rightHalf ? l.px : l.px - w));
        changed = true;
      }
    }
  }
}

/**
 * The last name of one side of a ring and the first of the other meet at 12 and 6 o'clock, and each side is spaced without a look at
 * the other: "Benelux 0.5%EMEA 4%" read as one. Two that touch are moved apart by a space, each its half, where the canvas has it.
 */
export function airAcrossMiddle(labels: { node: TextNode; rightHalf: boolean }[], width: number): void {
  const inks = labels.flatMap(({ node, rightHalf }) => {
    const ink = drawnInk(node, width);
    return ink ? [{ ...ink, node, rightHalf }] : [];
  });
  const right = inks.filter((l) => l.rightHalf);
  for (const a of inks.filter((l) => !l.rightHalf))
    for (const b of right) {
      const short = Math.min(a.node.fontSize, b.node.fontSize) * 0.6 - (b.x0 - a.x1);
      if (short <= 0 || a.y0 >= b.y1 || b.y0 >= a.y1) continue;
      a.node.x -= Math.max(0, Math.min(short / 2, a.x0));
      b.node.x += Math.max(0, Math.min(short / 2, width - b.x1));
    }
}

/**
 * Every outside label checked against its neighbours WHERE IT IS DRAWN, and the scene without the ones that had to go.
 *
 * `outsideFs` budgets each label from an anchor on the full radius round the un-moved centre, but an exploded slice
 * and its label are pushed out along the slice's midline, so labels the budget judged clear can meet. Measured on the
 * drawn INK and in both directions: at different radii two labels on the same side can sit level and still be a
 * label's width apart. Only a pair whose ink meets is touched.
 *
 * SHRINK, THEN DROP, nothing moves: the pair is shrunk to the height between their centres, and where that is below
 * the floor ONE goes, the smaller share's, and its leader (`leader-` with the label's own suffix) with it. Shrinking
 * only takes ink away, so the passes end; a re-clip at the smaller size can show more letters, which is why a pair is
 * checked again.
 *
 * A leader needs its label: the frame clip runs after the layout and empties an outside label that has no room, so
 * each label it empties has its leader taken here and the label itself is left for the clip. Every label is measured
 * through that clip (`drawnInk`), because its room has a floor of `fs` and on a narrow chart a label can run past the
 * frame.
 */
function clearDrawnRingLabels(nodes: SceneNode[], labels: RingLabel[], width: number): SceneNode[] {
  const gone = settleMeetingPairs(
    labels,
    (a, b) => a.rightHalf === b.rightHalf && inkMeets(a.node, b.node, width),
    (a, b) => {
      const more = moreInkEm(a.node.text) + moreInkEm(b.node.text);
      const fit = (Math.abs(a.cy - b.cy) / (INK_UP + INK_DOWN + more)) * SNUG;
      if (fit < MIN_LABEL_FS) return false;
      for (const l of [a, b]) {
        if (l.node.fontSize <= fit) continue;
        // Re-anchored from the ring point, because a right-aligned box's x is `px - w`.
        redrawRingLabel(l, fit, (w) => (l.rightHalf ? l.px : l.px - w));
      }
      return true;
    },
  );
  const standing = labels.filter((l) => !gone.has(l));
  unifyMovedCrowds(standing);
  airAcrossMiddle(standing, width);
  // A label the frame clip empties is dropped by it later, so its leader goes now.
  const emptied = labels.filter((l) => !gone.has(l) && !drawnInk(l.node, width));
  if (!gone.size && !emptied.length) return nodes;
  const leaderOf = (l: RingLabel) => l.node.name?.replace(/^label-/, "leader-");
  const names = new Set([...gone].flatMap((l) => [l.node.name, leaderOf(l)]).concat(emptied.map(leaderOf)));
  return nodes.filter((n) => !names.has(n.name));
}

/** Whether an angle (degrees clockwise from 12 o'clock) points into the right half of the chart. */
export const isRightHalf = (angle: number): boolean => ((angle % 360) + 360) % 360 < 180;

/** Where one slice's label hangs: its y, which side of the chart it is on, and its angular span. */
export interface LabelAnchor {
  y: number;
  right: boolean;
  span: number;
}

/**
 * The anchor of every slice's label on a circle of `radius` round (`cx`, `cy`),
 * the slices running clockwise from `start` and sharing `sweep` degrees by value.
 */
export function ringAnchors(
  values: number[],
  denom: number,
  sweep: number,
  start: number,
  cx: number,
  cy: number,
  radius: number,
): LabelAnchor[] {
  let a = start;
  return values.map((v) => {
    const span = (v / denom) * sweep;
    const mid = a + span / 2;
    a += span;
    return { y: polar(cx, cy, radius, mid).y, right: isRightHalf(mid), span };
  });
}

/**
 * How big each label may be, given the nearest one on its own side. `null`
 * drops it: below the floor, or a slice with no span to label.
 *
 * SHRINK, THEN DROP, and nothing moves — so no name can end up beside the wrong
 * wedge with its leader pointing at it. Compared on the SAME SIDE only, because
 * the two halves are separated by the whole ring and never collide however close
 * their anchors sit in y. `boxRatio` is the label box's height as a multiple of
 * its font: the pie's outside labels draw 1.25 tall and the gauge's 1.5, and a
 * divisor copied from the other rule leaves the pairs it was supposed to
 * separate touching by the difference.
 */
export function neighbourBudget(anchors: LabelAnchor[], base: number, boxRatio: number): (number | null)[] {
  return restoreLargest(anchors, ownGapBudget(anchors, base, boxRatio), boxRatio, base);
}

/** Each label's size from the gap to its nearest neighbour alone: what `neighbourBudget` starts from, a crowd's labels dropped both. */
export function ownGapBudget(anchors: LabelAnchor[], base: number, boxRatio: number): (number | null)[] {
  return anchors.map((me, i) => {
    if (me.span <= 0) return null;
    let gap = Infinity;
    for (let j = 0; j < anchors.length; j++) {
      if (j === i || anchors[j].span <= 0 || anchors[j].right !== me.right) continue;
      gap = Math.min(gap, Math.abs(anchors[j].y - me.y));
    }
    // A lone label on its side has no neighbour to yield to.
    const size = gap === Infinity ? base : Math.min(base, gap / boxRatio);
    return size >= MIN_LABEL_FS ? size : null;
  });
}

/**
 * THE LARGEST SHARE KEEPS ITS NAME. The per-label rule above judges each label against its nearest neighbour, so a
 * colliding pair can both fall under the floor and both go. Here the dropped labels are taken again from the largest
 * share down: one comes back, sized to the gap to the nearest label that stands, when that is the floor or more. The
 * labels the first pass kept keep their size. Nothing moves.
 */
function restoreLargest(
  anchors: LabelAnchor[],
  budget: (number | null)[],
  boxRatio: number,
  base: number,
): (number | null)[] {
  const out = budget.slice();
  const order = anchors
    .map((_, i) => i)
    .filter((i) => out[i] === null && anchors[i].span > 0)
    .sort((a, b) => anchors[b].span - anchors[a].span || a - b);
  for (const i of order) {
    // The first pass's own rule, over the labels that stand.
    let size = base;
    anchors.forEach((o, j) => {
      if (j === i || out[j] === null || o.right !== anchors[i].right) return;
      size = Math.min(size, Math.abs(o.y - anchors[i].y) / boxRatio);
    });
    if (size >= MIN_LABEL_FS) out[i] = size;
  }
  return out;
}

/**
 * A leader line from `r0` to `r1` out along `angle`, both ends held inside the chart: a shorter leader still points,
 * where a longer one would leave a line on the slide beside the chart.
 */
export function leaderNode(
  cfg: ChartConfig,
  style: ChartStyle,
  cx: number,
  cy: number,
  r0: number,
  r1: number,
  angle: number,
  name: string,
): SceneNode {
  const a = clampToFrame(polar(cx, cy, r0, angle), cfg);
  const b = clampToFrame(polar(cx, cy, r1, angle), cfg);
  return { kind: "line", x1: a.x, y1: a.y, x2: b.x, y2: b.y, stroke: style.mutedText, strokeWidth: 0.75, name };
}

/**
 * A slice label that fits `room` at size `lf`: the whole label, or with the NAME cut short (to the ellipsis alone if
 * need be) so that the number after it stays. The empty string where not even that fits, so that no label is drawn
 * rather than one without its number. A label with no number in it is cut at its end. `textOf` spells the label for
 * a name.
 */
export function fitSliceLabel(
  decor: Decorations,
  name: string,
  textOf: (name: string) => string,
  lf: number,
  room: number,
): string {
  const full = textOf(name);
  if (textWidth(full, lf) <= room) return full;
  const content = decor.labelContent ?? ["category", "percent"];
  if (!content.some((k) => k !== "category" && k !== "series") || !content.includes("category"))
    return clipToWidth(full, lf, room);
  const cut = (keep: number) => textOf(cutName(name, keep));
  let lo = -1;
  for (let hi = name.length - 1; lo < hi;) {
    const mid = Math.ceil((lo + hi) / 2);
    if (textWidth(cut(mid), lf) <= room) lo = mid;
    else hi = mid - 1;
  }
  return lo >= 0 ? cut(lo) : "";
}

/** The label a slice gets — the same for the ring, the gauge and the breakout bar, so the fit measures the text that is drawn. */
export function sliceLabeller(
  cfg: ChartConfig,
  decor: Decorations,
  fmt: ReturnType<typeof resolveFormat>,
  denom: number,
): (v: number, category: string) => string {
  return (v, category) =>
    segmentLabel(decor.labelContent ?? ["category", "percent"], {
      value: v,
      fraction: v / denom,
      series: cfg.data.series[0]?.name ?? "",
      category,
      fmt,
      percentDecimals: shareDecimals(v / denom, authoredDecimals(cfg.numberFormat)),
    });
}

/**
 * How much taller than one line a slice's label stands, in its own font sizes: a category or series name with a line
 * break takes its lines wherever the label writes it. The band beside the ring and the room between two labels pay for it.
 */
export function sliceLabelMoreEm(cfg: ChartConfig, decor: Decorations): number {
  if (!decor.segmentLabels) return 0;
  const parts = decor.labelContent ?? ["category", "percent"];
  const names = [cfg.data.series[0]?.name ?? ""];
  return extraLinesHeight(pointLabelLines({ labelContent: parts }, names, cfg.data.categories), 1);
}
