import { BOLD_INK, type SceneNode, type TextNode } from "./scene";
import { maxOf, minOf, pushAll } from "./agg";
import { BoxHash, gridCellRobust } from "./grid";
import { overlaps, segmentHitsBox, tightBox, type Box, COLUMN_TOTAL } from "./collide";
import { dataMarks, paint } from "./band-labels";
import { BREAK_SKEW } from "./layout/frame";

/** The bold allowance of a crowded chart, where no place is clear at `BOLD_INK`. */
const TIGHT_INK = 1.1;

/** The air kept between the caption and what it stands beside, in points. */
const AIR = 2;

/** Whether the difference arrow or its caption, where the passes left them, stand on another text. */
export function differenceHitsText(nodes: readonly SceneNode[]): boolean {
  const texts = nodes.flatMap((n) => (n.kind === "text" && n.text && n.name !== "diff-label" ? [tightBox(n)] : []));
  return nodes.some((n) => {
    if (n.kind === "text" && n.name === "diff-label") {
      const own = tightBox(n);
      return texts.some((t) => overlaps({ ...own, w: own.w * TIGHT_INK }, t));
    }
    return n.kind === "line" && n.name === "diff-line" && texts.some((t) => segmentHitsBox(n.x1, n.y1, n.x2, n.y2, t));
  });
}

/** The row of the category names under or over a chart of columns, right across it: a caption between two names reads as one of them. */
function nameRow(texts: { box: Box; node: TextNode }[], width: number): Box | undefined {
  const boxes = texts.filter((t) => /^category-\d+$/.test(t.node.name ?? "")).map((t) => t.box);
  if (!boxes.length) return undefined;
  const y = minOf(boxes.map((b) => b.y));
  return { x: 0, y, w: width, h: maxOf(boxes.map((b) => b.y + b.h)) - y };
}

/**
 * A place over a number of the second axis, which is then left out: the numbers around it still give the scale, and
 * nothing else says the change.
 */
function overTick(
  nodes: SceneNode[],
  ticks: ReadonlyMap<Box, SceneNode>,
  at: readonly { x: number; y: number }[],
  size: { w: number; h: number; bold: number },
  struck: (box: Box, offNames: boolean, overTicks: boolean) => boolean,
): { x: number; y: number } | undefined {
  const { w, h, bold } = size;
  const spot = at.find((p) => !struck({ x: p.x, y: p.y, w, h }, true, true));
  if (spot)
    for (const [box, node] of ticks)
      if (overlaps({ x: spot.x, y: spot.y, w: w * bold, h }, box)) nodes.splice(nodes.indexOf(node), 1);
  return spot;
}

/**
 * Where a caption with no arrow may go: it is the later column's, so it stays in that column's span (its total's box is
 * the span), above the column first, then beside its total, then below.
 */
function columnSpots(texts: readonly { box: Box; node: TextNode }[], own: Box): { x: number; y: number }[] {
  const { w, h } = own;
  const at: { x: number; y: number }[] = [];
  const total = texts.find(
    (t) => COLUMN_TOTAL.test(t.node.name ?? "") && t.box.x <= own.x + w / 2 && own.x + w / 2 <= t.box.x + t.box.w,
  );
  const [s0, s1] = total ? [total.box.x, total.box.x + total.box.w] : [own.x, own.x + w];
  for (let d = h / 4; d <= own.y; d += h / 4) at.push({ x: own.x, y: own.y - d });
  for (let dx = 3; own.x + dx + w <= s1 || own.x - dx >= s0; dx += 3) {
    if (own.x + dx + w <= s1) at.push({ x: own.x + dx, y: own.y });
    if (own.x - dx >= s0) at.push({ x: own.x - dx, y: own.y });
  }
  for (let d = h / 4; d <= h * 3; d += h / 4) at.push({ x: own.x, y: own.y + d });
  return at;
}

/**
 * The difference arrow's caption reads to the right of the arrow, and the column or candle after the arrow's is
 * often right there. It takes the first place clear of the data, the other text, the callouts' lines, the axis and the row of the names, the cut of a broken axis and its own level lines: right of the
 * arrow at each height along it, left of it, then past its head and past its tail. On a combo with a second axis it
 * may then take the place of one of that axis's numbers. Where none is clear it stays where the layout put it, and a caption that is clear already does not move. Its bold ink is allowed `BOLD_INK` times its
 * estimate; on a crowded chart with no such place it tries again with a tenth.
 */
export function settleDifferenceCaption(nodes: SceneNode[], width: number, height: number, bold = BOLD_INK): void {
  const cap = nodes.find((n): n is TextNode => n.kind === "text" && n.name === "diff-label");
  if (!cap || !cap.text) return;
  const own = tightBox(cap);
  const line = nodes.find((n) => n.kind === "line" && n.name === "diff-line");
  const head = nodes.find((n) => n.kind === "arrowhead" && n.name === "diff-head");

  const texts: { box: Box; node: TextNode }[] = [];
  for (const n of nodes) if (n.kind === "text" && n.text && n !== cap) texts.push({ box: tightBox(n), node: n });
  const standing = new BoxHash<Box>(gridCellRobust(texts.map((t) => t.box)));
  for (const t of texts) standing.insert(t.box, t.box);
  const ticks = new Map(texts.filter((t) => t.node.name === "secondary-axis").map((t) => [t.box, t.node]));
  const marks = dataMarks(nodes);
  const covering = new BoxHash<(typeof marks)[number]>(gridCellRobust(marks.map((m) => m.box)));
  for (const m of marks) covering.insert(m.box, m);
  // Its own arrow is no obstacle: the caption stands three points beside it, as the layout puts it.
  // Nor is the growth arrow, which is placed later and passes over this caption.
  const arrows = nodes.filter((n) => n.kind === "line" && /^(?:callout-tail-\d+|baseline)$/.test(n.name ?? ""));
  const heads = nodes.filter((n) => n.kind === "arrowhead" && n !== head);
  // The dashed level lines, up to the arrow: the 4pt stub past it is where the caption's own side begins.
  const levels = nodes.filter((n) => n.kind === "line" && /^diff-level(-to)?$/.test(n.name ?? ""));
  const levelEnd = line?.kind === "line" ? line.x1 : Infinity;
  const band = nodes.find((n) => n.kind === "rect" && n.name === "axis-break");
  const cut = band?.kind === "rect" ? { ...band, y: band.y - BREAK_SKEW, h: band.h + 2 * BREAK_SKEW } : undefined;

  const base = nodes.find((n) => n.name === "baseline");
  const axis = base?.kind === "line" && base.y1 === base.y2 ? base : undefined;
  const names = axis && nameRow(texts, width);

  const struck = (box: Box, offNames = true, overTicks = false) => {
    // The ink is wider than the estimate: it must clear the data and the text too, and what is past the edge is cut off.
    const b = { ...box, w: box.w * bold };
    if (b.x < 0 || b.y < 0 || b.x + b.w > width || b.y + b.h > height) return true;
    const pad = { x: b.x - AIR, y: b.y - AIR, w: b.w + 2 * AIR, h: b.h + 2 * AIR };
    if (standing.some(pad, (o) => !(overTicks && ticks.has(o)) && overlaps(pad, o))) return true;
    if (cut && overlaps(pad, cut)) return true;
    if (offNames && names && overlaps(b, names)) return true;
    const ink = paint(b);
    if (covering.some(ink, (m) => overlaps(ink, m.box) && m.hits(ink))) return true;
    if (arrows.some((l) => l.kind === "line" && segmentHitsBox(l.x1, l.y1, l.x2, l.y2, pad))) return true;
    if (levels.some((l) => l.kind === "line" && segmentHitsBox(l.x1, l.y1, Math.min(l.x2, levelEnd), l.y2, pad)))
      return true;
    return heads.some(
      (h) =>
        h.kind === "arrowhead" && overlaps(pad, { x: h.x - h.size, y: h.y - h.size, w: 2 * h.size, h: 2 * h.size }),
    );
  };
  if (!struck(own)) return;

  // The arrow's x and its two ends; a caption standing alone (no value axis to measure against) is its own anchor.
  const ax = line?.kind === "line" ? line.x1 : own.x - 3;
  const cy = own.y + own.h / 2;
  const [tail, tip] = line?.kind === "line" ? [line.y1, line.y2] : [cy, cy];
  const up = head?.kind === "arrowhead" ? head.y < tail : true;
  const { w, h } = own;
  const lo = Math.min(tail, tip);
  const hi = Math.max(tail, tip);
  const at: { x: number; y: number }[] = [];
  // Among the names under the axis, by the arrow: for a chart with no other clear place.
  const last: { x: number; y: number }[] = [];
  if (line?.kind !== "line") {
    pushAll(at, columnSpots(texts, own));
  } else {
    const mid = (tail + tip) / 2;
    const step = h / 4;
    const reach = Math.max(0, (hi - lo - h) / 2);
    for (const dx of [3, -3 - w * bold])
      for (let d = 0; d <= reach + 1e-6; d += step)
        for (const side of d === 0 ? [0] : [-1, 1]) at.push({ x: ax + dx, y: mid + side * d - h / 2 });
    const past = (y: number, upward: boolean) => (upward ? y - h - AIR - 6 : y + AIR + 6);
    const beside = (y: number, to = at) => {
      for (const x of [ax - w / 2, ax - w + 4, Math.min(ax - 4, width - w * bold)]) to.push({ x, y });
    };
    for (const y of [past(tip, up), past(tail, !up)]) beside(y);
    if (axis) beside(axis.y1 + AIR + 0.5, last);
    // Then further past the head, beyond the numbers at the columns' ends, and then further past the tail.
    for (let d = h / 2; d <= h * 3; d += h / 2) beside(past(tip, up) + (up ? -d : d));
    for (let d = h / 2; d <= h * 3; d += h / 2) beside(past(tail, !up) + (up ? d : -d));
  }
  let spot = at.find((p) => !struck({ x: p.x, y: p.y, w, h }));
  // The row of the names is the last resort: between two names it is read with care, on a bar or a line it is not read at all.
  if (!spot && bold <= TIGHT_INK) spot = [...at, ...last].find((p) => !struck({ x: p.x, y: p.y, w, h }, false));
  // Nowhere is clear, and where it stands the cut strikes it: over the cut or under it, on its bar as it was.
  if (!spot && bold <= TIGHT_INK && cut && overlaps(own, cut)) {
    const beside = [cut.y - h - 0.5, cut.y + cut.h + 0.5]
      .sort((a, b) => Math.abs(a - own.y) - Math.abs(b - own.y))
      .map((y) => ({ x: own.x, y }));
    // Along the arrow; a short one that ends at the cut has the caption just past its end.
    const within = (past: number) =>
      beside.find((p) => {
        const b = { ...p, w, h };
        const onArrow = p.y >= lo - past && p.y + h <= hi + past;
        return onArrow && p.y >= 0 && p.y + h <= height && !standing.some(b, (o) => overlaps(b, o));
      });
    spot = within(0) ?? within(h + cut.h);
  }
  if (!spot && bold <= TIGHT_INK && standing.some(own, (o) => overlaps(own, o)))
    spot = overTick(nodes, ticks, [own, ...at], { w, h, bold }, struck);
  if (!spot) {
    // A crowded chart has no spot at the full allowance: the estimate and a tenth, which is what the caption always had.
    if (bold > TIGHT_INK) return settleDifferenceCaption(nodes, width, height, TIGHT_INK);
    // Standing alone and nowhere clear: left out rather than drawn on another number, but only when its ink really is on one.
    if (line?.kind !== "line" && standing.some(own, (o) => overlaps(own, o))) nodes.splice(nodes.indexOf(cap), 1);
    return;
  }
  cap.align = "left";
  cap.w = w + 2;
  cap.x = spot.x;
  cap.y = spot.y - (cap.h - h) / 2;
}
