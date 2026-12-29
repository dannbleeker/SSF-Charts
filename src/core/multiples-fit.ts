import type { SceneNode, TextNode } from "./scene";
import { textWidth } from "./scene";
import { maxOf, minOf } from "./agg";

/**
 * SMALL MULTIPLES: NOTHING IS DRAWN OUTSIDE THE CANVAS.
 *
 * Every panel is laid out as a chart of its own and then translated into its
 * cell, so a panel's chrome that reaches past its OWN frame by a few points
 * reaches past the canvas on the panels at the edge. A callout's box and tail,
 * a difference arrow's caption and a value line's label are placed relative to
 * the plot and are not bounded by the frame, which a standalone chart gets away
 * with because its frame is a slide and its margin is empty. At 120x80 with five
 * or more panels the same overshoot sat on the chart's edge, 0.5 to 8 points out.
 *
 * Bounded here, once, after the panels are composed: a group of nodes that
 * belong together (a callout's box, tail and text; a difference arrow's line,
 * head and caption) is moved as ONE so the callout still points where it did and
 * the arrow still spans what it spans; a lone line or rectangle is clipped to the
 * canvas, because moving a baseline is a different drawing. A chart that is
 * inside its canvas returns the very same array.
 */
export function keepInCanvas(nodes: SceneNode[], width: number, height: number): SceneNode[] {
  const groups = new Map<string, number[]>();
  nodes.forEach((n, i) => {
    const key = groupKey(n, i);
    const list = groups.get(key);
    if (list) list.push(i);
    else groups.set(key, [i]);
  });
  let out: (SceneNode | null)[] | null = null;
  for (const members of groups.values()) {
    const boxes = members.map((i) => boxOf(nodes[i])).filter((b): b is Box => b !== null);
    if (!boxes.length) continue;
    const u = union(boxes);
    if (u.x0 >= -TOL && u.y0 >= -TOL && u.x1 <= width + TOL && u.y1 <= height + TOL) continue;
    out ??= nodes.slice();
    if (members.length === 1) {
      out[members[0]] = clipOrShift(nodes[members[0]], u, width, height);
      continue;
    }
    const dx = shiftInto(u.x0, u.x1, width);
    const dy = shiftInto(u.y0, u.y1, height);
    for (const i of members) out[i] = shifted(nodes[i], dx, dy);
  }
  return out ? out.filter((n): n is SceneNode => n !== null) : nodes;
}

/** Overshoot under this is rounding, not a defect. */
const TOL = 0.01;

/** A lone label this far (points) past the head or foot is moved in, not dropped. */
const NUDGE_IN = 1;

interface Box {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

/** Nodes that are one drawing share a key; everything else is its own group. */
function groupKey(n: SceneNode, i: number): string {
  const name = n.name ?? "";
  const callout = /^(p\d+-)callout-(?:tail|box|text)-(\d+)$/.exec(name);
  if (callout) return `${callout[1]}callout-${callout[2]}`;
  const diff = /^(p\d+-)diff-/.exec(name);
  if (diff) return `${diff[1]}diff`;
  return `#${i}`;
}

/** The distance that brings [lo, hi] inside [0, size]; the near edge wins when it is wider than the canvas. */
function shiftInto(lo: number, hi: number, size: number): number {
  if (hi - lo >= size) return -lo;
  return lo < 0 ? -lo : hi > size ? size - hi : 0;
}

function union(boxes: Box[]): Box {
  return {
    x0: minOf(boxes.map((b) => b.x0)),
    y0: minOf(boxes.map((b) => b.y0)),
    x1: maxOf(boxes.map((b) => b.x1)),
    y1: maxOf(boxes.map((b) => b.y1)),
  };
}

/** Where a text's ink sits inside its box, as the overflow gate measures it. */
function textInk(t: TextNode): Box {
  const w = textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const base =
    t.valign === "top"
      ? t.y + t.fontSize
      : t.valign === "bottom"
        ? t.y + t.h - t.fontSize * 0.25
        : t.y + t.h / 2 + t.fontSize * 0.36;
  return { x0: x, y0: base - t.fontSize * 0.8, x1: x + w, y1: base + t.fontSize * 0.21 };
}

/** The extent of a node's ink, or null for a kind this pass leaves alone. */
function boxOf(n: SceneNode): Box | null {
  switch (n.kind) {
    case "text":
      return n.text.trim() ? textInk(n) : null;
    case "rect":
    case "chevron":
      return { x0: n.x, y0: n.y, x1: n.x + n.w, y1: n.y + n.h };
    case "line":
      return { x0: Math.min(n.x1, n.x2), y0: Math.min(n.y1, n.y2), x1: Math.max(n.x1, n.x2), y1: Math.max(n.y1, n.y2) };
    case "arrowhead": {
      const rad = (n.angle * Math.PI) / 180;
      const [cos, sin] = [Math.cos(rad), Math.sin(rad)];
      const vs = [
        [0, 0],
        [-1.8 * n.size, -0.7 * n.size],
        [-1.8 * n.size, 0.7 * n.size],
      ].map(([px, py]) => ({ x: n.x + px * cos - py * sin, y: n.y + px * sin + py * cos }));
      return union(vs.map((v) => ({ x0: v.x, y0: v.y, x1: v.x, y1: v.y })));
    }
    case "symbol":
      return { x0: n.cx - n.size, y0: n.cy - n.size, x1: n.cx + n.size, y1: n.cy + n.size };
    case "ellipse":
      return { x0: n.cx - n.rx, y0: n.cy - n.ry, x1: n.cx + n.rx, y1: n.cy + n.ry };
    default:
      return null;
  }
}

/** A copy of `n` moved by (dx, dy). */
export function shifted(n: SceneNode, dx: number, dy: number): SceneNode {
  const c = { ...n } as unknown as Record<string, unknown>;
  for (const k of ["x", "x1", "x2", "cx"]) if (typeof c[k] === "number") c[k] = (c[k] as number) + dx;
  for (const k of ["y", "y1", "y2", "cy"]) if (typeof c[k] === "number") c[k] = (c[k] as number) + dy;
  return c as unknown as SceneNode;
}

const clamp = (v: number, hi: number) => Math.max(0, Math.min(hi, v));

/** A lone line is clipped, a lone rectangle is cut back (and dropped when nothing is left), a lone label leaving at the foot or head is dropped; anything else moves. */
function clipOrShift(n: SceneNode, u: Box, width: number, height: number): SceneNode | null {
  if (n.kind === "line")
    return { ...n, x1: clamp(n.x1, width), x2: clamp(n.x2, width), y1: clamp(n.y1, height), y2: clamp(n.y2, height) };
  if (n.kind === "rect") {
    const x0 = clamp(n.x, width);
    const y0 = clamp(n.y, height);
    const w = clamp(n.x + n.w, width) - x0;
    const h = clamp(n.y + n.h, height) - y0;
    return w > 0 && h > 0 ? { ...n, x: x0, y: y0, w, h } : null;
  }
  // A lone LABEL that leaves the canvas at the foot or the head is left out, not
  // moved: its row of the panel is already taken by what it was placed beside, and
  // a move lands it on whatever is there. The bottom panels' value-axis ticks at
  // 120x90 and 160x120 were pulled up into the panel title above them, ten new
  // `p#-title / p#-value-axis` overlaps, for ticks that were not readable below the
  // canvas either. Sideways it still moves in: the frame clip after this pass
  // fits it to the width.
  // ... a point or less past the head or foot is the ink ESTIMATE's own error (it
  // is a width/em model, not a measurement): nudged in by what it overshoots, which
  // is too little to land on anything. Dropping it took whole rows of value labels
  // off a 432x152 chart with seven single-column panels for a 0.01 pt overshoot.
  if (n.kind === "text" && Math.max(-u.y0, u.y1 - height) <= NUDGE_IN && u.y1 - u.y0 <= height)
    return shifted(n, shiftInto(u.x0, u.x1, width), shiftInto(u.y0, u.y1, height));
  if (n.kind === "text" && (u.y0 < -TOL || u.y1 > height + TOL)) return null;
  return shifted(n, shiftInto(u.x0, u.x1, width), shiftInto(u.y0, u.y1, height));
}
