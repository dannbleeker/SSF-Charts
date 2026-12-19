/**
 * Where the host puts the FIRST shape a scene node draws, for the node kinds whose first shape is not at the node's corner.
 *
 * Pure, and shared: `shape-draw.ts` draws a wedge from `wedgeFanFrame`, and
 * `parts-claims.ts` asks the same function where a chart's anchor is. A chart's
 * anchor is the first shape its first node draws (the parts tag lists the rest in
 * drawing order), and a rectangle's is its corner, a text box's is its corner,
 * and a pie wedge's is a rotated triangle at the wedge's first spoke. A scene
 * that starts with a wedge (an untitled pie, doughnut or sunburst) has no corner
 * to measure from, so the ownership proof of an identical parts list could never
 * be made for it and neither a chart nor its Ctrl+D copy could own the list.
 */
import { polar, wedgeFanChord, wedgeFanSteps } from "../core/geometry";
import type { PolygonNode, WedgeNode } from "../core/scene";

/** The unrotated frame of fan shape `i` of a wedge, drawn at (`dx`, `dy`), and the angle it points along. */
export function wedgeFanFrame(
  n: Pick<WedgeNode, "cx" | "cy" | "r" | "innerR" | "startAngle" | "endAngle">,
  i: number,
  dx = 0,
  dy = 0,
): { left: number; top: number; width: number; height: number; mid: number; annular: boolean } {
  const span = n.endAngle - n.startAngle;
  // Annular wedge (sunburst ring / gauge): a triangle can't leave a hole, so
  // the band from innerR to r is drawn as radial rectangles; solid slices keep
  // the triangle fan (which tapers to the centre).
  const annular = n.innerR > 0;
  const midR = annular ? (n.innerR + n.r) / 2 : n.r / 2;
  const bandH = annular ? n.r - n.innerR : n.r;
  const { step } = wedgeFanSteps(n.r, span);
  const mid = n.startAngle + step * (i + 0.5);
  // Width sized at the OUTER rim so adjacent shapes meet there and tile into a
  // solid arc — at midR they were half-width on a solid slice and rendered as
  // gapped spokes on the web host. See wedgeFanChord.
  const chord = wedgeFanChord(n.r, step);
  const center = polar(dx + n.cx, dy + n.cy, midR, mid);
  return { left: center.x - chord / 2, top: center.y - bandH / 2, width: chord, height: bandH, mid, annular };
}

/**
 * Where the first edge of a polygon is framed, as either of the two ways the
 * host draws it: the bounding box of the segment (a line shape, which a dashed,
 * axis-aligned or unrotatable edge is), or a thin rectangle centred on it and
 * then rotated (a plain diagonal). Which one is a fact about the host and the
 * stroke, not the scene, so a caller accepts either.
 */
export function polygonFirstEdgeCorners(n: Pick<PolygonNode, "points" | "strokeWidth">): [number, number][] {
  const pts = n.points;
  if (pts.length < 2) return [];
  const [a, b] = [pts[0], pts[1]];
  const len = Math.hypot(b.x - a.x, b.y - a.y);
  const weight = Math.max(0.5, n.strokeWidth ?? 1);
  return [
    [Math.min(a.x, b.x), Math.min(a.y, b.y)],
    [(a.x + b.x) / 2 - len / 2, (a.y + b.y) / 2 - weight / 2],
  ];
}
