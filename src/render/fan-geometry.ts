/**
 * Where the host puts the shapes of a wedge's fan.
 *
 * Pure, and shared with `shape-draw.ts`, which draws a wedge from `wedgeFanFrame`.
 * (`parts-claims.ts` once asked the same function where a chart's anchor is, to
 * prove ownership of an identical parts list from geometry; that proof is gone,
 * the parts name their chart instead, and this is only the drawing's.)
 */
import { polar, wedgeFanChord, wedgeFanSteps } from "../core/geometry";
import type { WedgeNode } from "../core/scene";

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
