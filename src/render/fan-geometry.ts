/**
 * Where the host puts the shapes of a node it draws in pieces: a wedge's fan, a polygon's edges.
 *
 * Pure, and shared with `shape-draw.ts`, which draws a wedge from `wedgeFanFrame`.
 * `pieceCorner` asks the same functions where a chart's anchor stands in its scene.
 */
import { polar, segmentShape, wedgeFanChord, wedgeFanSteps } from "../core/geometry";
import type { SceneNode, WedgeNode } from "../core/scene";
import { nodeCorner } from "../core/scene-diff";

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

/** Where the shape called `name` starts in the scene, when it is node `n` or one of the pieces `shape-draw.ts` draws it of; null when it is neither. */
export function pieceCorner(
  n: SceneNode,
  name: string | undefined,
  rotatable: boolean,
): { x: number; y: number } | null {
  if (!n.name || !name?.startsWith(n.name)) return null;
  const piece = name.slice(n.name.length);
  const k = Number(/^-[ef](\d+)$/.exec(piece)?.[1] ?? NaN);
  const at = (box: { left: number; top: number }) => ({ x: box.left, y: box.top });
  if (n.kind === "wedge") return Number.isInteger(k) ? at(wedgeFanFrame(n, k)) : null;
  if (n.kind === "polygon") {
    const [a, b] = [n.points[k], n.points[(k + 1) % n.points.length]];
    return a && b ? at(segmentShape(a.x, a.y, b.x, b.y, n.strokeWidth, undefined, rotatable)) : null;
  }
  if (piece) return null;
  if (n.kind === "line") return at(segmentShape(n.x1, n.y1, n.x2, n.y2, n.strokeWidth, n.dash, rotatable));
  const corner = nodeCorner(n);
  return corner && { x: corner[0], y: corner[1] };
}
