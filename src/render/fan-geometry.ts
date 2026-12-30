/**
 * Where the host puts the shapes of a node it draws in pieces: a wedge's fan, a polygon's edges.
 *
 * Pure, and shared with `shape-draw.ts`, which draws a wedge from `wedgeFanFrame`.
 * `pieceCorner` asks the same functions where a chart's anchor stands in its scene.
 */
import { polar, segmentShape, wedgeFanChord, wedgeFanSteps, wedgeUnderlays } from "../core/geometry";
import type { SceneNode, WedgeNode } from "../core/scene";
import { nodeCorner } from "../core/scene-diff";

/** The unrotated frame of fan shape `i` of a wedge, drawn at (`dx`, `dy`), and the angle (`mid`) it runs along. */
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
  const { steps, step } = wedgeFanSteps(n.r, span, n.innerR);
  const mid = n.startAngle + step * (i + 0.5);
  // Width sized at the OUTER rim so adjacent shapes meet there and tile into a
  // solid arc — at midR they were half-width on a solid slice and rendered as
  // gapped spokes on the web host. See wedgeFanChord.
  let width = wedgeFanChord(n.r, step);
  let height = bandH;
  let angle = mid;
  let center = polar(dx + n.cx, dy + n.cy, midR, mid);
  if (annular && (i === 0 || i === steps - 1)) {
    /**
     * A rectangle's sides are parallel, not radial: one sized for the outer rim and centred on its step stands past
     * the slice at the inner rim. The two end pieces lie with a side ON the slice's edge instead, and all they are
     * too wide by falls inside their own slice.
     */
    const rad = (span * Math.PI) / 180;
    width = Math.min(width, Math.max((n.r * rad) / 2 + 0.5, 2 * n.innerR * Math.sin(Math.min(rad, Math.PI) / 2)));
    // Its far outer corner stands past the rim, and its near one would fall short: split between them.
    const bulge = (n.r - Math.sqrt(Math.max(0, n.r * n.r - width * width))) / 2;
    height = bandH - bulge;
    angle = i === 0 ? n.startAngle : n.endAngle;
    const on = polar(dx + n.cx, dy + n.cy, midR - bulge / 2, angle);
    center = polar(on.x, on.y, width / 2, angle + (i === 0 ? 90 : -90));
  } else if (annular) {
    /**
     * A small hole leaves no room near the rim of the hole for a middle piece either. It starts where it fits; the
     * end pieces, which reach that far into the slice, cover what is under it.
     */
    const off = Math.min(90, step * (Math.min(i, steps - 1 - i) + 0.5));
    const fits = (width / 2 - 0.5) / Math.sin((off * Math.PI) / 180);
    const from = Math.min(n.r, Math.max(n.innerR, fits));
    height = n.r - from;
    center = polar(dx + n.cx, dy + n.cy, (from + n.r) / 2, mid);
  }
  return { left: center.x - width / 2, top: center.y - height / 2, width, height, mid: angle, annular };
}

/** The unrotated frame of underlay `k` of a solid wedge (`wedgeUnderlays`), drawn at (`dx`, `dy`), and the angle it runs along. */
export function wedgeUnderlayFrame(
  n: Pick<WedgeNode, "cx" | "cy" | "r" | "innerR" | "startAngle" | "endAngle">,
  k: number,
  dx = 0,
  dy = 0,
): { left: number; top: number; width: number; height: number; mid: number } {
  const { from, to } = wedgeUnderlays(n.r, n.endAngle - n.startAngle, n.innerR)[k] ?? { from: 0, to: 0 };
  const half = ((to - from) / 2) * (Math.PI / 180);
  const mid = n.startAngle + (from + to) / 2;
  const width = 2 * n.r * Math.sin(half);
  const height = n.r * Math.cos(half);
  const center = polar(dx + n.cx, dy + n.cy, height / 2, mid);
  return { left: center.x - width / 2, top: center.y - height / 2, width, height, mid };
}

/** Where the shape called `name` starts in the scene, when it is node `n` or one of the pieces `shape-draw.ts` draws it of; null when it is neither. */
export function pieceCorner(
  n: SceneNode,
  name: string | undefined,
  rotatable: boolean,
): { x: number; y: number } | null {
  if (!n.name || !name?.startsWith(n.name)) return null;
  const piece = name.slice(n.name.length);
  const [, part, number] = /^-([efu])(\d+)$/.exec(piece) ?? [];
  const k = Number(number ?? NaN);
  const at = (box: { left: number; top: number }) => ({ x: box.left, y: box.top });
  if (n.kind === "wedge")
    return Number.isInteger(k) ? at(part === "u" ? wedgeUnderlayFrame(n, k) : wedgeFanFrame(n, k)) : null;
  if (n.kind === "polygon") {
    const [a, b] = [n.points[k], n.points[(k + 1) % n.points.length]];
    return a && b ? at(segmentShape(a.x, a.y, b.x, b.y, n.strokeWidth, undefined, rotatable)) : null;
  }
  if (piece) return null;
  if (n.kind === "line") return at(segmentShape(n.x1, n.y1, n.x2, n.y2, n.strokeWidth, n.dash, rotatable));
  const corner = nodeCorner(n);
  return corner && { x: corner[0], y: corner[1] };
}
