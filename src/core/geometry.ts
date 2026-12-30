/**
 * Pure geometry shared by the three renderers (SVG, Office.js, PptxgenJS): no renderer, Office or scene imports, just
 * math on scene coordinates. Kept in one place so the renderers cannot drift apart. Angle convention matches the
 * scene graph: 0° = 12 o'clock, clockwise.
 */

/** Point on a circle for wedge geometry (0° = 12 o'clock, clockwise). */
export function polar(cx: number, cy: number, r: number, angleDeg: number): { x: number; y: number } {
  const a = ((angleDeg - 90) * Math.PI) / 180;
  return { x: cx + r * Math.cos(a), y: cy + r * Math.sin(a) };
}

/**
 * Whether the triangle an `ArrowheadNode` draws lands entirely inside a canvas. Uses the SVG renderer's vertices (tip
 * at (x, y), two corners `1.8 * size` back and `0.7 * size` to each side, rotated by `angle`). The PowerPoint sinks
 * draw a slightly broader preset in a `2 * size` box, so this is the reference shape, not the widest.
 */
export function arrowheadFits(
  x: number,
  y: number,
  size: number,
  angle: number,
  canvasW: number,
  canvasH: number,
): boolean {
  const rad = (angle * Math.PI) / 180;
  const c = Math.cos(rad);
  const s = Math.sin(rad);
  return [
    [0, 0],
    [-1.8 * size, -0.7 * size],
    [-1.8 * size, 0.7 * size],
  ].every(([px, py]) => {
    const vx = x + px * c - py * s;
    const vy = y + px * s + py * c;
    return vx >= 0 && vy >= 0 && vx <= canvasW && vy <= canvasH;
  });
}

/**
 * Placement of an arrowhead drawn as a rotated triangle whose tip must land on the scene point (x, y). Office.js and
 * PptxgenJS have no freeform tip anchor, so each drops a `size*2`-square triangle (tip at the box's top-centre) and
 * rotates it about the box centre. Returns the pre-offset box top-left {left, top}, the square side, and the rotation
 * in degrees; the caller adds its own frame offset and unit scale. `angle` is the ArrowheadNode angle (0 = east,
 * clockwise).
 */
export function arrowheadBox(
  x: number,
  y: number,
  size: number,
  angle: number,
): { left: number; top: number; size: number; rotation: number } {
  const s = size * 2;
  const rotation = (((angle + 90) % 360) + 360) % 360;
  const rad = (rotation * Math.PI) / 180;
  // Offset the box so the top-centre tip lands on (x, y) after rotating.
  const bx = x - (s / 2) * Math.sin(rad);
  const by = y + (s / 2) * Math.cos(rad);
  return { left: bx - s / 2, top: by - s / 2, size: s, rotation };
}

/** The frame a turned shape is written with. Add the frame origin to `left` and `top`. */
export interface ShapeFrame {
  left: number;
  top: number;
  width: number;
  height: number;
  /** Degrees; absent for a shape that is not turned. */
  rotation?: number;
}

/** The arrowhead's frame: `arrowheadBox` with the triangle's side as both extents. */
export function arrowheadFrame(x: number, y: number, size: number, angle: number): ShapeFrame {
  const box = arrowheadBox(x, y, size, angle);
  return { left: box.left, top: box.top, width: box.size, height: box.size, rotation: box.rotation };
}

/**
 * Which host shape a line segment becomes, and where it sits.
 *
 * - `connector`: `addLine`, for a segment with a side under half a point, and for a segment that runs down and to the
 *   right and is dashed or drawn on a host that cannot rotate. Its box is the segment's bounding box.
 * - `inverse`: the `lineInverse` preset, for such a segment that runs up and to the right.
 * - `bar`: a thin rectangle of the segment's length and weight, turned about its midpoint; the only class with a
 *   rotation.
 *
 * One function for drawing and for updating in place, so a segment cannot land anywhere a fresh draw would not. A
 * different `kind` is a different host shape that no property write converts: the planner refuses that edit and
 * redraws.
 */
export interface SegmentShape extends ShapeFrame {
  kind: "connector" | "inverse" | "bar";
}

export function segmentShape(
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  strokeWidth: number | undefined,
  dash: unknown,
  rotatable: boolean,
): SegmentShape {
  const w = Math.abs(x2 - x1);
  const h = Math.abs(y2 - y1);
  if (w < 0.5 || h < 0.5 || dashKind(dash) !== "none" || !rotatable) {
    const downRight = (x2 - x1) * (y2 - y1) > 0;
    return {
      kind: w < 0.5 || h < 0.5 || downRight ? "connector" : "inverse",
      left: Math.min(x1, x2),
      top: Math.min(y1, y2),
      width: Math.max(w, 0.5),
      height: Math.max(h, 0.5),
    };
  }
  const len = Math.hypot(x2 - x1, y2 - y1);
  const weight = Math.max(0.5, strokeWidth ?? 1);
  return {
    kind: "bar",
    left: (x1 + x2) / 2 - len / 2,
    top: (y1 + y2) / 2 - weight / 2,
    width: len,
    height: weight,
    rotation: (Math.atan2(y2 - y1, x2 - x1) * 180) / Math.PI,
  };
}

/**
 * Classify a stroke-dash array into the nearest native line style the PowerPoint renderers can name (their enums cannot
 * express an arbitrary array): a short on-segment roughly equal to its gap reads as `dot`, everything else as `dash`.
 *
 * `none` means a dash array with no positive finite length (`[]`, `[0, 0]`, `[NaN]`), or with a negative one: SVG
 * draws those solid, so the sinks must too. Takes `unknown` because a library caller reaches it with whatever their
 * JSON held.
 */
export function dashKind(dash: unknown): "none" | "dot" | "dash" {
  if (!Array.isArray(dash)) return "none";
  // A string entry is not a length: SVG reads `"3"` as 0, so the array is treated as undashed to stay in step.
  const lens = dash.filter((d): d is number => typeof d === "number" && Number.isFinite(d));
  // A negative entry makes SVG drop the whole attribute, so `[-1, 4]` draws solid there.
  if (lens.some((d) => d < 0)) return "none";
  if (!lens.some((d) => d > 0)) return "none";
  const on = lens[0] ?? 0;
  const gap = lens[1] ?? on;
  return on <= 1.5 && on <= gap ? "dot" : "dash";
}

/**
 * Step count for the Office.js wedge fan (it has no freeform paths, so a slice is a fan of rotated shapes). Keeps the
 * chord sagitta under ~0.5pt, clamped to 3-12 degrees per step and at most 60 steps. Returns the step count and the
 * per-step angular width.
 *
 * A slice with a hole (`innerR`) is drawn as rectangles, whose sides are parallel: each must fit between the slice's
 * edges near the hole too, where the slice is narrower by `innerR / r`. So there are at least `r / innerR` of them (two,
 * one for each edge, on any ring; eight at most).
 */
export function wedgeFanSteps(r: number, span: number, innerR = 0): { steps: number; step: number } {
  const stepDeg = Math.max(3, Math.min(12, (2 * Math.sqrt((2 * 0.5) / Math.max(r, 1)) * 180) / Math.PI));
  const fit = innerR > 0 ? Math.min(8, Math.max(2, Math.ceil(r / innerR))) : 1;
  const steps = Math.max(fit, Math.min(60, Math.ceil(span / stepDeg)));
  return { steps, step: span / steps };
}

/**
 * The wide triangles the live add-in draws under a solid wedge's fan, each as the degrees it covers from the wedge's
 * start. The fan's thin triangles all meet in the centre and each lets a little background through there: a pale, frayed
 * tip. A wide triangle of the same colour, its tip in the centre and both sides a radius long, lies wholly inside the
 * slice and fills it. Each covers 120 degrees at most and they overlap by 30 or more, so no seam of one shows through.
 * None under a ring, which has no tip, or under a slice one triangle draws.
 */
export function wedgeUnderlays(r: number, span: number, innerR = 0): { from: number; to: number }[] {
  if (innerR > 0 || wedgeFanSteps(r, span).steps < 2) return [];
  const apex = Math.min(span, 120);
  const whole = span >= 359.9;
  const count = whole ? 4 : 1 + Math.ceil((span - apex) / 80);
  const step = whole ? 90 : (span - apex) / Math.max(1, count - 1);
  return Array.from({ length: count }, (_, k) => ({ from: k * step, to: k * step + apex }));
}

/**
 * Tangential width of ONE fan shape, sized at the OUTER radius, where the arc chord is widest. Sized there (`tan` >=
 * `sin`, plus a hair) adjacent shapes meet at the rim and tile into a solid arc; sized at the mid radius they render
 * as gapped spokes.
 */
export function wedgeFanChord(outerR: number, stepDeg: number): number {
  return 2 * outerR * Math.tan(((stepDeg / 2) * Math.PI) / 180) + 1;
}

/**
 * Outline of an annular sector as scene-coordinate points, for a filled PptxgenJS `custGeom` (OOXML's pie preset cannot
 * express an inner radius): the outer arc forward, then the inner arc back, each in `clamp(2, 60, ceil(span/6))` chord
 * segments. The caller marks the first point moveTo, maps to its box origin/unit scale, and appends the close.
 *
 * The 60 caps an otherwise data-bound loop (the same cap as `wedgeFanSteps`), since nothing in the scene contract
 * bounds a span; a real wedge of up to 360 degrees is unaffected.
 */
export function annularSectorPoints(
  cx: number,
  cy: number,
  innerR: number,
  r: number,
  startAngle: number,
  endAngle: number,
): { x: number; y: number }[] {
  const span = endAngle - startAngle;
  const steps = Math.max(2, Math.min(60, Math.ceil(span / 6)));
  const pts: { x: number; y: number }[] = [];
  for (let i = 0; i <= steps; i++) {
    pts.push(polar(cx, cy, r, startAngle + (span * i) / steps));
  }
  for (let i = 0; i <= steps; i++) {
    pts.push(polar(cx, cy, innerR, endAngle - (span * i) / steps));
  }
  return pts;
}

/**
 * Marker symbol shapes the scene graph cannot already draw filled. Each reproduces its OOXML preset EXACTLY: the SVG
 * renderer draws these points while the PowerPoint renderers name the preset, so an approximate shape makes the
 * preview lie about the deck, and `markerScale` measures area off these points. `circle` and `square` are absent
 * (EllipseNode, RectNode).
 *
 * `star5` and `mathMultiply` were rejected on that rule: the star preset stretches itself to fill its box, so an
 * inscribed SVG star has a different area, and the X has angled arms.
 */
export type SymbolShape = "diamond" | "triangle" | "plus" | "hexagon";

/**
 * A point shape: "circle" and "square" are the scene's ellipse and rect, the rest are SymbolNode shapes.
 *
 * Deliberately NOT derived from `SymbolShape`: that answers "what can a SymbolNode draw", this answers "what may a
 * data point be", and `hexagon` (a hex tile) must not become a marker nor need a `MARKER_AREA` entry.
 * `markerSymbolOf` resolves `symbol: "hexagon"` in user config to `circle`.
 */
export type MarkerSymbol = "circle" | "square" | "diamond" | "triangle" | "plus";

/** OOXML `plus` arm half-width as a fraction of the box side (its default adj). */
const PLUS_ARM = 25000 / 100000;

/**
 * OOXML `hexagon` shoulder inset as a fraction of the box side (its default adj): how far in from each vertical edge
 * the flat top and bottom begin. The preset measures against the SHORTER box side, so it is only determinate in a
 * square box, which a SymbolNode's box always is; that is why the hex tile is a symbol and not a polygon in the
 * tile's own rectangle.
 */
const HEX_SHOULDER = 25000 / 100000;

/**
 * Area of each shape inscribed with half-extent 1 (a 2x2 box), checked against the shoelace area of `symbolPoints` in
 * the geometry tests. `markerScale` divides by these, so a wrong one mis-sizes every marker of that shape.
 */
const MARKER_AREA: Record<MarkerSymbol, number> = {
  circle: Math.PI,
  square: 4,
  diamond: 2,
  triangle: 2,
  // Two 2x1 bars crossing, minus their 1x1 overlap.
  plus: 3,
};

/**
 * Radius multiplier that gives `shape` the same AREA as a circle of the same radius. Bubble area carries the data, so
 * equalising area keeps shape a purely categorical channel; it costs the bounding box, which is the right trade.
 */
export function markerScale(shape: MarkerSymbol): number {
  return Math.sqrt(Math.PI / MARKER_AREA[markerSymbolOf(shape)]);
}

/**
 * A symbol's OOXML preset name, or the circle every renderer can draw. Own-property check like `markerSymbolOf`: a bare
 * `SYMBOL_PRESET[name]` reaches Object.prototype, and `"constructor"` would reach the host as a geometry with no shape.
 */
export function symbolPreset(shape: string): string {
  return Object.prototype.hasOwnProperty.call(SYMBOL_PRESET, shape)
    ? SYMBOL_PRESET[shape as SymbolShape]
    : FALLBACK_PRESET;
}

/** What an unrecognised symbol draws as: an ellipse is the one preset every host has. */
const FALLBACK_PRESET = "ellipse";

/**
 * A config-supplied marker name, narrowed to one this codebase can draw. `MarkerSymbol` is erased at runtime while
 * `scatter.markers` is whatever the JSON held; unknown reads as "circle", and the own-property check keeps
 * `"constructor"`/`"__proto__"` out of the table.
 */
export function markerSymbolOf(v: unknown): MarkerSymbol {
  return typeof v === "string" && Object.prototype.hasOwnProperty.call(MARKER_AREA, v) ? (v as MarkerSymbol) : "circle";
}

/**
 * SymbolShape → OOXML preset geometry name. Both PowerPoint renderers read this one table (Office.js
 * `GeometricShapeType`, PptxgenJS `addShape`).
 */
export const SYMBOL_PRESET: Record<SymbolShape, string> = {
  diamond: "diamond",
  triangle: "triangle",
  plus: "plus",
  hexagon: "hexagon",
};

/**
 * Drop the points of an outline that do not move it by more than `tol` points (Douglas-Peucker). One edge is one
 * shape on the Office.js sink, which has no freeform fill, so an outline's point count is a cost the host is charged
 * directly; the violin's densely sampled tails are the case. `tol` is a guarantee: no point of the original lies
 * further than `tol` from the returned line. A one-pass local test was tried and did not bound the error. Both
 * endpoints are always kept: these are closed outlines.
 */
export function thinOutline(points: { x: number; y: number }[], tol: number): { x: number; y: number }[] {
  if (points.length < 3 || !(tol > 0)) return points;
  const keep = new Uint8Array(points.length);
  keep[0] = 1;
  keep[points.length - 1] = 1;
  // Iterative, with an explicit stack, so recursion depth does not scale with the data.
  const stack: [number, number][] = [[0, points.length - 1]];
  while (stack.length) {
    const [lo, hi] = stack.pop()!;
    if (hi - lo < 2) continue;
    const a = points[lo];
    const b = points[hi];
    const dx = b.x - a.x;
    const dy = b.y - a.y;
    const len = Math.hypot(dx, dy);
    let far = -1;
    let worst = tol;
    for (let i = lo + 1; i < hi; i++) {
      const p = points[i];
      // A zero-length chord has no line to measure against: measure from the collapsed point.
      const d =
        len < 1e-9 ? Math.hypot(p.x - a.x, p.y - a.y) : Math.abs(dy * p.x - dx * p.y + b.x * a.y - b.y * a.x) / len;
      if (d > worst) {
        worst = d;
        far = i;
      }
    }
    if (far < 0) continue;
    keep[far] = 1;
    stack.push([lo, far], [far, hi]);
  }
  return points.filter((_, i) => keep[i] === 1);
}

/**
 * Outline of a marker symbol as scene-coordinate points, centred on (cx, cy) and inscribed in the `2*size` square the
 * PowerPoint renderers hand to the preset. The SVG renderer draws these points; the other two name the preset. Each
 * shape reproduces its preset's geometry exactly (see SymbolShape).
 */
export function symbolPoints(shape: SymbolShape, cx: number, cy: number, size: number): { x: number; y: number }[] {
  const s = Math.max(0, size);
  switch (shape) {
    case "diamond":
      return [
        { x: cx, y: cy - s },
        { x: cx + s, y: cy },
        { x: cx, y: cy + s },
        { x: cx - s, y: cy },
      ];
    case "triangle":
      return [
        { x: cx, y: cy - s },
        { x: cx + s, y: cy + s },
        { x: cx - s, y: cy + s },
      ];
    case "plus": {
      // Arm half-width, from the preset's adj against the box side (2*size).
      const a = 2 * s * PLUS_ARM;
      return [
        { x: cx - s, y: cy - a },
        { x: cx - a, y: cy - a },
        { x: cx - a, y: cy - s },
        { x: cx + a, y: cy - s },
        { x: cx + a, y: cy - a },
        { x: cx + s, y: cy - a },
        { x: cx + s, y: cy + a },
        { x: cx + a, y: cy + a },
        { x: cx + a, y: cy + s },
        { x: cx - a, y: cy + s },
        { x: cx - a, y: cy + a },
        { x: cx - s, y: cy + a },
      ];
    }
    case "hexagon": {
      // Points at the LEFT and RIGHT with flat top and bottom: the preset's orientation. PowerPoint offers no
      // rotation below API 1.10 and no pointy-top hexagon at any level.
      const a = 2 * s * HEX_SHOULDER;
      return [
        { x: cx - s, y: cy },
        { x: cx - s + a, y: cy - s },
        { x: cx + s - a, y: cy - s },
        { x: cx + s, y: cy },
        { x: cx + s - a, y: cy + s },
        { x: cx - s + a, y: cy + s },
      ];
    }
    default:
      // Unreachable through `markerSymbolOf`; an empty outline draws nothing instead of crashing callers on `.map()`.
      return [];
  }
}
