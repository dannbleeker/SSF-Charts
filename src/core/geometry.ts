/**
 * Pure geometry shared by the three renderers (SVG, Office.js, PptxgenJS).
 *
 * No renderer, Office, or scene imports — just math on scene coordinates. The
 * tip-anchoring, pie-angle, and wedge-sampling formulas below used to be
 * copy-pasted per renderer, which is how they drifted (an arrowhead anchored
 * differently in each; an inner radius honoured in one renderer and dropped in
 * the others). Keeping them here, unit-tested, makes that class of bug
 * impossible. Angle convention matches the scene graph: 0° = 12 o'clock,
 * clockwise.
 */

/** Point on a circle for wedge geometry (0° = 12 o'clock, clockwise). */
export function polar(cx: number, cy: number, r: number, angleDeg: number): { x: number; y: number } {
  const a = ((angleDeg - 90) * Math.PI) / 180;
  return { x: cx + r * Math.cos(a), y: cy + r * Math.sin(a) };
}

/**
 * Whether the triangle an `ArrowheadNode` draws lands entirely inside a canvas.
 *
 * The three vertices the SVG renderer uses — tip at (x, y), two corners
 * `1.8 * size` back and `0.7 * size` to each side, rotated by `angle`. The
 * PowerPoint sinks draw a slightly broader native preset in a `2 * size` box, so
 * this is the reference shape rather than the widest one; the difference is
 * declared in the parity contract at the top of `src/core/scene.ts`.
 *
 * Callers use it to decide whether to draw the glyph at all. Written here beside
 * `arrowheadBox` so the two agree about what an arrowhead's geometry is, rather
 * than each layout re-deriving it — the mistake this engine has made with a
 * shared predicate more than once.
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
 * Placement of an arrowhead drawn as a rotated geometric triangle whose tip
 * must land on the scene point (x, y). Office.js and PptxgenJS have no freeform
 * tip anchor, so each drops a `size*2`-square triangle (whose tip sits at the
 * box's top-centre) and rotates it about the box centre — the SVG renderer,
 * which draws the exact triangle, anchors the tip instead. Returns the
 * pre-offset box top-left corner {left, top}, the square side, and the rotation
 * in degrees; the caller adds its own frame offset and unit scale.
 *
 * `angle` is the ArrowheadNode angle (0 = east, clockwise); `size` is its size
 * (the triangle side is 2·size).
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

/**
 * The frame a turned shape is written with: the five numbers `addGeometricShape`
 * and an in-place update both take. Add the frame origin to `left` and `top`.
 */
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
 * - `connector`: `addLine`, for a segment with a side under half a point and for
 *   a dashed segment that runs down and to the right (or any, on a host that
 *   cannot rotate). Its box is the segment's bounding box.
 * - `inverse`: the `lineInverse` preset, for a dashed segment that runs up and to
 *   the right.
 * - `bar`: a thin rectangle of the segment's length and weight, turned about its
 *   midpoint. The only class with a rotation, and the only one whose stroke width
 *   is part of its box.
 *
 * ONE FUNCTION FOR DRAWING AND FOR UPDATING. `addSegment` creates the shape from
 * this and `applyNodeInPlace` writes it onto an existing one, so a segment
 * updated in place cannot land anywhere a fresh draw would not. Two segments with
 * a different `kind` are two different host shapes and no property write turns one
 * into the other: the planner refuses that edit and the chart is drawn again.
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
 * Classify a stroke-dash array into the nearest native line style the PowerPoint
 * renderers can name. The SVG renderer honours the exact `stroke-dasharray`, but
 * Office.js (`ShapeLineDashStyle`) and PptxgenJS (`dashType`) expose enums, not
 * arbitrary arrays — so both used to flatten EVERY pattern to a single generic
 * dash, turning a dotted preview line (e.g. a waterfall carry connector) into a
 * dashed one in the deck. This keeps the one distinction the enums can express:
 * a short on-segment roughly equal to its gap reads as dots, everything else as
 * dashes. `dot` maps to `roundDot`/`sysDot`, `dash` to `dash`, in each renderer.
 *
 * **`none` is the third answer, and it is the one all three sinks used to
 * disagree about.** The two PowerPoint sinks guarded on TRUTHINESS (`if
 * (!s.dash)`, `n.dash ? … : {}`) where SVG guards on CONTENT, so a dash array
 * carrying no positive finite value — `[]`, `[0, 0]`, `[-5, -5]`, `[NaN]` — drew
 * a SOLID line in the preview and a DOTTED one in both decks. `[]` is the sharp
 * case: it is truthy, it falls out of ordinary code like `dash: xs.filter(…)`,
 * and this function used to answer `dot` for it — a value its own test called a
 * "harmless default". Sweeping all three sinks with one corpus put 10 of 16
 * inputs in disagreement, every one of them this.
 *
 * Taking `unknown` is the other half. `dash` is `number[]` in the types, and
 * `src/index.ts` exports both this and the renderers — so a library caller
 * reaches it with whatever their JSON held, and `"3 2"` or `5` answered `dash`
 * and `dot` respectively while SVG drew solid. A value that does not specify a
 * dash is `none`, whatever its type.
 */
export function dashKind(dash: unknown): "none" | "dot" | "dash" {
  if (!Array.isArray(dash)) return "none";
  // A string entry is not a length: SVG's own `num(d, 0)` reads `"3"` as 0, so
  // treating the array as undashed is what keeps the three sinks in step.
  const lens = dash.filter((d): d is number => typeof d === "number" && Number.isFinite(d));
  // A NEGATIVE entry is an error in SVG, and the whole attribute is dropped — so
  // `[-1, 4]` draws solid there however positive its other entries are. Requiring
  // only "some positive value" left that case still disagreeing, which the
  // corpus caught: it is the one input where the two rules come apart.
  if (lens.some((d) => d < 0)) return "none";
  if (!lens.some((d) => d > 0)) return "none";
  const on = lens[0] ?? 0;
  const gap = lens[1] ?? on;
  return on <= 1.5 && on <= gap ? "dot" : "dash";
}

/**
 * Scene angle (0 = 12 o'clock, clockwise) → OOXML pie preset angle
 * (0 = 3 o'clock, clockwise), normalised to [0, 360). Feeds the PptxgenJS pie
 * shape's `angleRange`.
 */
export function sceneToOoxmlPieAngle(deg: number): number {
  return (((deg - 90) % 360) + 360) % 360;
}

/**
 * Step count for the Office.js wedge fan. Office.js has no freeform paths, so a
 * pie/annular slice is approximated by a fan of rotated triangles/rectangles.
 * Density keeps the chord sagitta under ~0.5pt (stepDeg ≈ 2·√(2·tol/r) rad),
 * clamped so the shape count per wedge stays bounded. Returns the step count
 * and the per-step angular width.
 */
export function wedgeFanSteps(r: number, span: number): { steps: number; step: number } {
  const stepDeg = Math.max(3, Math.min(12, (2 * Math.sqrt((2 * 0.5) / Math.max(r, 1)) * 180) / Math.PI));
  const steps = Math.max(1, Math.min(60, Math.ceil(span / stepDeg)));
  return { steps, step: span / steps };
}

/**
 * Tangential width of ONE fan shape, sized at the OUTER radius.
 *
 * Each fan shape is a straight bar/triangle spanning one `stepDeg` slice; its
 * widest point is the outer rim, where the arc chord is `2·r·sin(step/2)`. Sizing
 * the width there (with a hair of overlap) makes adjacent shapes meet at the rim
 * and tile into a solid arc. Sizing it at the MID radius — as this once did —
 * left the bars ~half-width on a solid slice (mid radius = r/2), so they rendered
 * as a fan of gapped spokes on PowerPoint web instead of a ring. `tan` ≥ `sin`,
 * so the returned width always covers the chord; overlap is hidden under fill.
 */
export function wedgeFanChord(outerR: number, stepDeg: number): number {
  return 2 * outerR * Math.tan(((stepDeg / 2) * Math.PI) / 180) + 1;
}

/**
 * Outline of an annular sector as scene-coordinate points, for a filled
 * PptxgenJS `custGeom` (OOXML's pie preset can't express an inner radius): the
 * outer arc forward from startAngle→endAngle, then the inner arc back, each arc
 * approximated by `clamp(2, 60, ceil(span/6))` chord segments. The caller marks
 * the first point moveTo, maps to its box origin/unit scale, and appends the
 * close.
 *
 * The 60 is a CEILING on an otherwise data-bound loop, and it is the same
 * number `wedgeFanSteps` above already clamps to for the very same wedge. Only
 * the floor was here: a span of 1e9 asks for 167 million steps, twice, each
 * pushing an object — unbounded in time and in memory, which is the failure
 * mode where the tab dies before the chart does. Nothing in the scene contract
 * promises a span of 360 or less; that is a property every current layout
 * happens to have, exactly as "every coordinate is finite" was before
 * `finiteNodes`. And this runs on the two file-writing paths (the skill's
 * headless render and the browser deck builder), so a wedge from a hand-built
 * scene or a future layout reaches it.
 *
 * A real wedge is unaffected: at 360° `ceil(360/6)` is 60, so the cap binds
 * only on spans that already exceed a full turn.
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
 * Marker symbol shapes — the ones the scene graph cannot already draw filled.
 *
 * Every shape here reproduces its OOXML preset EXACTLY, and that is the entry
 * requirement. The SVG renderer draws these points while the PowerPoint
 * renderers name the preset and let PowerPoint draw it, so a shape whose
 * points only approximate its preset makes the preview lie about the deck —
 * and, because `markerScale` measures area off these points, it also breaks
 * the bubble's "area ∝ size" claim in the deck while keeping it in the preview.
 *
 * `circle` and `square` are absent: those are EllipseNode and RectNode, and
 * re-expressing them here would fork two shapes that already render correctly
 * everywhere. A SymbolNode carries only the rest.
 *
 * Two shapes were tried and rejected on the rule above:
 *   - `star5` — its preset stretches itself by hf=1.05146 / vf=1.10557 so the
 *     star fills its box (a 5-point star spans 1.902R by 1.809R, and those
 *     factors are exactly 2/1.902 and 2/1.809). An inscribed SVG star is
 *     therefore 16.2% smaller in AREA than the one PowerPoint draws — enough
 *     to make an area-matched star bubble over-read by a sixth in the deck.
 *   - `mathMultiply` (an X) — angled arms, same class of problem. Redundant
 *     with `plus` at 3-4pt anyway.
 */
export type SymbolShape = "diamond" | "triangle" | "plus" | "hexagon";

/**
 * A point shape. "circle" and "square" are the scene's existing ellipse and
 * rect; the rest are SymbolNode shapes drawn from PowerPoint preset geometry.
 *
 * NOT `"circle" | "square" | SymbolShape`, which is what this was until
 * `hexagon` joined the symbol vocabulary for the hex tile map. SymbolShape
 * answers "what can a SymbolNode draw"; MarkerSymbol answers "what may a data
 * point BE", and they were only incidentally the same list. Deriving one from
 * the other made every new symbol a public marker as a side effect: `hexagon`
 * would have become a scatter/bubble marker nobody designed, and `MARKER_AREA`
 * — a `Record<MarkerSymbol, number>` feeding `markerScale`, where a wrong
 * number silently mis-sizes every marker of that shape — would have demanded an
 * area for it just to compile. A tile is not a marker. `markerSymbolOf`
 * own-property-checks against MARKER_AREA, so `symbol: "hexagon"` in user
 * config still resolves to `circle` and never reaches a renderer.
 */
export type MarkerSymbol = "circle" | "square" | "diamond" | "triangle" | "plus";

/** OOXML `plus` arm half-width as a fraction of the box side (its default adj). */
const PLUS_ARM = 25000 / 100000;

/**
 * OOXML `hexagon` shoulder inset as a fraction of the box side (its default
 * adj) — how far in from each vertical edge the flat top and bottom begin.
 *
 * The preset computes this against `ss`, the SHORTER box side, so in a
 * RECTANGULAR box the inset is not a fixed fraction of the width and the SVG
 * renderer could not predict what PowerPoint would draw. A SymbolNode's box is
 * always square (`size` is half the side), which collapses `ss` to the side and
 * makes the preset's geometry determinate — the same "reproduce the preset
 * exactly" requirement that rejected `star5`. It is also why the hex tile is a
 * symbol in a square box rather than a polygon in the tile's own rectangle.
 */
const HEX_SHOULDER = 25000 / 100000;

/**
 * Area of each shape when inscribed with half-extent 1, i.e. in a 2x2 box.
 * Verified against the shoelace area of `symbolPoints` in the geometry tests —
 * these are the numbers `markerScale` divides by, so a wrong one here silently
 * mis-sizes every marker of that shape.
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
 * Radius multiplier that gives `shape` the same AREA as a circle of the same
 * radius.
 *
 * Bubble radius carries the data — "area ∝ size" is the chart's central
 * quantitative claim — and a shape drawn at a bare radius does not honour it: a
 * star inscribed in the same box as a square holds barely a quarter of its ink,
 * so two bubbles with identical `size` values would differ threefold in area
 * for no reason but their group. Equalising area keeps shape a purely
 * categorical channel that cannot be misread as magnitude. It costs the
 * bounding box: an area-matched star reaches further than the circle it
 * replaces, which is the correct trade — ink is what the eye measures.
 */
export function markerScale(shape: MarkerSymbol): number {
  return Math.sqrt(Math.PI / MARKER_AREA[markerSymbolOf(shape)]);
}

/**
 * A symbol's OOXML preset name, or the circle every renderer can draw.
 *
 * Same reasoning as `markerSymbolOf`: a bare `SYMBOL_PRESET[name]` reaches
 * Object.prototype, and both PowerPoint renderers hand the result straight to
 * the host as a geometry name. `"constructor"` there is a function, which
 * Office.js resolves to `undefined` and draws as a shape with no geometry at
 * all — invisible, and impossible to explain from the file.
 */
export function symbolPreset(shape: string): string {
  return Object.prototype.hasOwnProperty.call(SYMBOL_PRESET, shape)
    ? SYMBOL_PRESET[shape as SymbolShape]
    : FALLBACK_PRESET;
}

/** What an unrecognised symbol draws as — an ellipse is the one preset every
 *  host has, and a dot reads as "a marker" wherever it lands. */
const FALLBACK_PRESET = "ellipse";

/**
 * A config-supplied marker name, narrowed to one this codebase can draw.
 *
 * `MarkerSymbol` is a TypeScript union and nothing else — erased at runtime,
 * while `scatter.markers` is whatever the JSON held. An unknown name travelled
 * all the way to the renderers as a SymbolNode shape: `symbolPoints` has no
 * default case, so the SVG renderer threw on `.map()` of undefined, and both
 * PowerPoint renderers looked up an undefined preset. Unknown reads as "circle"
 * — the same bucket a point with no marker already falls into — and the
 * own-property check keeps `"constructor"`/`"__proto__"` out of the table.
 */
export function markerSymbolOf(v: unknown): MarkerSymbol {
  return typeof v === "string" && Object.prototype.hasOwnProperty.call(MARKER_AREA, v) ? (v as MarkerSymbol) : "circle";
}

/**
 * SymbolShape → OOXML preset geometry name. Both PowerPoint renderers read
 * this same table: Office.js as a `GeometricShapeType` key, PptxgenJS as an
 * `addShape` name — the two vocabularies are the same lowercase OOXML names,
 * so one table serves both and they cannot drift apart.
 */
export const SYMBOL_PRESET: Record<SymbolShape, string> = {
  diamond: "diamond",
  triangle: "triangle",
  plus: "plus",
  hexagon: "hexagon",
};

/**
 * Drop the points of an outline that do not move it by more than `tol` points.
 *
 * ONE EDGE IS ONE SHAPE on the Office.js sink — a polygon has no freeform fill
 * there, so the renderer draws a line per edge — which makes an outline's point
 * count a cost the host is charged directly. The violin is the whole example:
 * three bodies sampled on a fixed 41-level KDE grid and mirrored to 82 points
 * each, 246 of its 259 office shapes, the heaviest chart in the shipped deck by
 * a distance. Most of those points are in the TAILS, where consecutive samples
 * sit on top of one another and each one still costs a shape.
 *
 * At a quarter-point tolerance — sub-pixel at any sane rendering — those 246
 * points become 46. The outline is the same curve; what goes is the part of the
 * sampling grid that was never visible.
 *
 * DOUGLAS-PEUCKER, and the first version was not — which is the whole lesson
 * here. It kept a point when that point deviated from the segment joining its
 * KEPT predecessor to its IMMEDIATE successor: one pass, cheap, and a purely
 * local test that says nothing about where the retained line ends up. Its
 * comment claimed the recursive form was "a marginally better point count for a
 * lot more machinery". That is backwards. The recursive form's value is that it
 * BOUNDS THE ERROR, and the local one does not bound anything: asked for 0.25pt
 * it moved the violin's outline by 0.845pt, and asked for 0.5 it moved it by
 * 3.18 — six times over. The SVG snapshot caught it by showing a 56-point
 * horizontal jump where twenty samples had been.
 *
 * So `tol` is a guarantee now: no point of the original outline lies further
 * than `tol` from the line this returns. That is what makes "a quarter of a
 * point is sub-pixel" an argument rather than a hope.
 *
 * Both endpoints are always kept — these are closed outlines, and moving either
 * end moves where the shape joins itself.
 */
export function thinOutline(points: { x: number; y: number }[], tol: number): { x: number; y: number }[] {
  if (points.length < 3 || !(tol > 0)) return points;
  const keep = new Uint8Array(points.length);
  keep[0] = 1;
  keep[points.length - 1] = 1;
  // Iterative, with an explicit stack: a violin body is 82 points today and
  // nothing here should acquire a recursion depth that scales with the data.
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
      // A zero-length chord has no line to measure against — the two ends
      // collapsed onto one point, so measure from it.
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
 * Outline of a marker symbol as scene-coordinate points, centred on (cx, cy)
 * and inscribed in the `2*size` square the PowerPoint renderers hand to the
 * preset. The SVG renderer draws these points directly; the other two name the
 * preset instead, so this is the one place the two descriptions of a symbol sit
 * side by side.
 *
 * Each shape reproduces its preset's geometry exactly — see SymbolShape for
 * why that is a hard requirement rather than a nicety.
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
      // Points at the LEFT and RIGHT with flat top and bottom edges, which is
      // the preset's orientation, not the pointy-top hexagon a cartogram is
      // usually drawn with. PowerPoint offers no rotation below API 1.10 and no
      // pointy-top hexagon at any level, so the choice was to draw the tiles
      // the way the host can fill them or not to fill them at all.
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
      // Unreachable through `markerSymbolOf`, which is the only way a shape name
      // gets here from config — but the switch had no default at all, so a stray
      // name returned `undefined` and every caller crashed on `.map()`. An empty
      // outline draws nothing instead of taking the render down with it.
      return [];
  }
}
