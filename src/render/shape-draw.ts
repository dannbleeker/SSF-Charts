/**
 * Adding one scene node to a slide as an Office shape, and updating one in place.
 */
import {
  labelLines,
  type ArrowheadNode,
  type LineNode,
  type PolygonNode,
  type SceneNode,
  type TextNode,
  type WedgeNode,
} from "../core/scene";
import {
  arrowheadFrame,
  dashKind,
  polar,
  segmentShape,
  symbolPreset,
  wedgeFanSteps,
  wedgeUnderlays,
} from "../core/geometry";
import { wedgeFanFrame, wedgeUnderlayFrame } from "./fan-geometry";
import { alphaOf, toHex6 } from "../core/color";
import type { NodeChange } from "../core/scene-diff";
import { trace } from "../core/trace";
import type { InsertOptions } from "./render-types";
import { canRotate, supports } from "./host-support";
import { altLine, xmlText } from "./svg";

const DEFAULT_FONT = "Segoe UI";

/**
 * Set the accessible alt text on the shape that stands for the chart. `Shape.altTextDescription` is PowerPointApi **1.10**:
 * assigning it on an older host is a queued command the host rejects at the NEXT sync, which carries more than this (the grouping,
 * or the config tag). So it is gated rather than wrapped: losing a chart's group or re-editability to gain alt text is the wrong
 * trade.
 */
export function applyAltText(shape: PowerPoint.Shape, opts: InsertOptions): void {
  if (!wantsAltText(opts)) return;
  try {
    const a = shape as unknown as { altTextDescription?: string; altTextTitle?: string };
    // Through `xmlText`, the rule the SVG, ooxml and pptx sinks share: Office.js writes the
    // string into the part as it is, and a character XML 1.0 forbids corrupts the slide.
    if (opts.altText) a.altTextDescription = altLine(opts.altText);
    if (opts.altTitle) a.altTextTitle = altLine(opts.altTitle);
  } catch {
    /* alt text unsupported on this host */
  }
}

export const wantsAltText = (opts: InsertOptions): boolean =>
  Boolean(opts.altText || opts.altTitle) && supports("1.10");

/** A straight segment's appearance — the subset of a line node the host needs. */
interface SegmentStyle {
  stroke: string;
  strokeWidth?: number;
  dash?: number[];
  name?: string;
}

/**
 * Draw a RANGE of a polygon's edges. Office.js has no freeform paths, so the outline becomes connected line segments (translucent
 * fills degrade to outline-only). They go through addSegment like any other line: passing each edge's bounding box straight to
 * addLine mirrored every up-right edge and gave horizontal ones a zero-height box. The range exists because one polygon can be far
 * bigger than a batch (a violin body is 82 edges, i.e. 82 shapes); each edge is independent, so the renderer splits them across
 * syncs (see renderShapesChunked).
 */
function addPolygonEdges(
  shapes: PowerPoint.ShapeCollection,
  n: PolygonNode,
  dx: number,
  dy: number,
  from: number,
  count: number,
): PowerPoint.Shape[] {
  const created: PowerPoint.Shape[] = [];
  // A fill alone is nothing this host can draw, and its edges are no lines of the chart (`officeShapesOf` counts none).
  if (!n.stroke) return created;
  const pts = n.points;
  const end = Math.min(pts.length, from + count);
  for (let i = from; i < end; i++) {
    const a = pts[i];
    const b = pts[(i + 1) % pts.length];
    created.push(
      addSegment(shapes, dx + a.x, dy + a.y, dx + b.x, dy + b.y, {
        stroke: n.stroke,
        strokeWidth: n.strokeWidth,
        name: n.name ? `${n.name}-e${i}` : undefined,
      }),
    );
  }
  return created;
}

/**
 * Draw one straight segment as a native shape, in absolute slide coordinates. addLine takes only a bounding box, so it cannot tell
 * an up-right line from a down-right one, and a zero-thickness box makes the web host substitute a default and draw a giant
 * diagonal. Three cases:
 *
 * - Axis-aligned (baselines, gridlines, connectors, value lines): addLine with the near-zero dimension clamped; the box is
 *   unambiguous.
 * - Dashed diagonal (scatter trend lines, forecast segments, pie breakout connectors): a real line shape, the only kind that can
 *   carry a native dash. addLine draws the box's top-left to bottom-right diagonal and the lineInverse geometry draws top-right to
 *   bottom-left, so the direction is explicit.
 * - Solid diagonal (line-chart series, the common case): a thin rotated rectangle, direction-correct on every host.
 */
function addSegment(
  shapes: PowerPoint.ShapeCollection,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  s: SegmentStyle,
): PowerPoint.Shape {
  const seg = segmentShape(x1, y1, x2, y2, s.strokeWidth, s.dash, canRotate());
  const box = { left: seg.left, top: seg.top, width: seg.width, height: seg.height };
  // `dashKind` answers `none` for an array that specifies no dash. Guarding on `s.dash` being TRUTHY drew a dotted line where the
  // preview drew it solid, because `[]` is truthy.
  const dashStyle = dashKind(s.dash);
  const setDash = (shape: PowerPoint.Shape) => {
    if (dashStyle === "none") return;
    try {
      // Map to the nearest native line style: a dotted array (e.g. waterfall
      // carry connectors) stays dotted instead of flattening to a generic dash.
      shape.lineFormat.dashStyle =
        dashStyle === "dot" ? PowerPoint.ShapeLineDashStyle.roundDot : PowerPoint.ShapeLineDashStyle.dash;
    } catch {
      /* dash style unsupported on this host */
    }
  };

  /**
   * A rotated rectangle cannot carry a dash style, so a dashed line has to be a real line shape (`dashStyle` asks the same question
   * as `setDash`, since `[]` is truthy). A host that cannot rotate belongs here too: the rectangle path set its rotation only when
   * `canRotate()` held, so on a build below PowerPointApi 1.10 the rectangle was still created and left LYING FLAT, and every
   * diagonal came out as a horizontal bar, which reads as data where a missing line reads as missing. This branch draws a true
   * diagonal without rotating anything (`addLine` for a down-right slope, `lineInverse` for an up-right one).
   */
  if (seg.kind !== "bar") {
    const line =
      seg.kind === "connector"
        ? shapes.addLine(PowerPoint.ConnectorType.straight, box)
        : shapes.addGeometricShape(PowerPoint.GeometricShapeType.lineInverse, box);
    strokeColor(line.lineFormat, s.stroke);
    line.lineFormat.weight = s.strokeWidth ?? 1;
    setDash(line);
    if (s.name) line.name = s.name;
    return line;
  }

  const rect = shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, box);
  solidFill(rect.fill, s.stroke);
  rect.lineFormat.visible = false;
  // Gated, not wrapped — see canRotate. Without it the line renders horizontally.
  if (canRotate()) rect.rotation = seg.rotation as number;
  if (s.name) rect.name = s.name;
  return rect;
}

/**
 * A point size PowerPoint will accept, enforced where it is WRITTEN. The third sink to need it, as for the skill's `fontPt`: the
 * pptx sink clamps to OOXML's `ST_TextFontSize` (1pt to 4000pt) and the SVG sink substitutes for a non-finite value, while the font
 * size here was assigned straight from the scene node. A rejected property THROWS, and a throw inside a draw batch takes the batch's
 * other work with it, on this host including the config tag, so the user gets a chart that is not re-editable or none at all; a
 * clamped label is merely small. The engine clamps `style.fontSize` on the way in and its layouts floor every fitted label, so
 * nothing should arrive out of range.
 */
export const officeFontPt = (v: number): number => (Number.isFinite(v) ? Math.min(4000, Math.max(1, v)) : 12);

/**
 * A colour Office.js will accept. `setSolidColor` / `lineFormat.color` validate
 * only a 6-digit `#RRGGBB` or a named HTML colour — but the engine's allow-list
 * also passes rgb()/hsl()/3-digit/8-digit forms, which would mis-render or be
 * dropped. Colour NAMES the CSS table knows go through verbatim, since Office
 * knows the same ones; everything else — including a bare word that is not a
 * colour at all — normalises to `#RRGGBB`.
 */
export const officeHex = (color: string): string => {
  // The THIRD colour sink, and the one that runs in a real PowerPoint: a palette of NUMBERS threw `color.trim is not a function` in
  // the other two, and here it would take down a live insert (a config can come from the JSON box or from a shape tag written in
  // another deck). `toHex6` handles anything unrecognised, so a non-string only has to reach it.
  const raw = typeof color === "string" ? color.trim() : "";
  // `transparent` is a colour NAME Office.js does not know: setting it as a solid colour is rejected and the shape keeps its old
  // fill. It carries alpha 0 through `alphaOf`, so the concrete value is never seen; it only has to be something the host accepts.
  if (/^transparent$/i.test(raw)) return "#ffffff";
  // ALWAYS #RRGGBB, never a colour name: the host knows only some CSS names in some spellings ("RED", "grey" and "rebeccapurple"
  // were handed over verbatim), and a name it does not take is rejected INSIDE the draw batch, taking the whole chart with it.
  // `toRgb` carries the CSS table, so the name is resolved here; a word that is no colour at all (`banana`, `constructor`) falls to
  // the mid grey `toHex6` gives anything unreadable.
  return toHex6(raw);
};

/**
 * Set a solid fill, splitting any alpha (8-digit hex, rgba/hsla) off into `fill.transparency` (PowerPointApi 1.4, the pinned set)
 * so a translucent colour in the config matches the SVG preview and the skill's pptx instead of being dropped. `replacing` is for a
 * shape that already has a fill: a NEW shape starts opaque and needs no transparency write, but `setSolidColor` is documented only
 * as "sets the fill to a uniform color" and nothing says it clears an alpha already there, so without the write a series moved from
 * `#1f77b480` to `#1f77b4` kept half its opacity and the new fingerprint vouched for a shape never made opaque. Written only on the
 * in-place route.
 */
function solidFill(fill: PowerPoint.ShapeFill, color: string, replacing = false): void {
  fill.setSolidColor(officeHex(color));
  const t = 1 - alphaOf(color);
  if (t > 0.0001 || replacing) {
    try {
      fill.transparency = t > 0.0001 ? t : 0;
    } catch {
      /* transparency unsupported on this host — solid is the graceful floor */
    }
  }
}

/**
 * Set a line/border colour AND its alpha. A bare hex dropped the alpha on one segment path while the rotated-rect path kept it (via
 * solidFill), so one series colour rendered at two opacities depending on slope; routing both through this keeps them consistent
 * and picks up the rgb()/hsl()/3-digit forms too. `replacing` is the same switch `solidFill` has: an outline recoloured in place
 * keeps whatever alpha it was drawn with unless it is told 0.
 */
function strokeColor(lf: PowerPoint.ShapeLineFormat, color: string, replacing = false): void {
  lf.color = officeHex(color);
  const t = 1 - alphaOf(color);
  if (t > 0.0001 || replacing) {
    try {
      lf.transparency = t > 0.0001 ? t : 0;
    } catch {
      /* line transparency unsupported — opaque is the graceful floor */
    }
  }
}

/**
 * Write a changed node onto the shape that already draws it: the other half of `planSceneUpdate`, which decides which shapes a
 * change can be applied to. Only `rect`, `text`, `line` and `arrowhead` reach here, because they are the only kinds whose whole
 * drawn appearance is a closed set of property writes (the others have geometry baked at creation, with no freeform path to edit
 * afterwards).
 *
 * MUST set every property `addNode` sets for the same kind: a property the adder writes and this one does not is a chart that looks
 * right when first drawn and wrong after an edit, with nothing in any log to say so. A source scan in `test/office-render.test.ts`
 * holds the two in lockstep and names the property you forgot.
 *
 * Queues only. The caller owns the sync, so a whole chart's changed shapes go out in one batch and a refusal takes the fallback
 * rather than half a chart.
 *
 * `parts` names the property groups that actually differ; omit it and every property is written. It exists to cut statements: a text
 * node is roughly twenty, so a retitle that changes one string should not send all twenty. The frame constants (`wordWrap`,
 * `autoSizeSetting`, the four margins) ride with `box`: nothing in a scene can change them, but they make a text box's geometry mean
 * what the layout intended, so a node whose geometry moves rewrites them and a pure retitle does not.
 */
export function applyNodeInPlace(
  shape: PowerPoint.Shape,
  n: SceneNode,
  dx: number,
  dy: number,
  opts: InsertOptions,
  parts?: readonly NodeChange[],
): void {
  const wants = (g: NodeChange) => !parts || parts.includes(g);
  if (n.kind === "rect") {
    if (wants("box")) {
      shape.left = dx + n.x;
      shape.top = dy + n.y;
      shape.width = Math.max(0.2, n.w);
      shape.height = Math.max(0.2, n.h);
    }
    // The adders write onto a shape just made; this writes onto one with a past, so two things a fresh shape never needs: the
    // fill's alpha is written even when it is 0 (`replacing`), or a bar recoloured from translucent to opaque stays translucent; and
    // the outline is switched ON before it is coloured (a new rectangle starts with its outline showing, so `addNode` never says so,
    // but an actual-scenario column is drawn with no stroke and this branch is how it becomes a plan or forecast column). The
    // lockstep scan only asks that every property the adder writes is written here too, so it cannot see either.
    if (wants("fill")) {
      if (n.fill === "none") shape.fill.clear();
      else solidFill(shape.fill, n.fill, true);
    }
    if (wants("line")) {
      if (n.stroke && (n.strokeWidth ?? 0) > 0) {
        shape.lineFormat.visible = true;
        strokeColor(shape.lineFormat, n.stroke, true);
        shape.lineFormat.weight = n.strokeWidth ?? 1;
      } else {
        shape.lineFormat.visible = false;
      }
    }
    // The name every time: one statement against the eight above, and it is how the NEXT update finds this shape.
    if (n.name) shape.name = n.name;
    return;
  }
  if (n.kind === "line") return applySegmentInPlace(shape, n, dx, dy, wants);
  if (n.kind === "arrowhead") return applyArrowheadInPlace(shape, n, dx, dy, wants);
  if (n.kind !== "text") return;
  if (wants("box")) {
    shape.left = dx + n.x;
    shape.top = dy + n.y;
    shape.width = Math.max(4, n.w);
    shape.height = Math.max(4, n.h);
    shape.fill.clear();
    shape.lineFormat.visible = false;
  }
  const tf = shape.textFrame;
  // The string itself: the one write with no counterpart in the adder's body (`addTextBox` takes it as an argument), and the whole
  // point of the fast path.
  if (wants("text")) tf.textRange.text = hostText(n.text);
  // `verticalAlignment` sits in this try with the frame constants because they
  // share a host, not because they share a cause — so it is written when
  // EITHER its own group or the geometry changed, and the constants ride along.
  if (wants("box") || wants("align")) {
    try {
      tf.wordWrap = false;
      tf.autoSizeSetting = PowerPoint.ShapeAutoSize.autoSizeNone;
      tf.leftMargin = 0;
      tf.rightMargin = 0;
      tf.topMargin = 0;
      tf.bottomMargin = 0;
      tf.verticalAlignment =
        n.valign === "top"
          ? PowerPoint.TextVerticalAlignment.top
          : n.valign === "bottom"
            ? PowerPoint.TextVerticalAlignment.bottom
            : PowerPoint.TextVerticalAlignment.middle;
    } catch {
      /* margin/alignment properties unavailable on this host */
    }
  }
  if (wants("font")) {
    const font = tf.textRange.font;
    font.size = officeFontPt(n.fontSize);
    font.color = officeHex(n.color);
    font.bold = !!n.bold;
    font.name = n.fontFamily ?? opts.fontFamily ?? DEFAULT_FONT;
  }
  if (wants("align")) {
    try {
      tf.textRange.paragraphFormat.horizontalAlignment =
        n.align === "left"
          ? PowerPoint.ParagraphHorizontalAlignment.left
          : n.align === "right"
            ? PowerPoint.ParagraphHorizontalAlignment.right
            : PowerPoint.ParagraphHorizontalAlignment.center;
    } catch {
      /* paragraph alignment unavailable */
    }
  }
  // As on the rect branch: one statement, and it is how the next update finds
  // this shape.
  if (n.name) shape.name = n.name;
}

/**
 * Write a changed line segment onto the shape that draws it: the box `segmentShape` gives `addSegment`, and the rotation when it has
 * one. The planner has vouched that this segment is the same KIND of shape as before (`segmentChangeInPlace`), so the colour goes
 * where `addSegment` put it (the fill of a rotated rectangle, the outline of a line), and likewise the weight (a rectangle's is its
 * height, in the box; a line's is its own weight). The dash is not written, because it cannot have changed.
 */
function applySegmentInPlace(
  shape: PowerPoint.Shape,
  n: LineNode,
  dx: number,
  dy: number,
  wants: (g: NodeChange) => boolean,
): void {
  const seg = segmentShape(n.x1, n.y1, n.x2, n.y2, n.strokeWidth, n.dash, true);
  if (wants("box")) {
    shape.left = dx + seg.left;
    shape.top = dy + seg.top;
    shape.width = seg.width;
    shape.height = seg.height;
    if (seg.rotation !== undefined) shape.rotation = seg.rotation;
  }
  if (wants("line")) {
    if (seg.kind === "bar") solidFill(shape.fill, n.stroke, true);
    else {
      strokeColor(shape.lineFormat, n.stroke, true);
      shape.lineFormat.weight = n.strokeWidth ?? 1;
    }
  }
  if (n.name) shape.name = n.name;
}

/** Write a changed arrowhead onto its triangle: the frame `addNode` draws it in, then its fill. */
function applyArrowheadInPlace(
  shape: PowerPoint.Shape,
  n: ArrowheadNode,
  dx: number,
  dy: number,
  wants: (g: NodeChange) => boolean,
): void {
  if (wants("box")) {
    const frame = arrowheadFrame(n.x, n.y, n.size, n.angle);
    shape.left = dx + frame.left;
    shape.top = dy + frame.top;
    shape.width = frame.width;
    shape.height = frame.height;
    shape.rotation = frame.rotation as number;
  }
  if (wants("fill")) solidFill(shape.fill, n.fill, true);
  if (n.name) shape.name = n.name;
}

/** Draw one node, or `count` of the shapes it becomes from number `from` on (`officeShapesOf`). */
export function addNode(
  shapes: PowerPoint.ShapeCollection,
  n: SceneNode,
  dx: number,
  dy: number,
  opts: InsertOptions,
  from = 0,
  count = Number.POSITIVE_INFINITY,
): PowerPoint.Shape[] {
  switch (n.kind) {
    case "rect": {
      const shape = shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
        left: dx + n.x,
        top: dy + n.y,
        width: Math.max(0.2, n.w),
        height: Math.max(0.2, n.h),
      });
      // A "none" fill is an outlined/hollow rect (IBCS plan/budget columns) — no
      // fill, just the border below.
      if (n.fill === "none") shape.fill.clear();
      else solidFill(shape.fill, n.fill);
      if (n.stroke && (n.strokeWidth ?? 0) > 0) {
        strokeColor(shape.lineFormat, n.stroke);
        shape.lineFormat.weight = n.strokeWidth ?? 1;
      } else {
        shape.lineFormat.visible = false;
      }
      if (n.name) shape.name = n.name;
      return [shape];
    }
    case "line":
      return [addSegment(shapes, dx + n.x1, dy + n.y1, dx + n.x2, dy + n.y2, n)];
    case "ellipse": {
      const shape = shapes.addGeometricShape(PowerPoint.GeometricShapeType.ellipse, {
        left: dx + n.cx - n.rx,
        top: dy + n.cy - n.ry,
        width: Math.max(0.2, n.rx * 2),
        height: Math.max(0.2, n.ry * 2),
      });
      // Stroke-only ellipses (radar circle grid) carry fill "none".
      if (n.fill === "none") shape.fill.clear();
      else solidFill(shape.fill, n.fill);
      if (n.stroke && (n.strokeWidth ?? 0) > 0) {
        strokeColor(shape.lineFormat, n.stroke);
        shape.lineFormat.weight = n.strokeWidth ?? 1;
      } else {
        shape.lineFormat.visible = false;
      }
      if (n.name) shape.name = n.name;
      return [shape];
    }
    case "chevron": {
      const shape = shapes.addGeometricShape(
        n.flatLeft ? PowerPoint.GeometricShapeType.homePlate : PowerPoint.GeometricShapeType.chevron,
        { left: dx + n.x, top: dy + n.y, width: Math.max(0.2, n.w), height: Math.max(0.2, n.h) },
      );
      solidFill(shape.fill, n.fill);
      shape.lineFormat.visible = false;
      if (n.name) shape.name = n.name;
      return [shape];
    }
    case "symbol": {
      // Native preset geometry, so the marker stays FILLED here — the reason a
      // symbol is its own kind rather than a polygon, which PowerPoint can only
      // outline. symbolPreset names are GeometricShapeType keys.
      const table = PowerPoint.GeometricShapeType as unknown as Record<string, PowerPoint.GeometricShapeType>;
      const wanted = symbolPreset(n.shape);
      /**
       * The HOST's enum is not our table: `symbolPreset` guards a name missing from OUR table, but a name missing from the host's
       * gives `undefined`, which `addGeometricShape` accepts and draws as a shape with no geometry (invisible, and unexplainable from
       * the file). The fake's `GeometricShapeType` is a throwing Proxy for this reason; a real host has no such courtesy. A shipped
       * chart (the hex tile map, on `hexagon`) rests on one of these names existing, so a missing one falls back to `ellipse` and
       * says so.
       */
      let geo = table[wanted];
      if (geo === undefined) {
        trace("render", `this host has no ${wanted} preset — drawing an ellipse instead`, { shape: n.shape });
        geo = table.ellipse;
      }
      const shape = shapes.addGeometricShape(geo, {
        left: dx + n.cx - n.size,
        top: dy + n.cy - n.size,
        width: Math.max(0.2, n.size * 2),
        height: Math.max(0.2, n.size * 2),
      });
      solidFill(shape.fill, n.fill);
      if (n.stroke && (n.strokeWidth ?? 0) > 0) {
        strokeColor(shape.lineFormat, n.stroke);
        shape.lineFormat.weight = n.strokeWidth ?? 1;
      } else {
        shape.lineFormat.visible = false;
      }
      if (n.name) shape.name = n.name;
      return [shape];
    }
    case "wedge":
      return addWedgeFan(shapes, n, dx, dy, from, count);
    case "polygon":
      return addPolygonEdges(shapes, n, dx, dy, from, count);
    case "text":
      return [addText(shapes, n, dx, dy, opts)];
    case "arrowhead": {
      // No freeform API in Office.js: a rotated geometric triangle whose tip is
      // offset onto (n.x, n.y) about the box centre — see arrowheadBox.
      /**
       * Without rotation there is NO arrowhead to draw. `arrowheadBox` (src/core/geometry.ts) computes the box FROM the rotation, so
       * the tip lands on the target only once rotated; skipping the rotation would leave the triangle pointing up AND displaced by
       * `size` on two axes, a confidently wrong arrow (a CAGR arrow pointing up over a number that fell). So it is skipped and
       * traced, as `addWedgeFan` does. Below PowerPointApi 1.10 (most desktop Office, volume builds for good) this is the honest
       * outcome.
       */
      if (!canRotate()) {
        trace("draw", "cannot draw an arrowhead on this host", {
          name: n.name,
          needs: "PowerPointApi 1.10",
          consequence: "the arrow is omitted rather than drawn pointing the wrong way",
        });
        return [];
      }
      const frame = arrowheadFrame(n.x, n.y, n.size, n.angle);
      const shape = shapes.addGeometricShape(PowerPoint.GeometricShapeType.triangle, {
        left: dx + frame.left,
        top: dy + frame.top,
        width: frame.width,
        height: frame.height,
      });
      solidFill(shape.fill, n.fill);
      shape.lineFormat.visible = false;
      // Geometric 'triangle' points up (= -90° in scene terms).
      (shape as unknown as { rotation: number }).rotation = frame.rotation as number;
      if (n.name) shape.name = n.name;
      return [shape];
    }
  }
}

/**
 * A label's text as the host should receive it: its lines, one plain line feed
 * between them. The SVG and pptx sinks split at every spelling of a break
 * (`labelLines`: CR LF, VT, FF, NEL, LS, PS) and the layout sized the box for
 * that count; the raw text let PowerPoint count the breaks its own way.
 */
export function hostText(text: unknown): string {
  // And without what XML 1.0 forbids (control characters, lone surrogates, U+FFFE/FFFF),
  // which the other sinks strip through the same `xmlText` and Office.js would write as is.
  return xmlText(labelLines(text).join("\n"));
}

function addText(
  shapes: PowerPoint.ShapeCollection,
  n: TextNode,
  dx: number,
  dy: number,
  opts: InsertOptions,
): PowerPoint.Shape {
  const shape = shapes.addTextBox(hostText(n.text), {
    left: dx + n.x,
    top: dy + n.y,
    width: Math.max(4, n.w),
    height: Math.max(4, n.h),
  });
  shape.fill.clear();
  shape.lineFormat.visible = false;
  const tf = shape.textFrame;
  try {
    tf.wordWrap = false;
    tf.autoSizeSetting = PowerPoint.ShapeAutoSize.autoSizeNone;
    tf.leftMargin = 0;
    tf.rightMargin = 0;
    tf.topMargin = 0;
    tf.bottomMargin = 0;
    tf.verticalAlignment =
      n.valign === "top"
        ? PowerPoint.TextVerticalAlignment.top
        : n.valign === "bottom"
          ? PowerPoint.TextVerticalAlignment.bottom
          : PowerPoint.TextVerticalAlignment.middle;
  } catch {
    /* margin/alignment properties unavailable on this host */
  }
  const font = tf.textRange.font;
  font.size = officeFontPt(n.fontSize);
  font.color = officeHex(n.color);
  font.bold = !!n.bold;
  font.name = n.fontFamily ?? opts.fontFamily ?? DEFAULT_FONT;
  try {
    tf.textRange.paragraphFormat.horizontalAlignment =
      n.align === "left"
        ? PowerPoint.ParagraphHorizontalAlignment.left
        : n.align === "right"
          ? PowerPoint.ParagraphHorizontalAlignment.right
          : PowerPoint.ParagraphHorizontalAlignment.center;
  } catch {
    /* paragraph alignment unavailable */
  }
  if (n.name) shape.name = n.name;
  return shape;
}

/**
 * Approximate a pie wedge with a fan of rotated triangles — Office.js has no
 * adjustable pie geometry or freeform paths. Needs Shape.rotation (1.10);
 * older hosts get no wedge. A slice with a hole (`innerR`: doughnut, gauge,
 * sunburst ring, radar bar) is a fan of rectangles instead. `from` and
 * `count` are the pieces to draw, as in `addPolygonEdges`.
 */
function addWedgeFan(
  shapes: PowerPoint.ShapeCollection,
  n: WedgeNode,
  dx: number,
  dy: number,
  from: number,
  count: number,
): PowerPoint.Shape[] {
  const created: PowerPoint.Shape[] = [];
  /**
   * Every shape in the fan is rotated, so on a host without 1.10 there is no fan to draw. Checked ONCE, up front: gated rather than
   * wrapped, because the rejection would otherwise land on the shared sync (see canRotate). And it is traced: a pie, doughnut,
   * sunburst or gauge below PowerPointApi 1.10 would otherwise insert with its title, legend and labels and NO SLICES, silently.
   * Unlike the diagonal-line case in `addSegment` there is no rotation-free way to draw a wedge, so the remedy (refuse the insert, or
   * fall back to the picture path) is a product decision; whether the failure is silent is not.
   */
  if (!canRotate()) {
    if (from === 0)
      trace("draw", "cannot draw a pie wedge on this host", {
        name: n.name,
        needs: "PowerPointApi 1.10",
        consequence: "the chart inserts with no slices",
      });
    return created;
  }
  const cx = dx + n.cx;
  const cy = dy + n.cy;
  const span = n.endAngle - n.startAngle;
  // Adaptive fan density (chord sagitta under ~0.5pt), capped — see wedgeFanSteps.
  const { steps } = wedgeFanSteps(n.r, span, n.innerR);
  const annular = n.innerR > 0;
  // The wide triangles under the fan come first, as pieces 0 to `under - 1`.
  const under = wedgeUnderlays(n.r, span, n.innerR).length;
  for (let i = from; i < Math.min(under + steps, from + count); i++) {
    // Where each shape of the fan goes is `wedgeFanFrame`'s, which is also what
    // says where a chart's anchor is when its first node is a wedge.
    const fan = i - under;
    const { mid, left, top, width, height } =
      fan < 0 ? wedgeUnderlayFrame(n, i, dx, dy) : wedgeFanFrame(n, fan, dx, dy);
    try {
      const shape = shapes.addGeometricShape(
        annular ? PowerPoint.GeometricShapeType.rectangle : PowerPoint.GeometricShapeType.triangle,
        { left, top, width, height },
      );
      solidFill(shape.fill, n.fill);
      shape.lineFormat.visible = false;
      // Unrotated the rectangle's height / the triangle's base points south
      // (180° in wedge terms); rotate so it runs along `mid`.
      (shape as unknown as { rotation: number }).rotation = annular ? mid : mid - 180;
      if (n.name) shape.name = fan < 0 ? `${n.name}-u${i}` : `${n.name}-f${fan}`;
      created.push(shape);
    } catch {
      /* rotation unsupported — skip the fan on this host */
      break;
    }
  }
  // Best-effort slice outline: the two radial boundary edges as thin rectangles
  // in the stroke colour (stroking every fan seam would web the slice). This
  // reproduces think-cell's thin separators between adjacent slices. Drawn as
  // rotated rectangles, not addLine, since a line's bounding box can't encode a
  // diagonal's direction.
  if (n.stroke && span < 359.9) {
    const eInner = annular ? n.innerR : 0;
    const eLen = n.r - eInner;
    const eMidR = (eInner + n.r) / 2;
    const sw = n.strokeWidth ?? 1;
    // They come after the fan, as the two pieces that follow it.
    const next = under + steps;
    for (const ang of [n.startAngle, n.endAngle].filter((_, k) => next + k >= from && next + k < from + count)) {
      const c = polar(cx, cy, eMidR, ang);
      try {
        const edge = shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
          left: c.x - sw / 2,
          top: c.y - eLen / 2,
          width: sw,
          height: eLen,
        });
        solidFill(edge.fill, n.stroke);
        edge.lineFormat.visible = false;
        (edge as unknown as { rotation: number }).rotation = ang;
        if (n.name) edge.name = `${n.name}-edge`;
        created.push(edge);
      } catch {
        /* rotation unsupported — skip the separator */
      }
    }
  }
  return created;
}
