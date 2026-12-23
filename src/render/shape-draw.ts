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
import { arrowheadFrame, dashKind, polar, segmentShape, symbolPreset, wedgeFanSteps } from "../core/geometry";
import { wedgeFanFrame } from "./fan-geometry";
import { alphaOf, toHex6 } from "../core/color";
import type { NodeChange } from "../core/scene-diff";
import { trace } from "../core/trace";
import type { InsertOptions } from "./render-types";
import { canRotate, supports } from "./host-support";
import { xmlText } from "./svg";

const DEFAULT_FONT = "Segoe UI";

/**
 * Set the accessible alt text on the shape that stands for the chart.
 *
 * `Shape.altTextDescription` is PowerPointApi **1.10** — assigning it on an
 * older host is a queued command the host rejects at the NEXT sync, and a sync
 * carries more than this: the grouping, or the config tag. So it is gated
 * rather than merely wrapped, because losing a chart's group (or its
 * re-editability) to gain alt text is the wrong trade.
 */
export function applyAltText(shape: PowerPoint.Shape, opts: InsertOptions): void {
  if (!wantsAltText(opts)) return;
  try {
    const a = shape as unknown as { altTextDescription?: string; altTextTitle?: string };
    // Through `xmlText`, the rule the SVG, ooxml and pptx sinks share: Office.js writes the
    // string into the part as it is, and a character XML 1.0 forbids corrupts the slide.
    if (opts.altText) a.altTextDescription = xmlText(opts.altText);
    if (opts.altTitle) a.altTextTitle = xmlText(opts.altTitle);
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
 * Draw one straight segment as a native shape, in absolute slide coordinates.
 *
 * PowerPoint's addLine takes only a bounding box, so it can't tell an up-right
 * line from a down-right one — and a zero-thickness box makes the web host
 * substitute a default and draw a giant diagonal. Three cases:
 *
 * - Axis-aligned (baselines, gridlines, connectors, value lines): addLine with
 *   the near-zero dimension clamped. The box is unambiguous.
 * - Dashed diagonal (scatter trend lines, forecast segments, pie breakout
 *   connectors): a real line shape, the only kind that can carry a native dash.
 *   addLine draws the box's top-left→bottom-right diagonal and the lineInverse
 *   geometry draws top-right→bottom-left, so between them the direction is
 *   explicit rather than guessed.
 * - Solid diagonal (line-chart series, the common case): a thin rotated
 *   rectangle, which is direction-correct on every host.
 */
/**
 * Draw a RANGE of a polygon's edges. No freeform paths in Office.js, so the
 * outline becomes connected line segments (translucent fills degrade to
 * outline-only in PowerPoint). These go through addSegment like any other line —
 * passing each edge's bounding box straight to addLine mirrored every up-right
 * edge and gave horizontal ones a zero-height box.
 *
 * The range exists because a single polygon can be far bigger than one batch: a
 * violin body is one node but 82 edges, i.e. 82 shapes. Each edge is an
 * independent shape with no ordering constraint, so the renderer splits them
 * across syncs rather than handing the host 82 at once (see renderShapesChunked).
 */
export function addPolygonEdges(
  shapes: PowerPoint.ShapeCollection,
  n: PolygonNode,
  dx: number,
  dy: number,
  from = 0,
  count = Number.POSITIVE_INFINITY,
): PowerPoint.Shape[] {
  const created: PowerPoint.Shape[] = [];
  const pts = n.points;
  const end = Math.min(pts.length, from + count);
  for (let i = from; i < end; i++) {
    const a = pts[i];
    const b = pts[(i + 1) % pts.length];
    created.push(
      addSegment(shapes, dx + a.x, dy + a.y, dx + b.x, dy + b.y, {
        stroke: n.stroke ?? n.fill ?? "#000000",
        strokeWidth: n.strokeWidth,
        name: n.name ? `${n.name}-e${i}` : undefined,
      }),
    );
  }
  return created;
}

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
  // `dashKind` answers `none` for an array that specifies no dash, which is what
  // the preview has always drawn for one. Guarding on `s.dash` being TRUTHY put
  // a dotted line in the deck where the preview drew it solid — `[]` is truthy.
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
   * A rotated rectangle cannot carry a dash style, so a dashed line has to be a
   * real line shape. Same question as `setDash` asks, for the same reason: `[]`
   * is truthy and was forcing this branch for a line that is not dashed.
   *
   * AND A HOST THAT CANNOT ROTATE BELONGS HERE TOO, which is the whole of a bug
   * this drew on every build below PowerPointApi 1.10. The rectangle path ended
   * `if (canRotate()) rect.rotation = …`, so where rotation was unavailable the
   * rectangle was still created — right length, right midpoint — and left LYING
   * FLAT. Every diagonal in a line chart, every scatter trend line and every
   * radar outline came out as a stack of horizontal bars. That is worse than
   * drawing nothing: a missing line reads as missing, a horizontal one reads as
   * data.
   *
   * Nothing new is needed. This branch already draws a true diagonal without
   * rotating anything — `addLine` for a down-right slope, `lineInverse` for an
   * up-right one — because that is what it has always done for dashed lines. The
   * host that could not rotate was simply never sent here.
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
 * A colour Office.js will accept. `setSolidColor` / `lineFormat.color` validate
 * only a 6-digit `#RRGGBB` or a named HTML colour — but the engine's allow-list
 * also passes rgb()/hsl()/3-digit/8-digit forms, which would mis-render or be
 * dropped. Colour NAMES the CSS table knows go through verbatim, since Office
 * knows the same ones; everything else — including a bare word that is not a
 * colour at all — normalises to `#RRGGBB`.
 */
/**
 * A point size PowerPoint will accept, enforced where it is WRITTEN.
 *
 * The third sink again, and the same argument the skill's `fontPt` already
 * makes about its own bytes: `font.size` was assigned straight from the scene
 * node here, unchecked, where the pptx sink clamps to OOXML's `ST_TextFontSize`
 * (1pt to 4000pt) and the SVG sink at least substitutes for a non-finite value.
 *
 * It is the worst of the three places to be missing it. A rejected property
 * THROWS, and a throw inside a draw batch takes the batch's other work with it
 * — on this host that includes the config tag, so the user gets a chart that is
 * not re-editable, or no chart at all. A clamped label is merely small.
 *
 * The engine clamps `style.fontSize` on the way in and its layouts now floor
 * every fitted label, so nothing should arrive out of range. That is exactly
 * what was true of the other two sinks when each of them was found to need one.
 */
export const officeFontPt = (v: number): number => (Number.isFinite(v) ? Math.min(4000, Math.max(1, v)) : 12);

export const officeHex = (color: string): string => {
  // The THIRD colour sink, and the one that runs in a real PowerPoint. The
  // other two — `src/core/color.ts` and the skill's `pptx-paint.mjs` — each had
  // the same hole independently: a palette of NUMBERS threw
  // `color.trim is not a function`. Here it would take down a live insert, on
  // the path a user is actually standing on, for a config that came out of the
  // JSON box or a shape tag written in another deck.
  //
  // `toHex6` handles anything unrecognised already, so a non-string just needs
  // to reach it rather than die on the way.
  const raw = typeof color === "string" ? color.trim() : "";
  // `transparent` is a colour NAME and Office.js is not one of the things
  // that knows it: `setSolidColor("transparent")` is rejected, and
  // the shape is left with whatever fill it had. It carries alpha 0 through
  // `alphaOf`, so the concrete value here is never seen — it only has to be
  // something the host accepts.
  if (/^transparent$/i.test(raw)) return "#ffffff";
  // ALWAYS #RRGGBB, never a colour name. A name used to go to the host as written
  // (`steelblue`) on the reasoning that Office.js knows the CSS names. It knows some
  // of them, in some spellings: "RED", "grey" and "rebeccapurple" are CSS and were
  // handed over verbatim, and a name the host does not take is rejected INSIDE the draw
  // batch, which takes the whole chart with it. `toRgb` carries the CSS table, so the
  // name is resolved here and the host is only ever sent a form it always accepts. A
  // word that is no colour at all (`banana`, `constructor`) falls to the mid grey
  // `toHex6` gives anything unreadable.
  return toHex6(raw);
};

/**
 * Set a solid fill, splitting any alpha (8-digit hex, rgba/hsla) off into
 * `fill.transparency` (PowerPointApi 1.4, the pinned set) so a translucent colour
 * authored in the config matches the SVG preview and the skill's pptx instead of
 * being dropped.
 *
 * `replacing` is for a shape that already has a fill, and it is the other half
 * of the sentence above. A NEW shape starts opaque, so an opaque colour needs no
 * transparency write and gets none; a shape being RECOLOURED may have been drawn
 * translucent, and `setSolidColor` is documented only as "sets the fill to a
 * uniform color" — nothing says it clears an alpha already there. Without the
 * write a series moved from `#1f77b480` to `#1f77b4` kept half its opacity, the
 * differ filed the change under `fill`, and the new fingerprint vouched for a
 * shape that was never made opaque. Written only on the in-place route, so what
 * a new shape is sent is exactly what it was.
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
 * Set a line/border colour AND its alpha. addSegment used to set a line's colour
 * with a bare hex (dropping any alpha) while its rotated-rect fallback went
 * through solidFill (which kept the alpha) — so one series colour rendered at two
 * different opacities depending on segment slope. Routing both through this keeps
 * them consistent, and picks up the rgb()/hsl()/3-digit forms too.
 *
 * `replacing` is the same switch `solidFill` has, for the same reason: an outline
 * recoloured in place keeps whatever alpha it was drawn with unless it is told 0.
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
 * Write a changed node onto the shape that already draws it.
 *
 * The other half of `planSceneUpdate`: the planner decides which shapes a
 * change can be applied to, and this applies it. Only `rect`, `text`, `line` and
 * `arrowhead` reach here, because they are the only kinds whose whole drawn
 * appearance is a closed set of property writes (a line and an arrowhead are a
 * box and a rotation, from the same functions the adders use) — everything else
 * has geometry baked at creation with no freeform path to edit afterwards.
 *
 * MUST set every property `addNode` sets for the same kind, and that is not a
 * style note. A property the adder writes and this one does not is a chart that
 * looks right when first drawn and wrong after an edit — a bar that keeps its
 * old colour, a label that keeps its old font — with nothing in any log to say
 * so, because from the host's point of view the update succeeded. The two are
 * held in lockstep by a source scan in `test/office-render.test.ts`; if you add
 * a line to one of the adders, that test will name the one you forgot.
 *
 * Queues only. The caller owns the sync, so a whole chart's changed shapes go
 * out in one batch and a refusal takes the fallback rather than half a chart.
 */
/**
 * Write a changed node onto the shape already drawing it.
 *
 * `parts` names the property groups that actually differ; omit it and every
 * property is written, which is what this did unconditionally until
 * 2026-08-29 and is still the right answer for any caller without a diff.
 *
 * WHY IT MATTERS. The host's own statement list puts ONE text node at roughly
 * twenty statements. A retitle changes one string and was sending all twenty;
 * `same scale across the deck` moves eighteen nodes of twenty-four and was
 * sending some three hundred and sixty statements to change seventy-two
 * numbers. `planSceneUpdate` holds both scenes and therefore already knows
 * which of the twenty are stale — this just stops sending the rest.
 *
 * The frame constants (`wordWrap`, `autoSizeSetting`, the four margins) ride
 * with `box` rather than having a group of their own. Nothing in a scene can
 * change them, so a group keyed on them would never fire — but they are what
 * make a text box's geometry mean what the layout intended, so a node whose
 * geometry moves rewrites them and a pure retitle does not.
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
    // The adders write onto a shape that was just made, and this writes onto one
    // that has a past. Two things a fresh shape never needs follow from that:
    //
    //   - the fill's alpha is written even when it is 0 (`solidFill`'s
    //     `replacing`), or a bar recoloured from translucent to opaque stays
    //     translucent;
    //   - the outline is switched ON before it is coloured. A new rectangle
    //     starts with its outline showing, so `addNode` never says so; but an
    //     actual-scenario column is drawn with no stroke and gets
    //     `lineFormat.visible = false`, and this branch is how it becomes a plan
    //     or forecast column. Colour and weight alone left it hidden on the
    //     fake, and nothing on record shows a host turning it back on.
    //
    // The lockstep scan in `test/office-render.test.ts` only asks that every
    // property the adder writes is written here too, so it could not see either.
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
    // The name every time, and it is one statement against the eight above. It
    // is how the NEXT update finds this shape at all, so a run that skipped it
    // would save nothing measurable and could cost the chart its mapping.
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
  // The string itself. `addTextBox` takes it as an argument, so this is the one
  // write with no counterpart in the adder's body — and it is the whole point
  // of the fast path: a retitle changes one node, and this is the line that
  // applies it.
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
 * Write a changed line segment onto the shape that draws it: the box
 * `segmentShape` gives `addSegment`, and the rotation when it has one.
 *
 * The planner has already vouched that this segment is the same KIND of shape as
 * before (`segmentChangeInPlace`), so the colour goes where `addSegment` put it:
 * the fill of a rotated rectangle, the outline of a line. The weight likewise: a
 * rectangle's is its height, in the box; a line's is `lineFormat.weight`. The dash
 * is not written, because it cannot have changed.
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

export function addNode(
  shapes: PowerPoint.ShapeCollection,
  n: SceneNode,
  dx: number,
  dy: number,
  opts: InsertOptions,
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
       * AND THE HOST'S ENUM IS NOT OUR TABLE'S.
       *
       * `symbolPreset` guards a name missing from OUR table. Nothing guarded a
       * name missing from the HOST's: the lookup hands back `undefined`, which
       * `addGeometricShape` accepts and draws as a shape with no geometry —
       * invisible on the slide, and impossible to explain from the file
       * afterwards. The fake's `GeometricShapeType` is a throwing Proxy for
       * exactly this reason; a real host has no such courtesy.
       *
       * It stopped being hypothetical when the hex tile map moved onto
       * `hexagon`: a shipped chart now rests on one of these names existing, on
       * a node kind no round has ever drawn. `named-preset-resolves` asks the
       * host directly; this makes the bad answer survivable rather than silent,
       * by falling back to the one preset every host has and SAYING so.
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
      return addWedgeFan(shapes, n, dx, dy);
    case "polygon":
      return addPolygonEdges(shapes, n, dx, dy);
    case "text":
      return [addText(shapes, n, dx, dy, opts)];
    case "arrowhead": {
      // No freeform API in Office.js: a rotated geometric triangle whose tip is
      // offset onto (n.x, n.y) about the box centre — see arrowheadBox.
      /**
       * AND WITHOUT ROTATION THERE IS NO ARROWHEAD TO DRAW, which the old
       * comment here got wrong in a way that mattered.
       *
       * It said an ungated host "stays axis-aligned", as though the only loss
       * were the angle. `arrowheadBox` (src/core/geometry.ts:67) computes the
       * box FROM the rotation — `bx = x - (s/2)*sin(rad)` — so the tip lands on
       * the target only ONCE ROTATED. Skip the rotation and the offset is still
       * applied: the triangle points up AND sits displaced by `size` in two
       * axes.
       *
       * A CAGR or difference arrow that points up whatever it measured is a
       * bridge saying growth where the number fell. A missing arrow reads as
       * missing; a confidently wrong one reads as data.
       *
       * So it is skipped and traced, exactly as `addWedgeFan` does one screen
       * below. Below PowerPointApi 1.10 — most desktop Office, and volume
       * builds for good — this is the honest outcome, and unlike the wedge it
       * used to happen in total silence.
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
 * older hosts get no wedge. Doughnut holes are separate ellipse nodes
 * emitted by the layout, so wedges here are always full slices.
 */
function addWedgeFan(shapes: PowerPoint.ShapeCollection, n: WedgeNode, dx: number, dy: number): PowerPoint.Shape[] {
  const created: PowerPoint.Shape[] = [];
  /**
   * Every shape in the fan is rotated, so on a host without 1.10 there is no fan
   * to draw. Checked ONCE, up front: gated rather than wrapped, because the
   * rejection would otherwise land on the shared sync — see canRotate.
   *
   * AND IT IS TRACED, because until 2026-08-30 this was the quietest failure in
   * the product. A pie, doughnut, sunburst or gauge on any build below
   * PowerPointApi 1.10 — most desktop Office, and volume-licensed builds for
   * good — inserted a chart with its title, its legend, its labels and NO
   * SLICES, and said nothing anywhere. `docs/MANUAL.md` promised the opposite:
   * "missing capabilities degrade gracefully — charts still insert".
   *
   * Unlike the diagonal-line case in `addSegment`, there is no rotation-free way
   * to do this: a wedge cannot be built from axis-aligned shapes, which is why
   * the fan exists at all. So the remedy is a product decision — refuse the
   * insert with a message, or fall back to the picture path this engine already
   * has — and it is recorded as one in `docs/BACKLOG.md`. What is NOT a decision
   * is whether the failure should be silent.
   */
  if (!canRotate()) {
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
  const { steps } = wedgeFanSteps(n.r, span);
  const annular = n.innerR > 0;
  for (let i = 0; i < steps; i++) {
    // Where each shape of the fan goes is `wedgeFanFrame`'s, which is also what
    // says where a chart's anchor is when its first node is a wedge.
    const { mid, left, top, width, height } = wedgeFanFrame(n, i, dx, dy);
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
      if (n.name) shape.name = `${n.name}-f${i}`;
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
    for (const ang of [n.startAngle, n.endAngle]) {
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
