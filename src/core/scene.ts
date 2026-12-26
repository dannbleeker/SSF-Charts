/**
 * Renderer-agnostic scene graph. Layouts emit these nodes; the SVG renderer
 * (preview/tests) and the Office.js renderer (native PowerPoint shapes)
 * consume them. Coordinates are in points, origin top-left.
 *
 * ── Renderer parity contract ────────────────────────────────────────────────
 * Three renderers consume this graph: SVG (src/render/svg.ts), Office.js
 * (src/render/powerpoint.ts, the live add-in), and PptxgenJS
 * (skill/scripts/render-pptx.mjs, the headless skill). SVG is the reference —
 * it can draw anything — so where the two PowerPoint renderers differ it is
 * because Office.js and OOXML presets cannot express what SVG can. The
 * divergences are intentional; each is noted on the field or kind it affects so
 * a later change does not "fix" an approximation into a regression:
 *
 *  - Pattern fills (rect.pattern): SVG only; solid elsewhere.
 *  - Polygon fills (polygon.fill/fillOpacity): SVG + pptx custGeom; Office.js
 *    has no freeform fill and degrades to the stroked outline.
 *  - Wedge geometry: SVG + pptx draw the exact arc; Office.js approximates with
 *    a triangle/rectangle fan (no adjustable pie geometry).
 *  - Dash arrays (line.dash): SVG honours the exact array; the PowerPoint
 *    renderers expose enums, so they map to the nearest native style via
 *    `dashKind` (dotted → roundDot/sysDot, else dash) rather than the exact rhythm.
 *    WHETHER a line is dashed at all is not approximate, and all three sinks must
 *    answer it the same way — they ask `dashKind`, which returns `none` for an
 *    array carrying no positive finite length. Do not re-guard on `dash` being
 *    truthy at a call site: `[]` is truthy, and that divergence drew a solid line
 *    in the preview and a dotted one in both decks.
 *  - TEXT alpha (text.color carrying one, e.g. `#0b0b0b80` or an `rgba()`):
 *    SVG and pptx honour it — pptxgenjs takes the same 0-100 transparency on a
 *    text run as on a shape — and Office.js cannot: `font.color` is a hex
 *    string with nowhere to put an alpha, so the live add-in draws such a label
 *    OPAQUE. Fills and strokes honour their alpha in all three, so this is the
 *    one paint channel that does not, and it is a host limit rather than a
 *    choice. Muted ink is how a chart de-emphasises a label, so a chart using
 *    it reads as flatter in the add-in than in the preview or the skill's deck.
 *  - Chevron point depth and arrowhead proportions: SVG draws its own geometry;
 *    the PowerPoint renderers name a native preset whose default proportions
 *    differ slightly (see the notes on those kinds). Reproducing the preset
 *    geometry exactly is not verifiable without a PowerPoint rasteriser, so the
 *    preview approximates a shape the deck draws natively — deliberately, the
 *    same call made for the rejected star5 marker.
 * ────────────────────────────────────────────────────────────────────────────
 */

export interface RectNode {
  kind: "rect";
  x: number;
  y: number;
  w: number;
  h: number;
  fill: string;
  stroke?: string;
  strokeWidth?: number;
  /** Hatch/dot pattern overlaid on the fill (SVG renderer; solid elsewhere). */
  pattern?: "diagonal" | "crosshatch" | "dots" | "horizontal";
  name?: string;
}

export interface PolygonNode {
  kind: "polygon";
  points: { x: number; y: number }[];
  /** Fill color; rendered translucent via fillOpacity in SVG. PowerPoint
   * live add-in (Office.js) degrades to the stroked outline only; the skill's pptx fills it. */
  fill?: string;
  fillOpacity?: number;
  stroke?: string;
  strokeWidth?: number;
  name?: string;
}

export interface LineNode {
  kind: "line";
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  stroke: string;
  strokeWidth?: number;
  /**
   * Dash pattern in points, e.g. [2, 2]. SVG renders the exact array; the
   * PowerPoint renderers have only an enum of named styles, so they collapse it
   * to the nearest one via `dashKind` (a dotted [1.5,1.5] stays dotted;
   * everything else is a dash). The rhythm is approximate in the deck by design.
   *
   * An array with no positive finite length (`[]`, `[0, 0]`, `[-5, -5]`, `[NaN]`)
   * means NOT DASHED in every sink — ask `dashKind`, never `if (n.dash)`.
   */
  dash?: number[];
  name?: string;
}

export interface TextNode {
  kind: "text";
  /** Bounding box; alignment applies within it. */
  x: number;
  y: number;
  w: number;
  h: number;
  text: string;
  fontSize: number;
  color: string;
  bold?: boolean;
  align: "left" | "center" | "right";
  valign: "top" | "middle" | "bottom";
  fontFamily?: string;
  name?: string;
}

export interface EllipseNode {
  kind: "ellipse";
  cx: number;
  cy: number;
  rx: number;
  ry: number;
  fill: string;
  stroke?: string;
  strokeWidth?: number;
  name?: string;
}

/**
 * Pie/doughnut wedge. Angles in degrees, 0 = 12 o'clock, clockwise.
 * SVG renders an exact path; PowerPoint approximates with a triangle fan
 * (Office.js exposes no adjustable pie geometry).
 */
export interface WedgeNode {
  kind: "wedge";
  cx: number;
  cy: number;
  r: number;
  /** Inner radius for doughnuts; 0 for pies. */
  innerR: number;
  startAngle: number;
  endAngle: number;
  fill: string;
  stroke?: string;
  strokeWidth?: number;
  name?: string;
}

/**
 * Process-flow chevron / pentagon-arrow (PowerPoint's chevron & homePlate).
 * SVG draws the arrow with its notch at a fixed fraction of the height; the
 * PowerPoint renderers name the native chevron/homePlate preset, whose own
 * default point depth differs slightly — so the arrow's point is a touch
 * deeper/shallower in the deck than the preview. Intentional (see the parity
 * contract at the top): the preset can't be matched pixel-for-pixel here.
 */
export interface ChevronNode {
  kind: "chevron";
  x: number;
  y: number;
  w: number;
  h: number;
  fill: string;
  /** First step in a flow has a flat left edge (homePlate), the rest are chevrons. */
  flatLeft?: boolean;
  name?: string;
}

/**
 * Filled marker symbol centred on (cx, cy), inscribed in a `2*size` square.
 *
 * Shape is an encoding channel that survives what color does not: greyscale
 * printing and red-green color blindness both flatten a palette, and a deck
 * gets printed. A PolygonNode would render the same outline in SVG but
 * degrades to an unfilled outline in the live add-in (Office.js has no freeform fills),
 * so a symbol is its own kind: each shape maps to a native preset geometry
 * and stays filled in all three renderers. See `symbolPoints` / `SYMBOL_PRESET`.
 */
export interface SymbolNode {
  kind: "symbol";
  shape: SymbolShape;
  cx: number;
  cy: number;
  /** Half the box side, so it reads like an ellipse's radius. */
  size: number;
  fill: string;
  stroke?: string;
  strokeWidth?: number;
  name?: string;
}

/**
 * Filled triangle with tip at (x, y), pointing along `angle` (degrees, 0 = east,
 * clockwise). SVG draws a narrow isosceles triangle; the PowerPoint renderers
 * name the native `triangle` preset in a `2*size` square (see `arrowheadBox`),
 * which is a touch broader. The tip anchor and angle match across all three;
 * only the triangle's proportions differ, intentionally (see the parity contract).
 */
export interface ArrowheadNode {
  kind: "arrowhead";
  x: number;
  y: number;
  angle: number;
  size: number;
  fill: string;
  name?: string;
}

export type SceneNode =
  RectNode | LineNode | TextNode | EllipseNode | WedgeNode | ChevronNode | ArrowheadNode | PolygonNode | SymbolNode;

// Circle/wedge math lives in ./geometry (shared with the renderers); re-exported
// here so scene consumers (layouts) keep importing `polar` from the scene module.
export { polar } from "./geometry";
import { wedgeFanSteps, type SymbolShape } from "./geometry";
import { toRgb } from "./color";
export type { SymbolShape };

/**
 * Drop any node whose geometry is not a finite number.
 *
 * The scene is the contract between the chart engine and three renderers, and
 * "every coordinate is a real number" was a property it happened to have
 * rather than one it promised. The SVG renderer defends itself — every numeric
 * goes through `num()` — but the two PowerPoint renderers do not, and they are
 * the ones that write a file. A `NaN` there lands in `addGeometricShape({left:
 * NaN, …})` and in OOXML as an EMU value, so the produced .pptx is one
 * PowerPoint may simply refuse to open. Nine chart kinds could do it, from
 * values a datasheet cell can hold (`1e308`, `5e-324`).
 *
 * DROPPED rather than zeroed. A node whose position could not be computed has
 * no right position to fall back to, and zeroing puts a stray bar in the
 * corner of the chart — wrong in a way that looks deliberate. Leaving it out
 * loses that one node and keeps the rest of the chart, which is what a reader
 * can actually interpret.
 *
 * A MISSING coordinate is not finite either. `allNumbersFinite` walks the numbers
 * a node HAS, so a field that is absent or `undefined` is a number it never meets:
 * an arrow with `y1: undefined` (a decoration indexed `columnTop[0.5]`) passed
 * this gate, and the SVG printed `y1="NaN"` where the two PowerPoint renderers
 * wrote an EMU of NaN. `REQUIRED_NUMBERS` names the fields each kind cannot be
 * drawn without, and a node lacking one is dropped like any other that cannot be
 * placed.
 *
 * For a valid config this drops nothing, so it is a floor and not a filter.
 */
export function finiteNodes(nodes: SceneNode[]): SceneNode[] {
  return nodes.filter(isDrawableNode);
}

/** The test `finiteNodes` keeps a node by, for one node. */
export function isDrawableNode(n: SceneNode): boolean {
  return allNumbersFinite(n) && hasRequiredNumbers(n) && !degeneratePolygon(n);
}

/** The keys of node type `N` that are a required `number`: not optional, not a string or a list. */
type RequiredNumberKeys<N> = {
  [K in keyof N]-?: undefined extends N[K] ? never : N[K] extends number ? K : never;
}[keyof N];

/**
 * The numbers each kind cannot be drawn without, as a map from kind to field.
 *
 * Typed so that it cannot go stale in either direction: a field added to a node
 * interface is a missing property here, and one renamed or removed is an unknown
 * one, both at compile time. A polygon's numbers live in its point list, which
 * `hasRequiredNumbers` reads directly. The OPTIONAL fields (`strokeWidth`, `dash`,
 * `fillOpacity`) are absent from every list on purpose: leaving one out is how a
 * node says "the default", and only a number that IS there has to be finite, which
 * `allNumbersFinite` already asks.
 */
const REQUIRED_NUMBERS: {
  [K in SceneNode["kind"]]: Record<RequiredNumberKeys<Extract<SceneNode, { kind: K }>>, true>;
} = {
  rect: { x: true, y: true, w: true, h: true },
  polygon: {},
  line: { x1: true, y1: true, x2: true, y2: true },
  text: { x: true, y: true, w: true, h: true, fontSize: true },
  ellipse: { cx: true, cy: true, rx: true, ry: true },
  wedge: { cx: true, cy: true, r: true, innerR: true, startAngle: true, endAngle: true },
  chevron: { x: true, y: true, w: true, h: true },
  symbol: { cx: true, cy: true, size: true },
  arrowhead: { x: true, y: true, angle: true, size: true },
};

/** Does the node carry a real number in every field its kind is drawn from? */
function hasRequiredNumbers(n: SceneNode): boolean {
  // A kind this table does not know is not the table's to judge: it never was,
  // and a scene is built by code that cannot name one outside the union.
  const need = REQUIRED_NUMBERS[n.kind];
  if (!need) return true;
  const fields = n as unknown as Record<string, unknown>;
  for (const key of Object.keys(need)) if (typeof fields[key] !== "number") return false;
  return (
    n.kind !== "polygon" ||
    (Array.isArray(n.points) && n.points.every((p) => typeof p?.x === "number" && typeof p?.y === "number"))
  );
}

/**
 * What `clipTextToFrame` does to ONE label: `null` when it fits and stays as it is, the shorter text it is cut
 * to, or `""` when it is dropped. Pure: it changes nothing, so the node budget can ask the same question of a
 * label that is still being built (see `end-pass.ts`) and the two cannot drift apart.
 */
export function clippedText(t: TextNode, width: number): string | null {
  // A label with no text at all goes the same way, whoever emptied it. The
  // layouts clip to their own marks before this runs, so a category name on a
  // narrow chart arrives here already reduced to "" — five of them on an
  // 80x60 line chart, 203 across the kind/frame/font sweep. Each is a text
  // box PowerPoint has to create, on a host where the cost of a draw grows
  // with the shapes already on the slide.
  if (!t.text) return "";
  const ink = textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - ink : t.align === "center" ? t.x + (t.w - ink) / 2 : t.x;
  if (x >= -0.5 && x + ink <= width + 0.5) return null;
  // The room in front of the anchor this node was positioned by. A centred
  // label may only grow to twice its distance from the nearer edge before one
  // side leaves the frame.
  const centre = t.x + t.w / 2;
  const room =
    t.align === "right" ? t.x + t.w : t.align === "center" ? 2 * Math.min(centre, width - centre) : width - t.x;
  if (room <= 0) return "";
  // Through the shared walk — see `ellipsize`. This was its own copy of the
  // same loop, and it kept cutting emoji in half after the copy in
  // `clipToWidth` was fixed.
  return ellipsize(t.text, t.fontSize, !!t.bold, room) || "";
}

/**
 * Text clipped to what the chart can actually hold — the backstop under every
 * layout's own fitting.
 *
 * A label is drawn at whatever size its layout chose, in a box that layout sized
 * from the frame, and neither PowerPoint renderer wraps or clips a text box. So
 * any label wider than the room in front of it draws straight off the chart:
 * invisible in a picture-mode render, and lying across whatever sits beside the
 * chart on a slide.
 *
 * At a thumbnail frame that was not a corner case but the normal outcome — 18 of
 * the 25 kinds put ink outside their own frame at 120x90, by as much as 124pt on
 * a 120pt-wide chart. Most of it came from a handful of SHARED nodes (the title,
 * the footnote, the series labels) and each is now fitted where it is built,
 * which is better than clipping because shrinking keeps the whole word. This
 * catches what those did not, once, instead of in twenty-five layouts — the
 * per-site fixes stop being a list somebody has to finish.
 *
 * Only the horizontal axis: a label too TALL for its frame cannot be rescued by
 * shortening it, and the layouts that had that problem now reserve for it.
 *
 * Clipped from the anchor the node was placed by, so alignment is preserved: a
 * left-aligned label keeps its left edge, a right-aligned one its right, a
 * centred one its centre. A label already inside the frame is returned
 * untouched and byte-identical, which is why no snapshot moves.
 */
export function clipTextToFrame<T extends SceneNode>(nodes: T[], width: number): T[] {
  /**
   * A label the clip empties is DROPPED, not left in place carrying "".
   *
   * An empty text node draws no ink and is still a shape: it keeps the origin
   * the layout gave it, and the only labels this walk can empty are the ones
   * whose anchor is already outside the frame — 5pt left of a 60x300 doughnut,
   * 27pt right of an 80x60 tilemap. So the pass that exists to keep ink inside
   * the chart was itself the last thing putting a node outside it, and the
   * overflow gate reads that node exactly as it reads any other.
   */
  const dropped = new Set<T>();
  for (const n of nodes) {
    if (n.kind !== "text") continue;
    const t = n as unknown as TextNode;
    const cut = clippedText(t, width);
    if (cut === null) continue;
    if (cut) t.text = cut;
    else dropped.add(n);
  }
  return dropped.size ? nodes.filter((n) => !dropped.has(n)) : nodes;
}

/**
 * A polygon with nothing to draw — and the hole this gate had.
 *
 * `allNumbersFinite` asks whether every number in a node is finite, and an
 * EMPTY point list satisfies that trivially: there are no numbers to fail. So a
 * polygon carrying `points: []` sailed through a filter whose whole job is to
 * keep un-openable files from being written, and then broke exactly the
 * renderer the filter exists to protect. `pptx-paint.mjs` takes the polygon's
 * bounding box with `Math.min(...xs)`, which is `Infinity` for no points, and
 * writes `x="Infinity"` into the OOXML — not a number, not an Int64, and
 * Microsoft's own validator rejects the deck.
 *
 * Found by rendering 3033 hostile configs through the skill's headless
 * renderer: `{kind: "radar", data: {}}` lays out its grid rings before it knows
 * it has no axes, and emits two of them empty.
 *
 * Two points, not one, because a polygon is a closed path: one point has no
 * edges and cannot be a shape either. The rest of the chart is kept, which is
 * the same trade the filter above already makes.
 */
function degeneratePolygon(n: SceneNode): boolean {
  return n.kind === "polygon" && (n.points?.length ?? 0) < 2;
}

/**
 * Every number in the node, a polygon's points and a line's dash included. Nothing else is walked: a colour out of a
 * hostile file can be an object of 100,000 fields, and it is on every node painted in it.
 */
function allNumbersFinite(n: SceneNode): boolean {
  for (const v of Object.values(n)) if (typeof v === "number" && !Number.isFinite(v)) return false;
  if (n.kind === "polygon") return (n.points ?? []).every((p) => Number.isFinite(p?.x) && Number.isFinite(p?.y));
  return n.kind !== "line" || !Array.isArray(n.dash) || n.dash.every((d) => Number.isFinite(d));
}

export interface Scene {
  width: number;
  height: number;
  nodes: SceneNode[];
  /**
   * Accessible name (the chart title) and a one-line text alternative
   * summarising the data. Emitted by the SVG renderer as `<title>`/`<desc>`
   * under `role="img"`, so a screen reader announces the chart instead of
   * silence. Set by buildChart; optional so hand-built scenes stay valid.
   */
  title?: string;
  desc?: string;
}

/** Node names that frame a chart without carrying a value: title, footnote, legends, axes, grid, lane bands, the baseline and series names. A category label is NOT chrome: a one-bar chart whose bar is zero draws only that. */
const CHROME_NAME =
  /^(title|footnote|legend|size-legend|value-axis|x-axis|y-axis|timeline|gridline|grid-|tick-|baseline|header-|hole-label|col-|row-|section-|series-label-)/;

/**
 * Whether a chart scene draws nothing a reader could read a value from: every node is chrome (title, footnote, legend, axis,
 * grid, baseline or series name). An all-zero, negative-only or all-blank pie, doughnut, treemap, sunburst or Mekko, a funnel
 * with no stages, a scatter with no points. A bar or line chart keeps its category
 * labels, so it is never refused. A node with no name counts as a mark.
 */
export function drawsNoMarks(scene: Scene): boolean {
  return scene.nodes.every((n) => typeof n.name === "string" && CHROME_NAME.test(n.name));
}

/**
 * How many NATIVE shapes a scene becomes on the Office.js host — NOT the node
 * count. A wedge fans out into `wedgeFanSteps` shapes (+2 stroke edges); a polygon
 * draws one line per edge. So a 10-node pie is ~50 shapes and a 10-node violin
 * ~250. This is the number the web shape budget cares about (counting nodes waved
 * both past it and the host choked) and the number the demo's contents table shows.
 */
export function estimateOfficeShapes(scene: Scene): number {
  let total = 0;
  for (const n of scene.nodes) {
    if (n.kind === "wedge") {
      const span = n.endAngle - n.startAngle;
      total += wedgeFanSteps(n.r, span).steps + (n.stroke && span < 359.9 ? 2 : 0);
    } else if (n.kind === "polygon") {
      total += n.points.length; // one line per edge, closed
    } else {
      total += 1;
    }
  }
  return total;
}

/**
 * A code point that takes a FULL em rather than the Latin average.
 *
 * CJK ideographs, kana, Hangul and the full-width forms are one em wide in any
 * font that has them. Charged at 0.54 they came out 46% narrow — "売上高" measured
 * 19.4pt at 12pt where the glyphs take 36 — and this feeds every clip, every
 * shrink-to-fit and every de-collision test in the engine. So a Japanese,
 * Chinese or Korean chart had its labels judged to fit where they do not, went
 * unclipped where it should have been cut, and carried overlaps no fit could
 * see. Half-width katakana (U+FF61-FF9F) is deliberately excluded: it is narrow,
 * which is the entire point of that block.
 *
 * THE EMOJI LINE USED TO START AT U+1F300 AND THE BMP ONES FELL OFF THE BOTTOM.
 * "emoji and pictographs" is the rule, and about forty emoji do not live in the
 * astral planes at all — they sit in Miscellaneous Symbols, Dingbats,
 * Miscellaneous Technical and Geometric Shapes, and they have the same
 * East_Asian_Width=Wide and Emoji_Presentation=Yes as their astral twins. So
 * the engine measured one em for 🌟 and 0.54 for ⭐, 🟢 and ✅, 🔴 and ❌ — the same
 * glyph size, charged two different ways, and a status label like "✅ On track"
 * came out 5.5pt narrow at 12pt: the same 46%-per-glyph error the CJK note above
 * describes, in the same direction (judged to fit where it does not).
 *
 * The ranges below are exactly UAX #11's Wide entries in the BMP outside the CJK
 * blocks already listed. AMBIGUOUS-WIDTH SYMBOLS ARE NOT HERE and must not be
 * added: ✓ (U+2713), ✗ (U+2717), ▴/▾ (U+25B4/U+25BE) and → really do render at a
 * Latin advance, and this engine draws all four itself — `buildCheckbox`'s
 * glyphs and the funnel's conversion markers would start measuring double.
 */
function fullWidth(cp: number): boolean {
  return (
    (cp >= 0x231a && cp <= 0x231b) || // ⌚⌛ — BMP emoji, East_Asian_Width=Wide
    (cp >= 0x23e9 && cp <= 0x23ec) ||
    cp === 0x23f0 ||
    cp === 0x23f3 ||
    (cp >= 0x25fd && cp <= 0x25fe) ||
    (cp >= 0x2614 && cp <= 0x2615) ||
    (cp >= 0x2648 && cp <= 0x2653) ||
    cp === 0x267f ||
    cp === 0x2693 ||
    cp === 0x26a1 ||
    (cp >= 0x26aa && cp <= 0x26ab) ||
    (cp >= 0x26bd && cp <= 0x26be) ||
    (cp >= 0x26c4 && cp <= 0x26c5) ||
    cp === 0x26ce ||
    cp === 0x26d4 ||
    cp === 0x26ea ||
    (cp >= 0x26f2 && cp <= 0x26f3) ||
    cp === 0x26f5 ||
    cp === 0x26fa ||
    cp === 0x26fd ||
    cp === 0x2705 ||
    (cp >= 0x270a && cp <= 0x270b) ||
    cp === 0x2728 ||
    cp === 0x274c ||
    cp === 0x274e ||
    (cp >= 0x2753 && cp <= 0x2755) ||
    cp === 0x2757 ||
    (cp >= 0x2795 && cp <= 0x2797) ||
    cp === 0x27b0 ||
    cp === 0x27bf ||
    (cp >= 0x2b1b && cp <= 0x2b1c) ||
    cp === 0x2b50 ||
    cp === 0x2b55 ||
    (cp >= 0x1100 && cp <= 0x115f) || // Hangul Jamo
    (cp >= 0x2e80 && cp <= 0x303e) || // CJK radicals, Kangxi, CJK punctuation
    (cp >= 0x3041 && cp <= 0x33ff) || // kana, Hangul compat, CJK compat
    (cp >= 0x3400 && cp <= 0x4dbf) || // CJK ext A
    (cp >= 0x4e00 && cp <= 0x9fff) || // CJK unified
    (cp >= 0xa000 && cp <= 0xa4cf) || // Yi
    (cp >= 0xac00 && cp <= 0xd7a3) || // Hangul syllables
    (cp >= 0xf900 && cp <= 0xfaff) || // CJK compat ideographs
    (cp >= 0xfe30 && cp <= 0xfe6f) || // CJK compat forms, small forms
    (cp >= 0xff00 && cp <= 0xff60) || // FULL-width forms — NOT ff61+, which are half
    (cp >= 0xffe0 && cp <= 0xffe6) ||
    (cp >= 0x1f300 && cp <= 0x1faff) || // emoji and pictographs
    (cp >= 0x20000 && cp <= 0x3fffd) // CJK ext B and beyond
  );
}

/**
 * A code point that takes NO advance width at all — a combining mark.
 *
 * A mark is drawn ON its base letter, not beside it, so "e" and "é" are
 * the same number of points wide and render as the same glyph. Charged the
 * Latin average they came out DOUBLE, and which of the two a label is made of
 * is not something the author chose: `"é"` is one code point in NFC and two in
 * NFD, and **macOS hands out NFD** — a category name pasted from a Mac
 * datasheet arrives decomposed, the same text a Windows paste delivers
 * composed.
 *
 * So the engine measured the same visible string two different ways depending
 * on where it was copied from, and every fit downstream followed: at 12pt on a
 * 120x90 frame the NFC title was drawn at 9.5pt and the NFD one at 9.0, a
 * treemap drew 4 labels composed and 2 decomposed, and a butterfly lost one.
 * 252 charts out of a 25-kind × 5-frame × 3-font sweep laid out differently
 * with no visible difference in their text. Over-measuring is the quieter
 * direction — it drops labels rather than spilling ink off the chart — which is
 * why it survived the CJK pass sitting right next to it.
 *
 * The blocks here are the Mn/Me (non-spacing and enclosing) marks a chart
 * actually meets: the Latin/Greek/Cyrillic diacritics NFD produces, the Hebrew
 * points, the Arabic harakat, the Thai vowel signs and tone marks, and the
 * combining blocks for symbols and half-marks. It is not the whole Unicode mark
 * table, the same way `fullWidth` above is not the whole East-Asian-width
 * table — both are lists of the ranges that reach a business chart.
 *
 * VARIATION SELECTORS (U+FE00-FE0F) ARE DELIBERATELY NOT HERE, though they are
 * Mn. `❤️` is U+2764 plus U+FE0F, and the selector is the only reason that pair
 * measures 1.08em — which is about right for the emoji it actually renders as,
 * where the base alone would be charged 0.54. Zeroing the selector would make
 * an emoji-presentation sequence measure half its glyph, which is the same
 * silent halving `charWidth` refuses for surrogate pairs just below.
 */
function zeroWidth(cp: number): boolean {
  return (
    (cp >= 0x0300 && cp <= 0x036f) || // Combining Diacritical Marks — what NFD makes
    (cp >= 0x0483 && cp <= 0x0489) || // Cyrillic combining
    (cp >= 0x0591 && cp <= 0x05bd) || // Hebrew points
    cp === 0x05bf ||
    cp === 0x05c1 ||
    cp === 0x05c2 ||
    cp === 0x05c4 ||
    cp === 0x05c5 ||
    cp === 0x05c7 ||
    (cp >= 0x0610 && cp <= 0x061a) || // Arabic marks
    (cp >= 0x064b && cp <= 0x065f) ||
    cp === 0x0670 ||
    (cp >= 0x06d6 && cp <= 0x06dc) ||
    (cp >= 0x06df && cp <= 0x06e4) ||
    cp === 0x06e7 ||
    cp === 0x06e8 ||
    (cp >= 0x06ea && cp <= 0x06ed) ||
    cp === 0x0e31 || // Thai vowel signs and tone marks
    (cp >= 0x0e34 && cp <= 0x0e3a) ||
    (cp >= 0x0e47 && cp <= 0x0e4e) ||
    (cp >= 0x1ab0 && cp <= 0x1aff) || // Combining Diacritical Marks Extended
    (cp >= 0x1dc0 && cp <= 0x1dff) || // Combining Diacritical Marks Supplement
    (cp >= 0x20d0 && cp <= 0x20f0) || // Combining marks for symbols
    (cp >= 0xfe20 && cp <= 0xfe2f) // Combining half marks
  );
}

/**
 * One code point's width, the unit `textWidth` sums.
 *
 * An ASTRAL code point that is NOT in the full-width set — a flag's two regional
 * indicators (U+1F1E6-1F1FF), a playing card, a mahjong tile, an enclosed
 * ideograph, a mathematical alphanumeric — is charged TWO narrow units, which is
 * the 1.08em it was worth back when this counted UTF-16 code units. That number
 * is kept deliberately: `textWidth`'s own note says a surrogate pair measured
 * ~1.08em "about right for a pictograph by accident", and halving it is the
 * silent regression that note exists to refuse.
 *
 * The rule has to live in ONE place because two accountings that disagree by a
 * factor of two is exactly what `ellipsize` was tripping over: it seeds a
 * running width from `textWidth` and subtracts this per dropped code point, so
 * the moment the two charge a code point differently the clip returns text
 * wider than the width it was asked to fit.
 */
function charWidth(cp: number, fontSize: number, bold: boolean): number {
  if (zeroWidth(cp)) return 0;
  if (fullWidth(cp)) return fontSize;
  return fontSize * (bold ? 0.58 : 0.54) * (cp > 0xffff ? 2 : 1);
}

/**
 * One UTF-16 unit that ends a line: LF, VT, FF, CR, NEL, U+2028 and U+2029. The
 * unit form of `LABEL_BREAK`, for the loops that already walk code units and
 * must not pay a regex per character.
 */
function isBreakUnit(c: number): boolean {
  return (c >= 10 && c <= 13) || c === 0x85 || c === 0x2028 || c === 0x2029;
}

/**
 * Every spelling of a line break a label can carry — CRLF as ONE break, then
 * LF, CR, VT, FF, NEL and the two Unicode separators.
 *
 * A datasheet cell takes Alt+Enter (CHAR(10)), Word and Outlook paste VT, an old
 * Mac export has a bare CR, and PowerPoint, the live add-in and the generated
 * deck all draw each of them as a line break. `0e9500f` made the SVG preview and
 * the headless deck draw those lines; it left the LAYOUT reading the string as
 * one run, so a two-line label was measured as one wide line and boxed as one
 * line tall. This is that splitter, moved out of `svg.ts` so the thing that draws
 * the lines and the thing that sizes them cannot disagree about where a line ends
 * (`skill/scripts/pptx-paint.mjs` carries the one other copy, because it ships
 * standalone in the skill zip).
 */
const LABEL_BREAK = /\r\n|[\n\r\v\f\u0085\p{Zl}\p{Zp}]/u;
/** The same break without the CRLF pairing: does the text hold ANY line break? */
const HAS_BREAK = /[\n\r\v\f\u0085\p{Zl}\p{Zp}]/u;
/**
 * Text no code point of which is a line break, a surrogate, a combining mark or full-width: printable ASCII and the
 * Latin-1 and Latin Extended letters up to U+02FF. Every code point of such text is one narrow unit, so its width is
 * `length * narrow * fontSize` and a cut takes off one equal width a character, which `textWidth` and `ellipsize`
 * would otherwise find out by asking four questions of each character (a 400-digit label read as 1e300 is the case:
 * 64 million of them for 32,768 labels).
 */
const ONE_UNIT_TEXT = /^[\x20-\x7e\xa0-\u02ff]*$/;
/** `LABEL_BREAK` as a capture group, so a split keeps each break as it was spelled. */
const LABEL_BREAK_KEPT = new RegExp(`(${LABEL_BREAK.source})`, "u");

/**
 * One line's pitch as a multiple of the font size — what the preview draws two
 * lines of a label apart, and so what a layout must reserve per extra line.
 *
 * An approximation, like the baseline offsets the single-line case uses (0.36
 * and 0.25 of the size): neither the SVG nor the layout can ask the host's font
 * for its metrics, and Segoe UI and Arial, the two faces in play, run from about
 * 1.15 to 1.33. It is exported so the box a layout reserves and the lines the
 * preview draws are one number.
 */
export const LINE_PITCH = 1.2;

/**
 * A label's LINES: its text split at every spelling of a line break.
 *
 * Trailing empty lines go — a text that ENDS in a break has no ink on its last
 * line, the preview and the deck drop it (pptxgenjs does not even split such a
 * text), and the box is not grown for it — and an empty line in the MIDDLE
 * stays, because it is a blank line the author typed and every sink draws the
 * gap. Always at least one entry, so `labelLines(x).length` is a line count that
 * is never zero.
 */
export function labelLines(text: unknown): string[] {
  const lines = String(text ?? "").split(LABEL_BREAK);
  while (lines.length > 1 && lines[lines.length - 1] === "") lines.pop();
  return lines;
}

/** How many lines a label draws on: 1 for any text with no break in it. */
export function lineCount(text: unknown): number {
  const s = typeof text === "string" ? text : String(text ?? "");
  return HAS_BREAK.test(s) ? labelLines(s).length : 1;
}

/** The most lines any of `texts` draws on — 1 for none at all. */
export function maxLineCount(texts: readonly unknown[]): number {
  let most = 1;
  for (const t of texts) most = Math.max(most, lineCount(t));
  return most;
}

/**
 * The height a label of `lines` lines needs BEYOND the one-line box its layout
 * already sizes, at `fontSize`: `(lines - 1)` more pitches. Exactly 0 for one
 * line, and the value is never computed from the font for it, so a label with no
 * break keeps every number it had to the last bit.
 */
export function extraLinesHeight(lines: number, fontSize: number): number {
  return lines > 1 ? (lines - 1) * fontSize * LINE_PITCH : 0;
}

/**
 * `text` cut to fit `maxW`, with an ellipsis — the ONE implementation.
 *
 * There were two, identical and thirty lines apart: `clipToWidth` in elements.ts
 * and the de-collision walk here. Both did `while (…textWidth(cut) > room) cut =
 * cut.slice(0, -1)`, and fixing the surrogate bug in one of them left the other
 * cutting emoji in half — which is precisely the "the fix was written and one
 * call site was missed" shape this repo keeps finding, made once more while
 * fixing an instance of it. One function, two callers, no third answer.
 *
 * LINEAR, where both of those were quadratic. `textWidth` is O(n) now that it
 * has to look at the characters, and calling it once per dropped character made
 * the walk O(n²): a 200-character title cost 40,000 character inspections, and a
 * table of long cells pays it per cell. This keeps a running width and subtracts
 * each dropped code point's own contribution, so the whole walk is one pass.
 */
export function ellipsize(text: string, fontSize: number, bold: boolean, maxW: number): string {
  const s = String(text ?? "");
  let w = textWidth(s, fontSize, bold);
  if (w <= maxW) return s;
  // Each LINE is cut to the room, not the text as a whole: the lines are drawn
  // one under another, so what has to fit is the widest of them, and cutting from
  // the END of the whole text would take the last line's characters off while the
  // line that is actually too wide stayed exactly as wide.
  if (HAS_BREAK.test(s)) return ellipsizeLines(s, fontSize, bold, maxW);
  // The ellipsis of a right-to-left label carries a mark (see `RLM`), and `textWidth`
  // charges that invisible mark as a Latin letter (it is not in the zero-width
  // table): reserve it whenever there is an RTL letter for the cut to end on, so
  // the result still fits.
  const rtl = RTL_LETTER.test(s);
  const ell = textWidth("…", fontSize, bold) + (rtl ? textWidth(RLM, fontSize, bold) : 0);
  let end = s.length;
  // Every character of such text costs the same, so the walk needs no question asked of it.
  const unit = ONE_UNIT_TEXT.test(s) ? charWidth(0x61, fontSize, bold) : -1;
  while (end > 0 && w + ell > maxW) {
    if (unit >= 0) {
      w -= unit;
      end -= 1;
      continue;
    }
    const last = s.charCodeAt(end - 1);
    const prev = end > 1 ? s.charCodeAt(end - 2) : 0;
    // A pair comes off together — half a pair is a lone surrogate, which is
    // invalid XML and reaches a .pptx as the repair dialog.
    const pair = last >= 0xdc00 && last <= 0xdfff && prev >= 0xd800 && prev <= 0xdbff;
    w -= charWidth(pair ? s.codePointAt(end - 2)! : last, fontSize, bold);
    end -= pair ? 2 : 1;
  }
  end = tidyCutEnd(s, end);
  if (end <= 0) return "";
  // A cut right after a space would read "Area …" where another width gives "Area…". After a figure the space stays:
  // "720,000,000…" would read as a cut number, which this never prints.
  const trimmed = s.slice(0, end).trimEnd();
  const kept = trimmed && /[\p{Nd}%]/u.test(trimmed.slice(-1)) ? s.slice(0, end) : trimmed;
  if (!kept) return "";
  return `${kept}…${ellipsisMark(kept, rtl)}`;
}

/** `end` moved back to a cut that splits neither a grapheme cluster nor a number: the steps every cut of a label takes. */
function tidyCutEnd(s: string, end: number): number {
  return beforeCutNumber(s, wholeClusterEnd(s, end));
}

/** The first `keep` characters of `name` and an ellipsis, cut as every label is: no half emoji, no cut number. */
export const cutName = (name: string, keep: number): string => `${name.slice(0, tidyCutEnd(name, keep)).trimEnd()}…`;

/** The right-to-left mark an ellipsis carries after `kept` (see `RLM`), or nothing. */
const ellipsisMark = (kept: string, rtl: boolean): string => (rtl && endsInRtl(kept) ? RLM : "");

/**
 * "Name value" cut to `maxW` by shortening the NAME, so the value stays: the generic end-cut took the percentage off a
 * legend row and kept the name ("South America region long na…"). A row with no value is cut at its end, as ever.
 */
export function ellipsizeName(name: string, value: string, fontSize: number, bold: boolean, maxW: number): string {
  const full = `${name} ${value}`.trimEnd();
  if (!value || textWidth(full, fontSize, bold) <= maxW) return ellipsize(full, fontSize, bold, maxW);
  const text = String(name ?? "");
  const chars = Array.from(text);
  const rtl = RTL_LETTER.test(text);
  const cut = (keep: number) => {
    const kept = chars.slice(0, keep).join("").trimEnd();
    return `${kept}…${ellipsisMark(kept, rtl)} ${value}`;
  };
  let lo = -1;
  for (let hi = chars.length - 1; lo < hi;) {
    const mid = Math.ceil((lo + hi) / 2);
    if (textWidth(cut(mid), fontSize, bold) <= maxW) lo = mid;
    else hi = mid - 1;
  }
  if (lo < 0) return ellipsize(full, fontSize, bold, maxW);
  // The same steps `ellipsize` takes, on the name alone: a cut inside a number, a flag or a joined emoji moves back,
  // and a name with nothing left is not shown as "… 12%".
  const end = tidyCutEnd(text, chars.slice(0, lo).join("").length);
  const kept = text.slice(0, end).trimEnd();
  const tidy = `${kept}…${ellipsisMark(kept, rtl)} ${value}`;
  return kept && textWidth(tidy, fontSize, bold) <= maxW ? tidy : ellipsize(full, fontSize, bold, maxW);
}

/** A character a number is spelled with: digits, grouping and decimal marks, sign, percent, a currency symbol. */
const NUMBER_CHAR = /[\p{Nd}.,%+\-−\p{Sc}]/u;
/** A character that can sit directly against a number and belong to it: a unit or magnitude letter ("1.5m", "40kr"). */
const NUMBER_NEIGHBOUR = /[\p{Nd}.,%\p{L}\p{Sc}]/u;

/**
 * `end`, moved back off a cut that lands INSIDE a number. "1,000,000,000…" is
 * not a shortened number, it is a different one (a billion for a trillion), and
 * "140…" for 140,000,000,000 or "40.0…" for 40.05% reads as a figure the chart
 * does not hold. A number cannot be abbreviated by cutting its tail the way a
 * name can, so the whole token it was cut out of goes — back to the character
 * before its first digit, sign or currency symbol. A label that is nothing but a
 * number therefore comes back empty and its caller drops it; a mixed label
 * ("Series A 40") keeps the words and loses the figure.
 *
 * Only a cut INSIDE the token moves: the last kept character is a number
 * character and the next dropped one still belongs to it. "Q3" cut after the
 * "Q" or "2024 revenue" cut after "2024 " are untouched.
 */
function beforeCutNumber(s: string, end: number): number {
  if (end <= 0 || end >= s.length) return end;
  // A space is a thousands gap only between groups of three: "Q3 2024" and "2024 123" are two numbers.
  const gapBefore = (e: number) =>
    /[\s\u00a0\u202f]/.test(s[e - 1]) &&
    e > 1 &&
    /\p{Nd}/u.test(s[e - 2]) &&
    GROUP_GAP.test(s.slice(e - 1, e + 4)) &&
    !/\d{4}$/.test(s.slice(Math.max(0, e - 5), e - 1));
  // A space-grouped figure ("12 345 678") goes on past a space into a group of three, and a cut just after that space is inside it too.
  const spaceGroup = GROUP_GAP.test(s.slice(end, end + 5));
  if (!(NUMBER_CHAR.test(s[end - 1]) || gapBefore(end)) || !(NUMBER_NEIGHBOUR.test(s[end]) || spaceGroup)) return end;
  while (end > 0 && (NUMBER_CHAR.test(s[end - 1]) || gapBefore(end))) end--;
  while (end > 0 && /\s/.test(s[end - 1])) end--;
  return end;
}

/** The gap of a space-grouped figure and the group of three digits after it. */
const GROUP_GAP = /^[\s\u00a0\u202f]\d{3}(?!\d)/;

/** U+200F RIGHT-TO-LEFT MARK: invisible, strong right-to-left, and so a direction for the neutral before it. */
const RLM = "\u{200f}";

/** A letter of a right-to-left script — the scripts a chart label actually arrives in. */
const RTL_LETTER =
  /[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}\p{Script=Samaritan}\p{Script=Mandaic}\p{Script=Adlam}]/u;

/**
 * Whether the last LETTER of `text` is right-to-left — digits and marks round it do
 * not count, because a European or Arabic digit after an RTL run carries its
 * direction on to whatever follows (UAX #9, rule N1).
 */
function endsInRtl(text: string): boolean {
  const letters = text.match(/\p{L}/gu);
  return letters != null && RTL_LETTER.test(letters[letters.length - 1]);
}

/**
 * `end`, moved back off a cut that would leave HALF a grapheme cluster in front of
 * the ellipsis. The walk above counts code points and stops the moment the rest
 * fits, and two kinds of cluster have a piece that fits on its own:
 *
 *  - A ZERO-WIDTH JOINER ends the kept text when the walk stops between a joiner and
 *    the emoji it was joining: "Team 👨‍👩‍…" is a family cut after its second joiner.
 *    The joiner is dropped, and with it the dangling join.
 *  - A FLAG is two regional indicators, and the walk stops between them: "🇩…" is a
 *    flag cut in half, "🇸🇪🇳…" one and a half. An odd run drops its last indicator.
 *
 * What is left in front of the ellipsis is then whole flags, or the people joined so
 * far (a family cut to two members draws as two). The other clusters a cut can
 * reach degrade to their base (a skin tone, a variation selector, a keycap) and a
 * combining mark can never be stranded — it has no width, so the walk takes it off
 * with its base — which is why those need nothing here. Only ever moves back, so a
 * string that fit still fits.
 */
function wholeClusterEnd(s: string, end: number): number {
  for (;;) {
    const last = end > 0 ? s.charCodeAt(end - 1) : 0;
    // A joiner, or the first half of a pair.
    if (last === 0x200d || (last >= 0xd800 && last <= 0xdbff)) {
      end--;
      continue;
    }
    // Regional indicators are the surrogate pairs D83C DDE6..DDFF.
    let indicators = 0;
    while (end >= 2 * (indicators + 1)) {
      const at = end - 2 * (indicators + 1);
      const low = s.charCodeAt(at + 1);
      if (s.charCodeAt(at) !== 0xd83c || low < 0xdde6 || low > 0xddff) break;
      indicators++;
    }
    if (indicators % 2 === 0) return end;
    end -= 2;
  }
}

/**
 * `ellipsize` for text that holds a line break: every line is cut on its own,
 * and the breaks stay exactly as the author spelled them (the sinks split every
 * spelling, so there is no reason to normalise one). Empty only when no line has
 * anything left, which is the single-line answer for "nothing fits".
 */
function ellipsizeLines(s: string, fontSize: number, bold: boolean, maxW: number): string {
  let kept = false;
  // The capture group keeps the separators, so even indices are lines and odd
  // ones are the breaks between them.
  const parts = s.split(LABEL_BREAK_KEPT).map((part, i) => {
    if (i % 2) return part;
    const cut = ellipsize(part, fontSize, bold, maxW);
    if (cut) kept = true;
    return cut;
  });
  return kept ? parts.join("") : "";
}

/** Bold glyphs, a short "+9%" most of all, draw up to a fifth wider than `textWidth` says: what has to stay inside an edge or clear of a mark allows for it. */
export const BOLD_INK = 1.2;

/**
 * Approximate rendered text width in points (average glyph ≈ 0.54 em for UI sans).
 *
 * Coerces, for the same reason `xmlText` and `paintText` do: the type says
 * `string` and the value came out of a file someone pasted. Sixty-odd call
 * sites across every layout ask this question about a title, a category, a
 * series name or a table cell, and a non-string used to answer two different
 * ways, both silent:
 *
 * - `null`/`undefined` THREW `Cannot read properties of null (reading
 *   'length')`, taking the whole chart down. `buildKpiTile({})` — a tile with
 *   no value yet — and `buildProcessFlow([null])` did exactly that, and both
 *   are exported from `src/index.ts` as the skill's public API.
 * - a NUMBER returned `NaN`, because `(2024).length` is `undefined`. That is
 *   the worse one. Every fit-to-width test here is a comparison, and each of
 *   them is FALSE against NaN — so shrink-to-fit silently stopped shrinking,
 *   and a width built as `Math.max(w, textWidth(...))` became NaN and had its
 *   whole node dropped by `finiteNodes`. `valueAxisTitle: 99` — a units label
 *   of `99`, or any year — vanished from the chart in all 25 kinds, with no
 *   error anywhere: the safety net turned a crash into a disappearance.
 *
 * `String()` rather than a rejection, matching `xmlText`: the renderers will
 * draw `2024`, so measuring it as four characters is the honest answer, and
 * measuring a missing string as zero is what every caller already means by it.
 */
export function textWidth(text: string, fontSize: number, bold = false): number {
  const s = String(text ?? "");
  const narrow = bold ? 0.58 : 0.54;
  // The loop below, for text it can only answer one way: `(0 + length * narrow) * fontSize`, bit for bit.
  if (s.length > 16 && ONE_UNIT_TEXT.test(s)) return s.length * narrow * fontSize;
  /**
   * THE LATIN PATH IS BYTE-IDENTICAL, deliberately.
   *
   * Sixty-odd call sites depend on this number and every shipped chart's fits
   * were measured against it, so a string with no full-width code point takes
   * exactly the `length * fontSize * ratio` it always did and nothing in the
   * deck moves. Only text that was being measured wrongly changes.
   *
   * EMOJI KEEP THEIR OLD WIDTH BY A DIFFERENT ROUTE. A surrogate pair used to
   * be counted as two Latin characters — 1.08em, which is about right for a
   * pictograph by accident. Counting code points naively would have HALVED
   * them: a silent regression on the way to fixing something else. A pair whose
   * code point is full-width is charged a full em; one that is NOT — a flag's
   * regional indicators, a playing card, a mathematical alphanumeric — keeps the
   * two narrow units it always had. See `charWidth`, which is now the only place
   * that rule is written.
   *
   * THAT ASTRAL RULE USED TO DEPEND ON THE REST OF THE STRING, which is the
   * defect this loop shape carried. The sum was written two ways — a code-point
   * count when the string held a full-width glyph, `s.length` when it did not —
   * so "🇩🇰" measured 2.16em alone and 1.08em next to a kanji. `ellipsize` seeds
   * its running width from here and subtracts `charWidth`, so a clip that
   * removed the last full-width character flipped the accounting underneath
   * itself and returned a string up to TWICE the width it was asked to fit:
   * `clipToWidth("🇩🇰🇸🇪🇳🇴 北欧の売上", 12, 40)` came back 71.3pt wide. Downstream
   * that is a row label 29pt off the left edge of a 160pt heatmap — drawn onto
   * whatever the chart sits beside, since neither PowerPoint renderer clips.
   *
   * One accounting now, summed per code point, and it is ADDITIVE: a code
   * point's width no longer depends on its neighbours. Latin is still
   * bit-identical (no surrogate pairs, so the unit count IS `s.length`), pure
   * CJK is unchanged, and a lone 📊 is still one em.
   *
   * THE ONE THING IT IS NOT ADDITIVE ACROSS IS A LINE BREAK. A label that holds
   * one is drawn as lines one under another, so the width it takes is its WIDEST
   * LINE, not the sum — and a break was charged as a narrow character, so
   * `Q1\nReport` measured as the one 9-character run `Q1 Report` and every fit
   * downstream (the category-axis shrink, the clip, the gutter reservation)
   * judged it twice as wide as it is drawn. Text with no break takes the loop's
   * original sum untouched.
   */
  let wide = 0;
  let narrowUnits = 0;
  /** The widest line already closed by a break; nothing until one is met. */
  let widest = -Infinity;
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (isBreakUnit(c)) {
      widest = Math.max(widest, (wide + narrowUnits * narrow) * fontSize);
      wide = 0;
      narrowUnits = 0;
      continue;
    }
    const next = i + 1 < s.length ? s.charCodeAt(i + 1) : 0;
    // A HIGH surrogate is only half a pair if a LOW one follows it. Without the
    // second half of this test a lone high surrogate swallowed the character
    // after it, and that character then cost nothing at all.
    const pair = c >= 0xd800 && c <= 0xdbff && next >= 0xdc00 && next <= 0xdfff;
    const cp = pair ? s.codePointAt(i)! : c;
    if (pair) i++;
    // A combining mark is drawn on its base and adds nothing — see `zeroWidth`.
    if (zeroWidth(cp)) continue;
    if (fullWidth(cp)) wide++;
    else narrowUnits += pair ? 2 : 1;
  }
  const last = (wide + narrowUnits * narrow) * fontSize;
  return widest === -Infinity ? last : Math.max(widest, last);
}

/**
 * Pick black or white ink for a given fill so segment labels stay readable.
 * Parses via the shared `toRgb` — this used to carry its own hex-only copy, which
 * read every rgb()/hsl() fill as pure black and so chose WHITE ink for a
 * near-white segment.
 *
 * The 0.35 cut is a choice of METRIC, and it is not WCAG 2.x's. Against this
 * dark ink white and dark are equally legible at L = 0.187, so a fill between
 * 0.187 and 0.35 gets white ink at the LOWER WCAG 2.x ratio — on the default
 * palette #1baf7a 2.82:1 (dark ink would give 6.99), #e87ba4 2.69 (7.31),
 * #eb6834 3.20 (6.15), #e34948 3.95 (4.98), and #898781, `style.neutral`, 3.59
 * (5.48). Where the cut does sit is APCA's equal-contrast point (Y ≈ 0.343), and
 * APCA rates white the better ink on every one of those (Lc 59 against 50, 57
 * against 52, 64 against 45, 71 against 38), and by 76 against 34 on the default
 * blue #2a78d6, where WCAG 2.x calls it a tie (4.42 against 4.46) and dark ink
 * looks poor. WCAG 2.x is known to over-reward dark text on saturated mid-tones.
 *
 * Measured, not changed: moving the cut to the WCAG point re-inks five of the
 * eight default hues (the four above, and the blue) on every chart that labels
 * inside its segments, so which metric governs label ink is for the owner to
 * settle, not for a drive-by edit. The pane's own text is held to WCAG 1.4.3
 * (4.5:1); this ink is not, and a 10pt label on those four hues does not pass it.
 */
export function contrastInk(fill: string): string {
  const [r, g, b] = toRgb(fill).map((c) => {
    const s = c / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  });
  const lum = 0.2126 * r + 0.7152 * g + 0.0722 * b;
  return lum > 0.35 ? "#0b0b0b" : "#ffffff";
}

/**
 * Move a node horizontally by `dx`.
 *
 * Every horizontal coordinate a `SceneNode` can carry, which is four scalars
 * (`x`, `x1`, `x2`, `cx`) and one array — `points`, the polygon's own geometry.
 * The array is the whole reason this lives here rather than beside its caller.
 *
 * It began as a duck-typed loop over the four scalar names in the demo
 * gallery, a shape that can never fail to COMPILE when a node kind gains a
 * coordinate, and `points` was already missing from it: a polygon stayed where
 * it was while everything around it moved. That was latent — the gallery only
 * composes Harvey balls and checkboxes, and `src/core/elements.ts` emits no
 * polygon — but the helper's contract is "shift this node" and it quietly did
 * not, for one kind, with nothing to say so.
 *
 * Here it sits next to the node contract it has to keep up with, and it is
 * reachable by a test, which the gallery module is not: that file touches the
 * DOM at import time.
 */
export function shiftNodeX<T extends SceneNode>(n: T, dx: number): T {
  const node = n as unknown as Record<string, number>;
  for (const k of ["x", "x1", "x2", "cx"]) if (typeof node[k] === "number") node[k] += dx;
  const pts = (n as unknown as { points?: { x: number; y: number }[] }).points;
  if (Array.isArray(pts)) for (const p of pts) p.x += dx;
  return n;
}
