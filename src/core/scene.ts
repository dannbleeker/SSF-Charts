/**
 * Renderer-agnostic scene graph. Layouts emit these nodes; the SVG renderer (preview/tests) and the Office.js renderer
 * (native PowerPoint shapes) consume them, and so does PptxgenJS in the headless skill. Coordinates are in points,
 * origin top-left.
 *
 * ── Renderer parity contract ────────────────────────────────────────────────
 * SVG (src/render/svg.ts) is the reference, since it can draw anything. Office.js (src/render/powerpoint.ts) and
 * PptxgenJS (skill/scripts/render-pptx.mjs) differ where Office.js and OOXML presets cannot express what SVG can.
 * These divergences are intentional; do not "fix" an approximation into a regression:
 *
 *  - Pattern fills (rect.pattern): SVG only; solid elsewhere.
 *  - Polygon fills (polygon.fill/fillOpacity): SVG + pptx custGeom; Office.js has no freeform fill and degrades to the
 *    stroked outline.
 *  - Wedge geometry: SVG + pptx draw the exact arc; Office.js approximates with a triangle/rectangle fan.
 *  - Dash arrays (line.dash): SVG honours the exact array; the PowerPoint renderers map to the nearest native style via
 *    `dashKind`. WHETHER a line is dashed at all is not approximate: all three sinks ask `dashKind`, never
 *    `if (n.dash)` (`[]` is truthy).
 *  - TEXT alpha (a text.color carrying one): SVG and pptx honour it; Office.js `font.color` is a hex string with
 *    nowhere to put an alpha, so the live add-in draws such a label OPAQUE. A host limit, not a choice.
 *  - Arrowhead proportions: SVG draws its own geometry, the PowerPoint renderers name a native preset whose default
 *    proportions differ slightly. Matching it exactly is not verifiable without a PowerPoint
 *    rasteriser.
 * ────────────────────────────────────────────────────────────────────────────
 */

/** The smallest any label may be drawn; below it the label is dropped. Same floor as the shrink loops (`while (f > MIN_LABEL_FS …)`). */
export const MIN_LABEL_FS = 5;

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
  /**
   * Fill color; translucent via fillOpacity in SVG. Office.js degrades to the stroked outline only; the skill's pptx
   * fills it.
   */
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
   * Dash pattern in points, e.g. [2, 2]. The PowerPoint renderers collapse it to the nearest named style via `dashKind`
   * (dotted stays dotted, everything else is a dash). An array with no positive finite length (`[]`, `[0, 0]`, `[NaN]`)
   * means NOT DASHED in every sink: ask `dashKind`, never `if (n.dash)`.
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
  /**
   * A square of colour right before the text, `fontSize` wide with its gap: part of the text for whatever moves it or keeps off it
   * (`tightBox`), and a rect of its own once every text stands (`drawSwatches`). Only on a left-aligned, middle-set text.
   */
  swatch?: Pick<RectNode, "fill" | "stroke" | "strokeWidth" | "pattern" | "name">;
  /** The number a label of a name and a number ends with. Whatever cuts the text cuts the name (`cutLabel`). Gone once every text stands. */
  number?: string;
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

/** Pie/doughnut wedge. Angles in degrees, 0 = 12 o'clock, clockwise. PowerPoint approximates pies with triangle fans, rings with rectangle fans. */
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
 * Process-flow chevron / pentagon-arrow (PowerPoint's chevron & homePlate), its notch and its point `chevronDepth` deep.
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

/** How deep the notch and the point of PowerPoint's chevron and homePlate are as they come: the preset's adjustment is half the shorter side. */
export const chevronDepth = (w: number, h: number): number => Math.min(w, h) / 2;

/**
 * Filled marker symbol centred on (cx, cy), inscribed in a `2*size` square. Shape is an encoding channel that
 * survives greyscale printing and colour blindness. A PolygonNode would degrade to an unfilled outline in Office.js,
 * so a symbol is its own kind: each shape maps to a native preset and stays filled in all three renderers. See
 * `symbolPoints` / `SYMBOL_PRESET`.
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
 * Filled triangle with tip at (x, y), pointing along `angle` (degrees, 0 = east, clockwise). The PowerPoint renderers
 * name the native `triangle` preset in a `2*size` square (see `arrowheadBox`), a touch broader than SVG's; tip and
 * angle match.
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

// Circle/wedge math lives in ./geometry; re-exported so layouts keep importing `polar` from here.
export { polar } from "./geometry";
import { wedgeFanSteps, wedgeUnderlays, type SymbolShape } from "./geometry";
import { alphaOf, flatOver, toRgb } from "./color";
export type { SymbolShape };

/**
 * Drop any node whose geometry is not a finite number, or lacks a number its kind is drawn from (`REQUIRED_NUMBERS`).
 * The PowerPoint renderers do not defend themselves, and a `NaN` reaches OOXML as an EMU value that PowerPoint may
 * refuse to open. DROPPED rather than zeroed: a node whose position could not be computed has no right position, and
 * zeroing puts a stray bar in the corner. For a valid config this drops nothing: a floor, not a filter.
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
 * The numbers each kind cannot be drawn without, as a map from kind to field. Typed so it cannot go stale: a field
 * added to a node interface is a missing property here, one removed is an unknown one. A polygon's numbers live in
 * its point list (`hasRequiredNumbers`). OPTIONAL fields are absent on purpose: leaving one out means "the default",
 * and only a number that IS there must be finite (`allNumbersFinite`).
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
  // A kind this table does not know is not the table's to judge.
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
 * What `clipTextToFrame` does to ONE label: `null` when it fits and stays as it is, the shorter text it is cut to, or
 * `""` when it is dropped. Pure, so the node budget can ask the same question of a label still being built (see
 * `end-pass.ts`).
 */
export function clippedText(t: TextNode, width: number): string | null {
  // A label with no text goes the same way, whoever emptied it: each is a text box PowerPoint has to create.
  if (!t.text) return "";
  const ink = textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - ink : t.align === "center" ? t.x + (t.w - ink) / 2 : t.x;
  if (x >= -0.5 && x + ink <= width + 0.5) return null;
  // The room in front of the anchor this node was positioned by; a centred label may grow to twice its distance from
  // the nearer edge.
  const centre = t.x + t.w / 2;
  const room =
    t.align === "right" ? t.x + t.w : t.align === "center" ? 2 * Math.min(centre, width - centre) : width - t.x;
  if (room <= 0) return "";
  // Through the shared walk (see `ellipsize`).
  return cutLabel(t.text, t.number, t.fontSize, !!t.bold, room) || "";
}

/**
 * Text clipped to what the chart can actually hold: the backstop under every layout's own fitting. Neither PowerPoint
 * renderer wraps or clips a text box, so a label wider than the room in front of it draws off the chart. Only the
 * horizontal axis (a label too TALL cannot be rescued by shortening). Clipped from the anchor the node was placed by,
 * so alignment is preserved; a label already inside the frame is returned untouched.
 */
export function clipTextToFrame<T extends SceneNode>(nodes: T[], width: number): T[] {
  /**
   * A label the clip empties is DROPPED, not left carrying "": an empty text node is still a shape at an anchor
   * already outside the frame.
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
 * Every swatch as a rect before its text, level with the first line: the renderers know rects. The last step, or the two could part.
 * What a text said of itself for the cuts (`number`) goes here too.
 */
export function drawSwatches(nodes: SceneNode[]): SceneNode[] {
  return nodes.flatMap((n): SceneNode[] => {
    if (n.kind !== "text" || !(n.swatch || "number" in n)) return [n];
    const { swatch, number: _number, ...text } = n;
    if (!swatch) return [text];
    const size = n.fontSize * 0.7;
    const first = n.y + (n.h - extraLinesHeight(lineCount(n.text), n.fontSize)) / 2;
    return [{ kind: "rect", x: n.x - n.fontSize, y: first - size / 2, w: size, h: size, ...swatch }, text];
  });
}

/** How many font sizes tall `text`'s lines stand, one line counting as one: what a row's room is divided by. */
export function inkLines(text: string): number {
  return 1 + extraLinesHeight(lineCount(text), 1);
}

/** `inkLines` of the text among `texts` that holds the most lines. */
export function maxLineInk(texts: readonly string[]): number {
  return 1 + extraLinesHeight(maxLineCount(texts), 1);
}

/**
 * Every text's box holds all of its lines: a layout sizes a box for one, and a name may hold a line break. The box grows
 * away from the edge its `valign` holds it by, so the ink stays where it was.
 */
export function holdLines(nodes: SceneNode[]): SceneNode[] {
  for (const n of nodes) {
    if (n.kind !== "text") continue;
    const lines = lineCount(n.text);
    if (lines < 2) continue;
    // One line's ink is `fontSize * 0.9`; each further line is a pitch below it.
    const short = extraLinesHeight(lines, n.fontSize) + n.fontSize * 0.9 - n.h;
    if (short <= 0) continue;
    n.h += short;
    n.y -= n.valign === "top" ? 0 : n.valign === "bottom" ? short : short / 2;
  }
  return nodes;
}

/**
 * A polygon with nothing to draw. `allNumbersFinite` passes an EMPTY point list trivially, and `pptx-paint.mjs` takes
 * the bounding box with `Math.min(...xs)`, which is `Infinity` for no points and writes `x="Infinity"` into the
 * OOXML. Two points, not one: a polygon is a closed path. The rest of the chart is kept.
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

/**
 * Node names that frame a chart without carrying a value. A category label is NOT chrome: a one-bar chart whose bar
 * is zero draws only that.
 */
const CHROME_NAME =
  /^(title|footnote|legend|size-legend|value-axis|x-axis|y-axis|timeline|gridline|grid-|tick-|baseline|header-|hole-label|tilemap-error$|col-|row-|section-|series-label-)/;

/**
 * Whether a chart scene draws nothing a reader could read a value from: every node is chrome (title, footnote,
 * legend, axis, grid, baseline, series name, or the sentence in the place of a tile map). A bar or line chart keeps its category labels, so it is never
 * refused. A node with no name counts as a mark.
 */
export function drawsNoMarks(scene: Scene): boolean {
  return scene.nodes.every((n) => typeof n.name === "string" && CHROME_NAME.test(n.name));
}

/**
 * How many NATIVE shapes one node becomes on the Office.js host. A wedge fans out into `wedgeFanSteps` shapes over its
 * `wedgeUnderlays` (+2 stroke edges); a polygon draws one line per edge, closed, and nothing where it has no stroke: a fill alone is what this host cannot draw.
 */
export function officeShapesOf(n: SceneNode): number {
  if (n.kind === "polygon") return n.stroke ? n.points.length : 0;
  if (n.kind !== "wedge") return 1;
  const span = n.endAngle - n.startAngle;
  const fan = wedgeUnderlays(n.r, span, n.innerR).length + wedgeFanSteps(n.r, span, n.innerR).steps;
  return fan + (n.stroke && span < 359.9 ? 2 : 0);
}

/** How many NATIVE shapes a scene becomes there, NOT the node count. This is the number the web shape budget counts. */
export function estimateOfficeShapes(scene: Scene): number {
  return scene.nodes.reduce((total, n) => total + officeShapesOf(n), 0);
}

/**
 * A code point that takes a FULL em rather than the Latin average: CJK ideographs, kana, Hangul, the full-width
 * forms, and emoji, including the BMP ones (Miscellaneous Symbols, Dingbats, Geometric Shapes) that share
 * East_Asian_Width=Wide with their astral twins. Charged 0.54 these measure far too narrow and labels are judged to
 * fit where they do not. Half-width katakana (U+FF61-FF9F) is excluded: it is narrow. The BMP ranges are exactly UAX
 * #11's Wide entries outside the CJK blocks. AMBIGUOUS-WIDTH SYMBOLS ARE NOT HERE and must not be added: ✓ ✗ ▴ ▾ →
 * render at a Latin advance, and the engine draws them itself (`buildCheckbox`, the funnel's conversion markers).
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
 * A code point that takes NO advance width: a combining mark, drawn ON its base. Otherwise the same visible string
 * measured differently composed (NFC) and decomposed (NFD), and macOS pastes NFD. The blocks are the Mn/Me marks a
 * chart actually meets, not the whole Unicode table, as with `fullWidth`.
 *
 * VARIATION SELECTORS (U+FE00-FE0F) ARE DELIBERATELY NOT HERE: `❤️` is U+2764 plus U+FE0F, and the selector is why
 * that pair measures about right for the emoji it renders as. Zeroing it would halve an emoji-presentation sequence.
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

/** The answers of `advanceOf` for the code points under U+20000, 0 where it has not been asked. */
const ADVANCE = new Uint8Array(0x20000);
const [NO_ADVANCE, NARROW, WIDE] = [1, 2, 3];

/**
 * Whether a code point takes no width, a letter's or a full one. Asked of each once: a label is measured again for every size and place
 * it is tried at, and an engine that does not compile the two long tests above took 7 s for a chart of long names.
 */
function advanceOf(cp: number): number {
  const known = ADVANCE[cp];
  if (known) return known;
  const answer = zeroWidth(cp) ? NO_ADVANCE : fullWidth(cp) ? WIDE : NARROW;
  // Past the end of the table this writes nothing.
  ADVANCE[cp] = answer;
  return answer;
}

/**
 * One code point's width, the unit `textWidth` sums. An ASTRAL code point outside the full-width set (a flag's
 * regional indicators, a playing card, a mathematical alphanumeric) is charged TWO narrow units, kept deliberately:
 * halving it would be a silent regression. The rule lives in ONE place because `ellipsize` seeds a running width from
 * `textWidth` and subtracts this per dropped code point, so any disagreement makes the clip return text wider than
 * asked.
 */
function charWidth(cp: number, fontSize: number, bold: boolean): number {
  const advance = advanceOf(cp);
  if (advance === NO_ADVANCE) return 0;
  if (advance === WIDE) return fontSize;
  return fontSize * (bold ? 0.58 : 0.54) * (cp > 0xffff ? 2 : 1);
}

/**
 * One UTF-16 unit that ends a line: LF, VT, FF, CR, NEL, U+2028 and U+2029. The unit form of `LABEL_BREAK`, for loops
 * that walk code units.
 */
function isBreakUnit(c: number): boolean {
  return (c >= 10 && c <= 13) || c === 0x85 || c === 0x2028 || c === 0x2029;
}

/**
 * Every spelling of a line break a label can carry: CRLF as ONE break, then LF, CR, VT, FF, NEL and the two Unicode
 * separators (Alt+Enter, Word and Outlook paste, old Mac exports). PowerPoint, the live add-in and the generated deck
 * all draw each as a line break, so the layout that sizes lines and the sinks that draw them must agree on where a line
 * ends (`skill/scripts/pptx-paint.mjs` carries the one other copy, because it ships standalone in the skill zip).
 */
const LABEL_BREAK = /\r\n|[\n\r\v\f\u0085\p{Zl}\p{Zp}]/u;
/** The same break without the CRLF pairing: does the text hold ANY line break? */
const HAS_BREAK = /[\n\r\v\f\u0085\p{Zl}\p{Zp}]/u;
/**
 * Text no code point of which is a line break, a surrogate, a combining mark or full-width: printable ASCII and the
 * Latin-1 and Latin Extended letters up to U+02FF. Every code point is one narrow unit, so `textWidth` and
 * `ellipsize` take a linear shortcut instead of asking four questions of each character.
 */
const ONE_UNIT_TEXT = /^[\x20-\x7e\xa0-\u02ff]*$/;
/** `LABEL_BREAK` as a capture group, so a split keeps each break as it was spelled. */
const LABEL_BREAK_KEPT = new RegExp(`(${LABEL_BREAK.source})`, "u");

/**
 * One line's pitch as a multiple of the font size: what the preview draws two lines of a label apart, and what a
 * layout must reserve per extra line. An approximation (Segoe UI and Arial run from about 1.15 to 1.33), exported so
 * the reserved box and the drawn lines are one number.
 */
export const LINE_PITCH = 1.2;

/**
 * A label's LINES: its text split at every spelling of a line break. Trailing empty lines go (no ink, and every sink
 * drops them); an empty line in the MIDDLE stays, since every sink draws the gap. Always at least one entry.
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
 * The height a label of `lines` lines needs BEYOND the one-line box its layout already sizes. Exactly 0 for one line,
 * so a label with no break keeps every number it had.
 */
export function extraLinesHeight(lines: number, fontSize: number): number {
  return lines > 1 ? (lines - 1) * fontSize * LINE_PITCH : 0;
}

/** What the further lines of `text` add above and below its middle, each, in its font sizes. */
export const moreInkEm = (text: string): number => extraLinesHeight(lineCount(text), 1) / 2;

/**
 * `text` cut to fit `maxW`, with an ellipsis: the ONE implementation. LINEAR:
 * it keeps a running width and subtracts each dropped code point's own contribution instead of re-measuring the cut
 * text.
 */
export function ellipsize(text: string, fontSize: number, bold: boolean, maxW: number): string {
  const s = String(text ?? "");
  let w = textWidth(s, fontSize, bold);
  // With a hair to spare for floating point: a text shrunk to fill its room exactly is not cut.
  if (w <= maxW + 1e-6) return s;
  // Each LINE is cut to the room: the lines are drawn one under another, so the widest one must fit, and cutting the
  // end of the whole text would not narrow it.
  if (HAS_BREAK.test(s)) return ellipsizeLines(s, fontSize, bold, maxW);
  // The ellipsis of a right-to-left label carries a mark (see `RLM`) that `textWidth` charges as a Latin letter:
  // reserve it so the result still fits.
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
    // A pair comes off together: half a pair is a lone surrogate, which reaches a .pptx as the repair dialog.
    const pair = last >= 0xdc00 && last <= 0xdfff && prev >= 0xd800 && prev <= 0xdbff;
    w -= charWidth(pair ? s.codePointAt(end - 2)! : last, fontSize, bold);
    end -= pair ? 2 : 1;
  }
  end = tidyCutEnd(s, end);
  if (end <= 0) return "";
  // A cut right after a space would read "Area …" where another width gives "Area…". After a figure the space stays,
  // so "720,000,000…" never reads as a cut number.
  const trimmed = s.slice(0, end).trimEnd();
  const kept = trimmed && /[\p{Nd}%]/u.test(trimmed.slice(-1)) ? s.slice(0, end) : trimmed;
  if (!kept) return "";
  return `${kept}…${ellipsisMark(kept, rtl)}`;
}

/**
 * `end` moved back to a cut that splits neither a grapheme cluster nor a number: the steps every cut of a label
 * takes.
 */
function tidyCutEnd(s: string, end: number): number {
  return beforeCutNumber(s, wholeClusterEnd(s, end));
}

/** The first `keep` characters of `name` and an ellipsis, cut as every label is: no half emoji, no cut number. */
export const cutName = (name: string, keep: number): string => `${name.slice(0, tidyCutEnd(name, keep)).trimEnd()}…`;

/** The right-to-left mark an ellipsis carries after `kept` (see `RLM`), or nothing. */
const ellipsisMark = (kept: string, rtl: boolean): string => (rtl && endsInRtl(kept) ? RLM : "");

/** A label cut to `maxW`: where it ends with `number` the name before it is cut, and the number stays. */
export function cutLabel(
  text: string,
  number: string | undefined,
  fontSize: number,
  bold: boolean,
  maxW: number,
): string {
  // A label that is all number has no name to cut: a total of a stacked waterfall is no one series'.
  if (!number || text === number || !text.endsWith(number)) return ellipsize(text, fontSize, bold, maxW);
  const name = text.slice(0, -number.length).trimEnd();
  return ellipsizeName(name.endsWith(LRM) ? name.slice(0, -1) : name, number, fontSize, bold, maxW, "value");
}

/**
 * "Name value" cut to `maxW` by shortening the NAME, so the value stays: the generic end-cut took the percentage off a
 * legend row and kept the name ("South America region long na…"). Where not even a cut name fits beside it, `alone` is what is kept:
 * the value where something else says whose it is (the chip of a legend, the bar under it), the name where nothing does (an axis).
 * Every caller says which. A row with no value is cut at its end, as ever.
 */
export function ellipsizeName(
  name: string,
  value: string,
  fontSize: number,
  bold: boolean,
  maxW: number,
  alone: "name" | "value",
): string {
  const full = (value ? nameBeside(String(name ?? ""), value) : String(name ?? "")).trimEnd();
  if (!value || textWidth(full, fontSize, bold) <= maxW) return ellipsize(full, fontSize, bold, maxW);
  const text = String(name ?? "");
  const single = () => {
    if (alone === "name") return ellipsize(text, fontSize, bold, maxW);
    return textWidth(value, fontSize, bold) <= maxW ? value : ellipsize(full, fontSize, bold, maxW);
  };
  const chars = Array.from(text);
  const rtl = RTL_LETTER.test(text);
  const cut = (keep: number) => {
    const kept = chars.slice(0, keep).join("").trimEnd();
    return nameBeside(`${kept}…${ellipsisMark(kept, rtl)}`, value);
  };
  let lo = -1;
  for (let hi = chars.length - 1; lo < hi;) {
    const mid = Math.ceil((lo + hi) / 2);
    if (textWidth(cut(mid), fontSize, bold) <= maxW) lo = mid;
    else hi = mid - 1;
  }
  if (lo < 0) return single();
  // The same steps `ellipsize` takes, on the name alone: a cut inside a number, a flag or a joined emoji moves back,
  // and a name with nothing left is not shown as "… 12%".
  const end = tidyCutEnd(text, chars.slice(0, lo).join("").length);
  const kept = text.slice(0, end).trimEnd();
  const tidy = nameBeside(`${kept}…${ellipsisMark(kept, rtl)}`, value);
  return kept && textWidth(tidy, fontSize, bold) <= maxW ? tidy : single();
}

/** A character a number is spelled with: digits, grouping and decimal marks, sign, percent, a currency symbol. */
const NUMBER_CHAR = /[\p{Nd}.,%+\-−\p{Sc}]/u;
/** A character that can sit directly against a number and belong to it: a unit or magnitude letter ("1.5m", "40kr"). */
const NUMBER_NEIGHBOUR = /[\p{Nd}.,%\p{L}\p{Sc}]/u;

/**
 * `end`, moved back off a cut that lands INSIDE a number: "1,000,000,000…" is a different number, not a shortened
 * one. The whole token goes, back to the character before its first digit, sign or currency symbol, so a label that
 * is only a number comes back empty and its caller drops it. Only a cut INSIDE the token moves ("Q3" cut after the
 * "Q" is untouched).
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
  // A space-grouped figure ("12 345 678") goes on past a space into a group of three, and a cut just after that space
  // is inside it too.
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

/** U+200E LEFT-TO-RIGHT MARK: what stands after it keeps its own order. */
const LRM = "\u{200e}";

/**
 * "Name value": every label that is a name and its number is joined here. After an Arabic name the number is read as part of it, and
 * its percent sign ended up on the other side of the name; a mark between the two keeps the number whole and after the name. Not before
 * another Arabic word (a category's name, a unit): the mark would turn the order of the two.
 */
export const nameBeside = (name: string, value: string): string =>
  `${name}${endsInRtl(name) && !RTL_LETTER.test(value) ? LRM : ""} ${value}`;

/** A letter of a right-to-left script — the scripts a chart label actually arrives in. */
const RTL_LETTER =
  /[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}\p{Script=Samaritan}\p{Script=Mandaic}\p{Script=Adlam}]/u;

/** Whether the last LETTER of `text` is right-to-left: digits and marks round it do not count (UAX #9, rule N1). */
function endsInRtl(text: string): boolean {
  // From the end, for this is asked of every label and a text may be thousands of letters long.
  for (let i = text.length - 1; i >= 0; i--) {
    const pair = i > 0 && /[\ud800-\udbff][\udc00-\udfff]/.test(text.slice(i - 1, i + 1));
    const letter = text.slice(pair ? --i : i, pair ? i + 2 : i + 1);
    if (/\p{L}/u.test(letter)) return RTL_LETTER.test(letter);
  }
  return false;
}

/**
 * `end`, moved back off a cut that would leave HALF a grapheme cluster in front of the ellipsis. Two kinds have a
 * piece that fits on its own: a ZERO-WIDTH JOINER ending the kept text (dropped with its dangling join), and a FLAG
 * cut between its two regional indicators (an odd run drops its last indicator). Other clusters degrade to their
 * base, and a combining mark has no width so the walk takes it off with its base. Only ever moves back, so a string
 * that fit still fits.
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
 * `ellipsize` for text that holds a line break: every line is cut on its own and the breaks stay as the author
 * spelled them. Empty only when no line has anything left.
 */
function ellipsizeLines(s: string, fontSize: number, bold: boolean, maxW: number): string {
  let kept = false;
  // The capture group keeps the separators: even indices are lines, odd ones the breaks.
  const parts = s.split(LABEL_BREAK_KEPT).map((part, i) => {
    if (i % 2) return part;
    const cut = ellipsize(part, fontSize, bold, maxW);
    if (cut) kept = true;
    return cut;
  });
  return kept ? parts.join("") : "";
}

/**
 * Bold glyphs, a short "+9%" most of all, draw up to a fifth wider than `textWidth` says: what has to stay inside an
 * edge or clear of a mark allows for it.
 */
export const BOLD_INK = 1.2;

/** What a long text without a line break adds up to, for the next size or place it is measured for: a chart asks six times and more. */
const LONG_TEXTS = new Map<string, { wide: number; narrowUnits: number }>();
const MAX_LONG_TEXTS = 4096;

/**
 * Approximate rendered text width in points (average glyph ≈ 0.54 em for UI sans, 0.58 bold). Coerces with
 * `String()`: the type says `string` but the value may come from a pasted file. A `NaN` here (a number's `.length`)
 * would make every fit-to-width comparison false and get the whole node dropped by `finiteNodes`; a missing string
 * measures as zero.
 */
export function textWidth(text: string, fontSize: number, bold = false): number {
  const s = String(text ?? "");
  const narrow = bold ? 0.58 : 0.54;
  const known = s.length > 64 ? LONG_TEXTS.get(s) : undefined;
  if (known) return (known.wide + known.narrowUnits * narrow) * fontSize;
  // The loop below, for text it can only answer one way, bit for bit.
  if (s.length > 16 && ONE_UNIT_TEXT.test(s)) return s.length * narrow * fontSize;
  /**
   * Latin text with no full-width code point takes exactly `length * fontSize * ratio`, so nothing in a shipped chart
   * moves. Summed per code point, so a code point's width does not depend on its neighbours (see `charWidth`).
   *
   * NOT ADDITIVE ACROSS A LINE BREAK: a label with one is drawn as lines one under another, so it measures its WIDEST
   * LINE.
   */
  let wide = 0;
  let narrowUnits = 0;
  // The widest line already closed by a break; nothing until one is met.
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
    // A HIGH surrogate is only half a pair if a LOW one follows it; a lone one must not swallow the next character.
    const pair = c >= 0xd800 && c <= 0xdbff && next >= 0xdc00 && next <= 0xdfff;
    const cp = pair ? s.codePointAt(i)! : c;
    if (pair) i++;
    // A combining mark is drawn on its base and adds nothing — see `zeroWidth`.
    const advance = advanceOf(cp);
    if (advance === NO_ADVANCE) continue;
    if (advance === WIDE) wide++;
    else narrowUnits += pair ? 2 : 1;
  }
  const last = (wide + narrowUnits * narrow) * fontSize;
  if (widest !== -Infinity) return Math.max(widest, last);
  if (s.length > 64) {
    if (LONG_TEXTS.size >= MAX_LONG_TEXTS) LONG_TEXTS.clear();
    LONG_TEXTS.set(s, { wide, narrowUnits });
  }
  return last;
}

/**
 * Pick black or white ink for a given fill so segment labels stay readable, via the shared `toRgb`.
 *
 * The 0.35 cut is a choice of METRIC, not WCAG 2.x's: it sits at APCA's equal-contrast point, so fills between L =
 * 0.187 (where WCAG calls white and dark equal) and 0.35 get white ink at a lower WCAG ratio (e.g. #1baf7a 2.82:1,
 * where dark ink gives 6.99) that APCA rates better. Moving the cut to the WCAG point re-inks most default hues on
 * every chart that labels inside its segments, so which metric governs is the owner's call.
 */
export function contrastInk(fill: string, canvas: string): string {
  // A see-through fill is judged as it is seen: mixed with the canvas under it.
  const [r, g, b] = toRgb(flatOver(fill, canvas)).map((c) => {
    const s = c / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  });
  const lum = 0.2126 * r + 0.7152 * g + 0.0722 * b;
  return lum > 0.35 ? "#0b0b0b" : "#ffffff";
}

/**
 * A see-through colour is mixed with the canvas where a mark is drawn in overlapping pieces (a PowerPoint slice is a fan
 * of shapes, an area a row of slabs): each overlap would show as a darker stripe.
 */
export function flattenPieces(nodes: SceneNode[], canvas: string): void {
  for (const n of nodes) {
    const pieces = n.kind === "wedge" || (n.kind === "rect" && /^area-\d+-\d+-\d+$/.test(n.name ?? ""));
    if (pieces && n.fill && alphaOf(n.fill) > 0 && alphaOf(n.fill) < 1) n.fill = flatOver(n.fill, canvas);
  }
}

/**
 * Move a node horizontally by `dx`: the four scalar coordinates (`x`, `x1`, `x2`, `cx`) and the polygon's `points`.
 * Lives next to the node contract so a new horizontal coordinate is handled here, and so a test can reach it.
 */
export function shiftNodeX<T extends SceneNode>(n: T, dx: number): T {
  const node = n as unknown as Record<string, number>;
  for (const k of ["x", "x1", "x2", "cx"]) if (typeof node[k] === "number") node[k] += dx;
  const pts = (n as unknown as { points?: { x: number; y: number }[] }).points;
  if (Array.isArray(pts)) for (const p of pts) p.x += dx;
  return n;
}
