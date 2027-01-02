// Types for the pure paint/node helpers in pptx-paint.mjs. Hand-written (the
// module is plain JS shipped in the skill zip) so the in-process test and any TS
// caller get real signatures instead of an implicit `any`. Not copied into the
// skill package — build-skill.mjs ships only the .mjs.

/** Points → inches. */
export const IN: number;

/** Normalise any allow-listed paint to exactly six hex digits (no leading #). */
export function hex(color: string | null | undefined): string;

/**
 * Like `hex`, but falls back to `fallbackHex` rather than to black when the
 * paint is not recognised. For a slide BACKGROUND, where black is not a safe
 * default — it is the one paint everything else is read against.
 */
export function hexOr(color: string | null | undefined, fallbackHex: string): string;

/** Opacity 0..1 carried by a paint; 1 when opaque, 0 for `transparent`. */
export function alphaOf(color: string | null | undefined): number;

/** A pptxgenjs solid fill: `{color}`, `{color, transparency}`, or `{type:"none"}`. */
export function fillOf(
  color: string | null | undefined,
  fillOpacity?: number,
): { color: string; transparency?: number } | { type: "none" };

/**
 * The stroke twin of `fillOf` — a pptxgenjs line colour carrying its alpha.
 *
 * Every stroke site used to hand over a bare `hex()`, so one translucent series
 * colour rendered at two opacities inside a single chart and disagreed with
 * both other renderers.
 */
export function lineOf(color: string | null | undefined): { color: string; transparency?: number };

/**
 * The TEXT twin of `fillOf`/`lineOf` — a pptxgenjs text colour carrying its
 * alpha, which pptxgenjs takes on a run exactly as it does on a shape.
 *
 * Text was the one paint channel that dropped it: the mapping took a bare
 * `hex()`, so a deliberately muted label was drawn faint by the SVG renderer and
 * at full strength in the deck. Office.js cannot follow — `font.color` is a hex
 * string with nowhere to put an alpha — and that divergence is declared in the
 * parity contract at the top of `src/core/scene.ts`.
 */
export function textInk(color: string | null | undefined): { color: string; transparency?: number };

/** Text with XML-illegal characters removed (C0 controls, unpaired surrogates). */
export function xmlText(s: unknown): string;

/** A font name safe in an attribute: `xmlText`, and the characters that close an attribute (< > & " ') removed. */
export function xmlFontName(s: unknown): string;

/** True only for a present, non-transparent paint. */
export function visible(paint: string | null | undefined): boolean;

/** HSL (h in degrees, s/l in 0–100) → six hex digits. */
export function hslToHex(h: number, s: number, l: number): string;

/** CSS Color 4 named colours as name → rrggbb. */
export const CSS_NAMES: Record<string, string>;

/** The four engine helpers a node mapping binds. */
export interface PptxEngine {
  dashKind(dash: unknown): "none" | "dot" | "dash";
  annularSectorPoints(
    cx: number,
    cy: number,
    innerR: number,
    r: number,
    startAngle: number,
    endAngle: number,
  ): { x: number; y: number }[];
  symbolPreset(shape: string): string;
  segmentShape(
    x1: number,
    y1: number,
    x2: number,
    y2: number,
    strokeWidth: number | undefined,
    dash: unknown,
    rotatable: boolean,
  ): { kind: "connector" | "inverse" | "bar"; left: number; top: number; width: number; height: number; rotation?: number };
  arrowheadBox(
    x: number,
    y: number,
    size: number,
    angle: number,
  ): { left: number; top: number; size: number; rotation: number };
}

/** A slide sink capturing the PptxgenJS calls a node mapping makes. */
export interface PptxSlide {
  addShape(type: string, opts: Record<string, unknown>): void;
  addText(text: string, opts: Record<string, unknown>): void;
}

/**
 * Bind the engine helpers and return `addNode(slide, n, dx, dy)` — a pure mapper
 * from one scene node to PptxgenJS calls at a slide offset (inches). The node is
 * intentionally loose (`any`): it is a discriminated scene node whose full union
 * lives in the TS core, not this JS module.
 */
export function makeAddNode(
  engine: PptxEngine,
): (slide: PptxSlide, n: unknown, dx: number, dy: number) => void;

/** The width in pixels image mode rasterises a scene at: 2x its point size, capped so the pixmap stays bounded. */
export function rasterWidth(scene: { width: number; height: number }): number;

/** The most a deck may weigh, in shapes: the shapes of the charts drawn as native shapes, plus `SLIDE_SHAPES` for each slide. */
export const MAX_DECK_SHAPES: number;
/** What a slide costs beside the shapes on it, in shapes. */
export const SLIDE_SHAPES: number;
/** The most one chart may draw as native shapes; past it the chart is refused with `chartRefusal`. A `render: "image"` chart is one shape and is not held to it. */
export const MAX_CHART_SHAPES: number;
/** The sentence for one chart (0-based `index` of `asked`) that would draw more than `MAX_CHART_SHAPES` shapes: it is this chart that is too big, and what helps. */
export function chartRefusal(index: number, asked: number): string;
/** The most XML nodes the rasteriser reads from one SVG; an image-mode chart past it is refused with `imageRefusal`. */
export const MAX_IMAGE_NODES: number;
/** The XML nodes of `svg` as the rasteriser counts them: elements, and each run of text that is not whitespace. */
export function countXmlNodes(svg: string): number;
/** The sentence for one image-mode chart (0-based `index` of `asked`) past `MAX_IMAGE_NODES`. */
export function imageRefusal(index: number, asked: number): string;
/** Why the chart at 0-based `index` (adding `next` shapes and a slide to the `shapes` and `index` slides before it) cannot go into the deck; null when it can. */
export function deckRefusal(asked: number, index: number, shapes: number, next: number): string | null;
