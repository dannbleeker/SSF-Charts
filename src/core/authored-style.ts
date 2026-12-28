import { finiteNumber } from "./authored-number";
import { isReadableColor, MAX_COLOUR_CHARS } from "./color";
import { DEFAULT_STYLE, PALETTE } from "./style";
import type { ChartStyle } from "./types";

/**
 * The point size a chart's text may be authored at, clamped to 2..2000. The layout scales it before the renderer
 * writes it, so the authored bound has to sit well inside the schema's `ST_TextFontSize` of 1pt..4000pt.
 * Clamped rather than replaced with the default, unlike the unreadable case: a caller asking for 5000pt has said
 * something about intent, and the largest size the format can carry honours it better than 12 does.
 */
export const MIN_AUTHORED_FONT = 2;
export const MAX_AUTHORED_FONT = 2000;
function clampFontSize(v: unknown): number {
  const n = finiteNumber(v) ?? 0;
  return n > 0 ? Math.min(MAX_AUTHORED_FONT, Math.max(MIN_AUTHORED_FONT, n)) : DEFAULT_STYLE.fontSize;
}

const STYLE_COLOURS = ["text", "mutedText", "axis", "gridline", "negative", "neutral", "background"] as const;
const STYLE_FIELDS = [...STYLE_COLOURS, "fontFamily", "fontSize", "palette"] as const satisfies (keyof ChartStyle)[];

/**
 * A `style` with only the fields a style has, and only text where a colour belongs (a colour may be at most
 * `MAX_COLOUR_CHARS`). The style is copied for every part of a chart and its colours written into every mark, so
 * stray fields or an object in place of `text` are costly. The same object comes back when nothing needs changing.
 */
function knownStyle(style: Partial<ChartStyle> | undefined): Partial<ChartStyle> | undefined {
  if (style == null) return style;
  if (typeof style !== "object" || Array.isArray(style)) return undefined;
  const rec = style as Record<string, unknown>;
  const colours: ReadonlySet<string> = new Set(STYLE_COLOURS);
  const usable = (k: string) =>
    !colours.has(k) || (typeof rec[k] === "string" && (rec[k] as string).length <= MAX_COLOUR_CHARS);
  const kept = STYLE_FIELDS.filter((k) => rec[k] !== undefined && usable(k));
  if (kept.length === Object.keys(rec).length) return style;
  return Object.fromEntries(kept.map((k) => [k, rec[k]])) as Partial<ChartStyle>;
}

/** The most colours read of a palette: one for each category a chart can have. */
export const MAX_PALETTE_COLOURS = 4096;

/**
 * `style.palette: null` is a palette that was not given: `resolveStyle` spreads the style over the defaults, so a
 * `null` would replace the default palette. So is any palette that is not a list: a string has a length and indexes
 * (`"Blues"` would paint the series "B", "l", "u"). Dropped, the default applies.
 */
function dropPaletteThatIsNoList(style: Partial<ChartStyle> | undefined): Partial<ChartStyle> | undefined {
  if (!style || typeof style !== "object" || !("palette" in style)) return style;
  const given = style.palette;
  const pal = Array.isArray(given) && given.length > MAX_PALETTE_COLOURS ? given.slice(0, MAX_PALETTE_COLOURS) : given;
  // An entry that is no colour takes the default palette's colour for its slot. A list with nothing usable (`[]`
  // included) is a palette that was not given: layouts indexing `palette[i % palette.length]` would get `undefined`,
  // which the renderers disagree about painting.
  if (Array.isArray(pal) && pal.some((c) => isReadableColor(c))) {
    return pal === given && pal.every((c) => isReadableColor(c))
      ? style
      : { ...style, palette: pal.map((c, i) => (isReadableColor(c) ? c : PALETTE[i % PALETTE.length])) };
  }
  const rest = { ...style };
  delete rest.palette;
  return rest;
}

/**
 * A style out of authored JSON as a drawer can use it, for a chart and for an element alike. `fontSize` is arithmetic: every
 * label box, decoration lift and much of the axis geometry derives from it, and a text there would poison the layout with NaN.
 */
export function authoredStyle(style: Partial<ChartStyle> | undefined): Partial<ChartStyle> | undefined {
  const own = knownStyle(style);
  return dropPaletteThatIsNoList(
    own && clampFontSize(own.fontSize) !== own.fontSize ? { ...own, fontSize: clampFontSize(own.fontSize) } : own,
  );
}
