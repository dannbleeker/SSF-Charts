import { finiteNumber } from "../core/authored-number";
import { MAX_AUTHORED_FONT, MIN_AUTHORED_FONT } from "../core/authored-style";
import { isReadableColor } from "../core/color";
import { clipDeckText } from "../core/deck-text";
import { PALETTE } from "../core/style";

/**
 * Which fields of an imported style file the charts can use.
 *
 * `{"palette":[1,2]}`, `{"palette":["notacolor"]}` and `{"fontSize":"big"}` were stored
 * under a green "Style imported" and then reached every chart as a colour or a size it
 * could not read. Each known field is checked on its own: a field that cannot be used is
 * dropped and named, the rest are kept. A key that is not one of the ten `ChartStyle` fields is not kept: the style is
 * stored in the browser and spread into every chart's style and tag, so a 4 MB `junk` field or a `__proto__` rode into
 * all of them. Only the known keys are copied, as own properties of a fresh object.
 */

/** The fields of a `ChartStyle`: the only keys a stored or imported style keeps. */
export const STYLE_KEYS = [
  "fontFamily",
  "fontSize",
  "palette",
  "text",
  "mutedText",
  "axis",
  "gridline",
  "negative",
  "neutral",
  "background",
] as const;

/** Whether `raw` is an object with at least one style key: what an exported style looks like, as the JSON box meets it. */
export function hasStyleKeys(raw: unknown): boolean {
  return (
    !!raw &&
    typeof raw === "object" &&
    !Array.isArray(raw) &&
    STYLE_KEYS.some((k) => Object.prototype.hasOwnProperty.call(raw, k))
  );
}

/** A fresh object holding only the known style keys `raw` has as its own properties. */
function knownFields(raw: Record<string, unknown>): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const key of STYLE_KEYS) if (Object.prototype.hasOwnProperty.call(raw, key)) out[key] = raw[key];
  return out;
}

/** The bounds `normalizeDeckStyle` holds a deck style's font size to (core/deck-style.ts). */
const MIN_FONT = 2;
const MAX_FONT = 400;
const MAX_TEXT = 200;
/** The most colours an imported palette keeps: a chart cycles through them, and more than this is a mistake, not a palette. */
export const MAX_PALETTE = 64;

/** The fields that are one colour each. */
const COLOUR_KEYS = ["negative", "neutral", "text", "mutedText", "axis", "gridline", "background"] as const;

/**
 * A colour the charts will paint with: exactly what the engine's own reader (`isReadableColor`) takes, with
 * or without a canvas. A notation a browser reads but the engine does not (oklch, lab, hwb, color(),
 * currentcolor, none) is painted grey and then dropped by `normalizeConfig`, so "Style imported" would be untrue.
 */
function isColour(v: unknown): boolean {
  if (typeof v !== "string") return false;
  const c = v.trim();
  return c !== "" && c.length <= MAX_TEXT && isReadableColor(c);
}

/** A refused value as the note names it: an object by its JSON text (which is undefined for some values), cut to 40 characters; an empty or blank one as "". */
function rejectedText(v: unknown): string {
  try {
    const text = clipDeckText(typeof v === "string" ? v : (JSON.stringify(v) ?? String(v)), 40);
    return text.trim() === "" ? '""' : text;
  } catch {
    return "";
  }
}

export interface StyleCheck {
  /** The style with every unusable known field removed. */
  style: Record<string, unknown>;
  /** The keys that were removed. */
  dropped: string[];
  /** The colour values that were refused, as written, so the note can name them. */
  rejected: string[];
  /** How many palette colours the file had when it was cut to MAX_PALETTE; 0 when it was not cut. */
  trimmed: number;
}

export function checkStyleFields(raw: Record<string, unknown>): StyleCheck {
  const style = knownFields(raw);
  const dropped: string[] = [];
  const rejected: string[] = [];
  let trimmed = 0;
  const drop = (key: string) => {
    delete style[key];
    dropped.push(key);
  };
  if ("palette" in raw) {
    const all = Array.isArray(raw.palette) ? raw.palette : [];
    const list = all.slice(0, MAX_PALETTE);
    const bad = list.filter((c) => !isColour(c));
    if (list.length === 0 || bad.length > 0) {
      for (const c of bad) rejected.push(rejectedText(c));
      drop("palette");
    } else if (all.length > MAX_PALETTE) {
      style.palette = list;
      trimmed = all.length;
    }
  }
  if ("fontSize" in raw) {
    const size = finiteNumber(raw.fontSize);
    if (size !== undefined && size >= MIN_FONT && size <= MAX_FONT) style.fontSize = size;
    else drop("fontSize");
  }
  if ("fontFamily" in raw) {
    const family = raw.fontFamily;
    if (!(typeof family === "string" && family.trim() !== "" && family.length <= MAX_TEXT)) drop("fontFamily");
  }
  for (const key of COLOUR_KEYS) {
    if (!(key in raw) || isColour(raw[key])) continue;
    rejected.push(rejectedText(raw[key]));
    drop(key);
  }
  return { style, dropped, rejected, trimmed };
}

/**
 * A style an older build stored, read back the way the engine reads it rather than the way an import is judged.
 * An import tells the user what it refused; a stored style has no one to tell, and dropping what the engine would
 * have drawn makes the same chart look different after a reload. So an unreadable palette entry takes the default
 * palette's colour for its slot (as `authoredStyle` does), a palette with nothing usable is dropped, and a
 * size outside the engine's range is clamped. What stays strict is what keeps a hostile value out of every chart's
 * config and tag: the palette length cap (`maxPalette`, 64 unless the caller has a reason for more), the string lengths, non-finite numbers and the prototype keys.
 */
export function repairStoredStyle(raw: Record<string, unknown>, maxPalette = MAX_PALETTE): Record<string, unknown> {
  const style = knownFields(raw);
  if ("palette" in style) {
    const list = Array.isArray(style.palette) ? style.palette.slice(0, maxPalette) : [];
    if (list.some((c) => isColour(c)))
      style.palette = list.map((c, i) => (isColour(c) ? c : PALETTE[i % PALETTE.length]));
    else delete style.palette;
  }
  if ("fontSize" in style) {
    const size = finiteNumber(style.fontSize);
    if (size !== undefined && size > 0) style.fontSize = Math.min(MAX_AUTHORED_FONT, Math.max(MIN_AUTHORED_FONT, size));
    else delete style.fontSize;
  }
  if ("fontFamily" in style) {
    const family = style.fontFamily;
    if (!(typeof family === "string" && family.trim() !== "" && family.length <= MAX_TEXT)) delete style.fontFamily;
  }
  for (const key of COLOUR_KEYS) if (key in style && !isColour(style[key])) delete style[key];
  return style;
}
