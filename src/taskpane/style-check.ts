import { isReadableColor } from "../core/color";

/**
 * Which fields of an imported style file the charts can use.
 *
 * `{"palette":[1,2]}`, `{"palette":["notacolor"]}` and `{"fontSize":"big"}` were stored
 * under a green "Style imported" and then reached every chart as a colour or a size it
 * could not read. Each known field is checked on its own: a field that cannot be used is
 * dropped and named, the rest are kept. A key this check does not know is left as it is
 * (a style file may carry fields a later version reads).
 */

/** The bounds `normalizeDeckStyle` holds a deck style's font size to (core/deck-style.ts). */
const MIN_FONT = 1;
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
  const style: Record<string, unknown> = { ...raw };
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
      for (const c of bad) rejected.push(String(c).slice(0, 40));
      drop("palette");
    } else if (all.length > MAX_PALETTE) {
      style.palette = list;
      trimmed = all.length;
    }
  }
  if ("fontSize" in raw) {
    const size = raw.fontSize;
    if (!(typeof size === "number" && Number.isFinite(size) && size >= MIN_FONT && size <= MAX_FONT)) drop("fontSize");
  }
  if ("fontFamily" in raw) {
    const family = raw.fontFamily;
    if (!(typeof family === "string" && family.trim() !== "" && family.length <= MAX_TEXT)) drop("fontFamily");
  }
  for (const key of COLOUR_KEYS) {
    if (!(key in raw) || isColour(raw[key])) continue;
    rejected.push(String(raw[key]).slice(0, 40));
    drop(key);
  }
  return { style, dropped, rejected, trimmed };
}
