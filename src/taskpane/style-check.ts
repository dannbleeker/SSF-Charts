import { displayHex } from "./colour-display";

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

/** The fields that are one colour each. */
const COLOUR_KEYS = ["negative", "neutral", "text", "mutedText", "axis", "gridline", "background"] as const;

/**
 * A colour the charts will paint with. Everything `displayHex` reads, the ways of saying
 * "no paint", and functional notations (hsl, lab, oklch...) a browser reads but a pane
 * without a canvas cannot check, which are taken on their shape rather than refused.
 */
function isColour(v: unknown): boolean {
  if (typeof v !== "string") return false;
  const c = v.trim();
  if (c === "" || c.length > MAX_TEXT) return false;
  return (
    displayHex(c) !== null ||
    /^(transparent|none|currentcolor)$/i.test(c) ||
    /^(hsla?|hwb|lab|lch|oklab|oklch|color)\(.+\)$/i.test(c)
  );
}

export interface StyleCheck {
  /** The style with every unusable known field removed. */
  style: Record<string, unknown>;
  /** The keys that were removed. */
  dropped: string[];
}

export function checkStyleFields(raw: Record<string, unknown>): StyleCheck {
  const style: Record<string, unknown> = { ...raw };
  const dropped: string[] = [];
  const drop = (key: string) => {
    delete style[key];
    dropped.push(key);
  };
  if ("palette" in raw && !(Array.isArray(raw.palette) && raw.palette.length > 0 && raw.palette.every(isColour))) {
    drop("palette");
  }
  if ("fontSize" in raw) {
    const size = raw.fontSize;
    if (!(typeof size === "number" && Number.isFinite(size) && size >= MIN_FONT && size <= MAX_FONT)) drop("fontSize");
  }
  if ("fontFamily" in raw) {
    const family = raw.fontFamily;
    if (!(typeof family === "string" && family.trim() !== "" && family.length <= MAX_TEXT)) drop("fontFamily");
  }
  for (const key of COLOUR_KEYS) if (key in raw && !isColour(raw[key])) drop(key);
  return { style, dropped };
}
