/**
 * A colour as `#rrggbb`, for a control that only takes that spelling.
 *
 * `<input type=color>` silently turns anything but `#rrggbb` into #000000, so a
 * series whose colour is "#abc", "red" or "rgb(10, 20, 200)" - all of which the
 * chart draws faithfully - showed a black swatch. This is for DISPLAY only: the
 * stored colour is never rewritten, and a colour that cannot be read returns
 * null so the caller leaves the control alone rather than writing a guess.
 */

import { MAX_COLOUR_CHARS } from "../core/color";

/** The CSS names a hand-written config is likely to use; the canvas covers the rest where it exists. */
const NAMED: Record<string, string> = {
  black: "#000000",
  white: "#ffffff",
  red: "#ff0000",
  green: "#008000",
  blue: "#0000ff",
  yellow: "#ffff00",
  orange: "#ffa500",
  purple: "#800080",
  pink: "#ffc0cb",
  brown: "#a52a2a",
  gray: "#808080",
  grey: "#808080",
  silver: "#c0c0c0",
  gold: "#ffd700",
  navy: "#000080",
  teal: "#008080",
  maroon: "#800000",
  olive: "#808000",
  lime: "#00ff00",
  aqua: "#00ffff",
  cyan: "#00ffff",
  fuchsia: "#ff00ff",
  magenta: "#ff00ff",
  darkgray: "#a9a9a9",
  darkgrey: "#a9a9a9",
  lightgray: "#d3d3d3",
  lightgrey: "#d3d3d3",
  darkblue: "#00008b",
  darkgreen: "#006400",
  darkred: "#8b0000",
  lightblue: "#add8e6",
  lightgreen: "#90ee90",
  skyblue: "#87ceeb",
  coral: "#ff7f50",
  salmon: "#fa8072",
  crimson: "#dc143c",
  indigo: "#4b0082",
  violet: "#ee82ee",
  turquoise: "#40e0d0",
  tomato: "#ff6347",
  steelblue: "#4682b4",
  slategray: "#708090",
  slategrey: "#708090",
};

const hex2 = (n: number): string =>
  Math.max(0, Math.min(255, Math.round(n)))
    .toString(16)
    .padStart(2, "0");

/**
 * rgb(r, g, b) / rgba(r, g, b, a) in the comma and the space spelling. Each gap is ONE of "optional blanks, a
 * comma, optional blanks" or "blanks": the earlier `\s*[, ]\s*` could split a run of blanks between its two
 * `\s*` and the space at every position, which made a colour of "rgb(1" and 40,000 spaces cost seconds.
 * Exported so a test can time the pattern itself, apart from the length cap in `displayHex`.
 */
export const RGB_FUNCTION =
  /^rgba?\(\s*(\d{1,3})(?:\s*,\s*|\s+)(\d{1,3})(?:\s*,\s*|\s+)(\d{1,3})\s*(?:[,/]\s*[\d.]+%?\s*)?\)$/i;

/** "#rrggbb" / "#rgb" / "rgb(r, g, b)" / "rgba(r, g, b, a)" read directly, no browser needed. */
function parseDirect(c: string): string | null {
  const hex = /^#([0-9a-f]{3}|[0-9a-f]{6})$/i.exec(c);
  if (hex) {
    const h = hex[1].toLowerCase();
    return "#" + (h.length === 3 ? [...h].map((x) => x + x).join("") : h);
  }
  const rgb = RGB_FUNCTION.exec(c);
  if (rgb) return "#" + hex2(+rgb[1]) + hex2(+rgb[2]) + hex2(+rgb[3]);
  return null;
}

type FillContext = { fillStyle: unknown };
/** One scratch canvas context for every reading, made on first use (and again if the canvas class itself changes). */
let scratch: { made: unknown; ctx: FillContext | null } | null = null;
function scratchContext(): FillContext | null {
  if (typeof OffscreenCanvas === "undefined") return null;
  if (scratch === null || scratch.made !== OffscreenCanvas)
    scratch = { made: OffscreenCanvas, ctx: new OffscreenCanvas(1, 1).getContext("2d") as FillContext | null };
  return scratch.ctx;
}

/** The browser's own reading of a CSS colour, when a canvas exists; null when it does not or the colour is invalid. */
function viaCanvas(c: string): string | null {
  try {
    const ctx = scratchContext();
    if (!ctx) return null;
    // An invalid colour leaves fillStyle as it was, so two different starting
    // points that read back the same mean the colour was understood.
    ctx.fillStyle = "#000000";
    ctx.fillStyle = c;
    const a = String(ctx.fillStyle);
    ctx.fillStyle = "#ffffff";
    ctx.fillStyle = c;
    const b = String(ctx.fillStyle);
    return a === b ? parseDirect(a) : null;
  } catch {
    return null;
  }
}

export function displayHex(colour: unknown): string | null {
  if (typeof colour !== "string") return null;
  const c = colour.trim();
  // The engine reads no colour longer than this (`MAX_COLOUR_CHARS`), so a longer one has no swatch to show,
  // and nothing below - a pattern, the canvas - is run on it.
  if (c.length > MAX_COLOUR_CHARS) return null;
  const name = c.toLowerCase();
  // Own names only: "constructor" is a colour in no table.
  const named = Object.prototype.hasOwnProperty.call(NAMED, name) ? NAMED[name] : undefined;
  return parseDirect(c) ?? named ?? viaCanvas(c);
}
