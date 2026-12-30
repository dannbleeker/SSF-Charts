/**
 * Color-scale math for heatmaps and tile maps: linear-light RGB interpolation (avoids the muddy midpoint of a naive
 * sRGB lerp) and the sequential / diverging value→color scales.
 */

/**
 * A paint as text, for anything that arrives claiming to be one. Every route in is user JSON (style import, pasted
 * config, the skill), and the type saying `string` checks code, not the file: anything that is not a string reads as
 * the empty string, which callers already treat like an unrecognised colour. A paint longer than `MAX_COLOUR_CHARS`
 * reads as empty too (no real colour is near that long).
 */
export const MAX_COLOUR_CHARS = 200;
function paintText(color: unknown): string {
  if (typeof color !== "string") return "";
  const text = color.trim();
  return text.length <= MAX_COLOUR_CHARS ? text : "";
}

/**
 * The CSS Color 4 named colours as "name rrggbb" pairs. The headless pptx sink carries the same table
 * (`skill/scripts/pptx-paint.mjs`, which ships standalone and cannot import this one); `test/color.test.ts` drives
 * named colours through both.
 */
const CSS_NAMES: Record<string, string> = Object.fromEntries(
  `aliceblue f0f8ff, antiquewhite faebd7, aqua 00ffff, aquamarine 7fffd4, azure f0ffff, beige f5f5dc,
  bisque ffe4c4, black 000000, blanchedalmond ffebcd, blue 0000ff, blueviolet 8a2be2, brown a52a2a,
  burlywood deb887, cadetblue 5f9ea0, chartreuse 7fff00, chocolate d2691e, coral ff7f50, cornflowerblue 6495ed,
  cornsilk fff8dc, crimson dc143c, cyan 00ffff, darkblue 00008b, darkcyan 008b8b, darkgoldenrod b8860b,
  darkgray a9a9a9, darkgreen 006400, darkgrey a9a9a9, darkkhaki bdb76b, darkmagenta 8b008b,
  darkolivegreen 556b2f, darkorange ff8c00, darkorchid 9932cc, darkred 8b0000, darksalmon e9967a,
  darkseagreen 8fbc8f, darkslateblue 483d8b, darkslategray 2f4f4f, darkslategrey 2f4f4f, darkturquoise 00ced1,
  darkviolet 9400d3, deeppink ff1493, deepskyblue 00bfff, dimgray 696969, dimgrey 696969, dodgerblue 1e90ff,
  firebrick b22222, floralwhite fffaf0, forestgreen 228b22, fuchsia ff00ff, gainsboro dcdcdc,
  ghostwhite f8f8ff, gold ffd700, goldenrod daa520, gray 808080, green 008000, greenyellow adff2f, grey 808080,
  honeydew f0fff0, hotpink ff69b4, indianred cd5c5c, indigo 4b0082, ivory fffff0, khaki f0e68c,
  lavender e6e6fa, lavenderblush fff0f5, lawngreen 7cfc00, lemonchiffon fffacd, lightblue add8e6,
  lightcoral f08080, lightcyan e0ffff, lightgoldenrodyellow fafad2, lightgray d3d3d3, lightgreen 90ee90,
  lightgrey d3d3d3, lightpink ffb6c1, lightsalmon ffa07a, lightseagreen 20b2aa, lightskyblue 87cefa,
  lightslategray 778899, lightslategrey 778899, lightsteelblue b0c4de, lightyellow ffffe0, lime 00ff00,
  limegreen 32cd32, linen faf0e6, magenta ff00ff, maroon 800000, mediumaquamarine 66cdaa, mediumblue 0000cd,
  mediumorchid ba55d3, mediumpurple 9370db, mediumseagreen 3cb371, mediumslateblue 7b68ee,
  mediumspringgreen 00fa9a, mediumturquoise 48d1cc, mediumvioletred c71585, midnightblue 191970,
  mintcream f5fffa, mistyrose ffe4e1, moccasin ffe4b5, navajowhite ffdead, navy 000080, oldlace fdf5e6,
  olive 808000, olivedrab 6b8e23, orange ffa500, orangered ff4500, orchid da70d6, palegoldenrod eee8aa,
  palegreen 98fb98, paleturquoise afeeee, palevioletred db7093, papayawhip ffefd5, peachpuff ffdab9,
  peru cd853f, pink ffc0cb, plum dda0dd, powderblue b0e0e6, purple 800080, rebeccapurple 663399, red ff0000,
  rosybrown bc8f8f, royalblue 4169e1, saddlebrown 8b4513, salmon fa8072, sandybrown f4a460, seagreen 2e8b57,
  seashell fff5ee, sienna a0522d, silver c0c0c0, skyblue 87ceeb, slateblue 6a5acd, slategray 708090,
  slategrey 708090, snow fffafa, springgreen 00ff7f, steelblue 4682b4, tan d2b48c, teal 008080, thistle d8bfd8,
  tomato ff6347, turquoise 40e0d0, violet ee82ee, wheat f5deb3, white ffffff, whitesmoke f5f5f5, yellow ffff00,
  yellowgreen 9acd32`
    .split(",")
    .map((pair) => pair.trim().split(" ") as [string, string]),
);

/** What an unparseable colour becomes: the mid grey every fallback below answers. */
const UNREADABLE: [number, number, number] = [128, 128, 128];

/** Is this a CSS colour NAME the table knows? Own-property only, like every lookup on this table. */
export function isNamedColor(color: string): boolean {
  const c = paintText(color).toLowerCase();
  return Object.prototype.hasOwnProperty.call(CSS_NAMES, c);
}

/**
 * Parse any paint the renderer's allow-list accepts into RGB: `#` hex (3, 4, 6, 8 digits), `rgb()`/`hsl()` (and the `a`
 * forms), `transparent`, a CSS name, or a bare 3- or 6-digit hex. Anything else is `UNREADABLE` (mid grey), which keeps
 * `contrastInk` choosing a sane ink; the three sinks must answer the same way for every string, so a typo reads as grey
 * rather than as a plausible wrong colour.
 */
export function toRgb(color: string): [number, number, number] {
  const c = paintText(color);
  // `transparent` is the slide behind it, which every sink takes to be white. Read as mid grey it would lay a chart
  // out for a DARK canvas (`relLuminance(style.background)`) that is drawn light.
  if (/^transparent$/i.test(c)) return [255, 255, 255];
  if (c.startsWith("#")) {
    const h = c.slice(1);
    // CSS hex is 3, 4, 6 or 8 digits, and every character must be a hex digit. `parseInt` would otherwise read a typo
    // (`#12345`, `#00ff0o`, `#abc;`) as a plausible wrong colour, while the pptx sink and the SVG allow-list draw
    // black. 4 and 8 carry an alpha byte the colour maths has no use for; `alphaOf` reads it.
    if (!/^(?:[0-9a-fA-F]{3,4}|[0-9a-fA-F]{6}|[0-9a-fA-F]{8})$/.test(h)) return UNREADABLE;
    const rgb = h.length === 3 || h.length === 4 ? h.slice(0, 3).replace(/./g, "$&$&") : h.slice(0, 6);
    const n = parseInt(rgb, 16);
    return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
  }
  // `parseFloat` is looser than the regex that fed it (`[\d.]+` matches a bare "."), and NaN would crash the hsl sector
  // lookup or produce `#NaNNaNNaN`; callers below reject non-finite parts.
  const nums = (s: string) => (s.match(/-?[\d.]+%?/g) ?? []).map((v) => parseFloat(v));
  const finite = (vs: number[]) => vs.every((v) => Number.isFinite(v));
  if (/^rgba?\(/i.test(c)) {
    // Only the r/g/b components decide the 0–255 vs 0–100% scale: a percentage ALPHA (`rgba(200,100,50,50%)`) must
    // not scale the channels.
    const comps = (c.slice(c.indexOf("(") + 1).match(/-?[\d.]+%?/g) ?? []).slice(0, 3);
    const [r = 0, g = 0, b = 0] = comps.map((v) => parseFloat(v));
    if (!finite([r, g, b])) return UNREADABLE;
    const scale = comps.some((v) => v.endsWith("%")) ? 2.55 : 1; // percentages are 0–100, bare numbers 0–255
    return [r, g, b].map((v) => Math.max(0, Math.min(255, Math.round(v * scale)))) as [number, number, number];
  }
  if (/^hsla?\(/i.test(c)) {
    // The hue is read as DEGREES. `nums` drops the letters after a number, so `0.5turn`, `rad` and `grad` would read as
    // degrees; the paint grammar admits `deg` only (svg.ts's PAINT_OK) and the deck's parser reads the same way, so any
    // other unit is UNREADABLE here too. A bare `hsl()` with no hue token is left to the maths below.
    const hue = /^hsla?\(\s*([^\s,/)]*)/i.exec(c)?.[1] ?? "";
    if (hue !== "" && !/^[+-]?[\d.]+(?:deg)?$/i.test(hue)) return UNREADABLE;
    const [h = 0, s = 0, l = 0] = nums(c);
    if (!finite([h, s, l])) return UNREADABLE;
    return hslToRgb(((h % 360) + 360) % 360, Math.max(0, Math.min(1, s / 100)), Math.max(0, Math.min(1, l / 100)));
  }
  // A named CSS colour. Own-property only: `__proto__` or `constructor` would reach Object.prototype.
  const named = Object.prototype.hasOwnProperty.call(CSS_NAMES, c.toLowerCase()) ? CSS_NAMES[c.toLowerCase()] : "";
  if (/^[0-9a-fA-F]{6}$/.test(named)) {
    const n = parseInt(named, 16);
    return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
  }
  // A BARE hex string, `#` omitted: OOXML's own spelling, which the pptx sink takes, so the preview must too. Last,
  // so a NAMED colour always wins the string. 3 and 6 digits only: without the prefix an 8-digit string is as likely
  // an id as a colour.
  if (/^([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/.test(c)) {
    const rgb = c.length === 3 ? c.replace(/./g, "$&$&") : c;
    const n = parseInt(rgb, 16);
    return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
  }
  return UNREADABLE;
}

/** Does `toRgb` read this as a colour, or is it the unreadable-grey fallback? */
export function isReadableColor(color: unknown): boolean {
  return toRgb(color as string) !== UNREADABLE;
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  const chroma = (1 - Math.abs(2 * l - 1)) * s;
  const x = chroma * (1 - Math.abs(((h / 60) % 2) - 1));
  const m = l - chroma / 2;
  const [r, g, b] = [
    [chroma, x, 0],
    [x, chroma, 0],
    [0, chroma, x],
    [0, x, chroma],
    [x, 0, chroma],
    [chroma, 0, x],
  ][Math.floor(h / 60) % 6];
  return [r, g, b].map((v) => Math.round((v + m) * 255)) as [number, number, number];
}

const hexToRgb = toRgb;

/**
 * Any allow-listed paint → a plain 6-digit `#RRGGBB` (no alpha). The PowerPoint colour sinks accept only that (or a
 * named colour), so rgb()/hsl()/3- and 8-digit forms and CSS names are normalised here.
 */
export function toHex6(color: string): string {
  return rgbToHex(toRgb(color));
}

/**
 * Opacity in [0, 1] carried by a paint (8-digit `#RRGGBBAA`, `rgba()`, `hsla()`, the `transparent` keyword); 1 for
 * every opaque form. The PowerPoint renderers split this into a shape's `transparency`.
 */
export function alphaOf(color: string): number {
  const c = paintText(color);
  // The `transparent` KEYWORD is alpha 0; Office.js rejects it in `setSolidColor`, so it must not reach the host as a
  // colour.
  if (/^transparent$/i.test(c)) return 0;
  // 4- and 8-digit hex carry the alpha in their last digit / last byte.
  const hex = /^#([0-9a-fA-F]{4}|[0-9a-fA-F]{8})$/.exec(c);
  if (hex) {
    const h = hex[1];
    const aa = h.length === 4 ? h[3] + h[3] : h.slice(6, 8);
    return parseInt(aa, 16) / 255;
  }
  // `rgb`/`hsl` as well as `rgba`/`hsla`: CSS Color 4 made them aliases.
  const fn = /^(?:rgba?|hsla?)\(([^)]*)\)$/i.exec(c);
  if (fn) {
    const a = alphaArg(fn[1]);
    if (a !== undefined) return Number.isFinite(a) ? Math.max(0, Math.min(1, a)) : 1;
  }
  return 1;
}

/**
 * What the eye sees of a paint laid over a canvas: the paint blended over it by its own alpha, as `#RRGGBB`. An
 * opaque paint is itself. A canvas that draws nothing (`transparent`, unreadable) is the white slide behind it.
 */
export function flatOver(paint: string, canvas: unknown): string {
  const a = alphaOf(paint);
  if (a >= 1) return paint;
  const back = toRgb(canvasOf(canvas as string));
  const top = toRgb(paint);
  return rgbToHex(top.map((c, i) => c * a + back[i] * (1 - a)));
}

/**
 * The alpha argument of an `rgb()`/`hsl()` body, in either CSS syntax. The slash decides: CSS Color 4 puts the alpha
 * after it and separates channels with spaces (`rgb(70 130 180 / 0.5)`), while the legacy form has no slash and four
 * commas.
 */
function alphaArg(body: string): number | undefined {
  const slash = body.indexOf("/");
  const raw = slash >= 0 ? body.slice(slash + 1) : body.split(",")[3];
  if (raw === undefined) return undefined;
  const t = raw.trim();
  if (t === "") return undefined;
  return t.endsWith("%") ? parseFloat(t) / 100 : parseFloat(t);
}

/**
 * Three channels to `#RRGGBB`, always six hex digits whatever it is handed. A NaN channel would otherwise print as
 * "NaN" (`#NaNNaNNaN`), so non-finite reads as 0; guarded here because every producer of a channel can arrive with a
 * NaN.
 */
export const rgbToHex = (rgb: number[]): string =>
  "#" +
  rgb
    .map((c) =>
      Math.max(0, Math.min(255, Number.isFinite(c) ? Math.round(c) : 0))
        .toString(16)
        .padStart(2, "0"),
    )
    .join("");

const toLin = (c: number) => (c / 255 <= 0.04045 ? c / 255 / 12.92 : Math.pow((c / 255 + 0.055) / 1.055, 2.4));
const toSrgb = (c: number) => 255 * (c <= 0.0031308 ? c * 12.92 : 1.055 * Math.pow(c, 1 / 2.4) - 0.055);

/** Interpolate two hex colors in linear-light RGB (t ∈ [0, 1]). */
export function lerpColor(c0: string, c1: string, t: number): string {
  const a = hexToRgb(c0);
  const b = hexToRgb(c1);
  return rgbToHex(
    [0, 1, 2].map((i) => toSrgb(toLin(a[i]) + (toLin(b[i]) - toLin(a[i])) * Math.max(0, Math.min(1, t)))),
  );
}

/** Fill for cells/tiles with no data, on a light canvas. */
export const NO_DATA = "#e6e6e6";

/** Perceptual (linear-light) relative luminance of a hex colour, 0..1. */
const relLuminance = (hex: string): number => {
  const [r, g, b] = hexToRgb(hex).map((c) => {
    const s = c / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
};

/**
 * The colour a chart is laid out AGAINST, from the `style.background` it was given: that colour when it is one, the
 * default white canvas when it is not (a dark one for the stand-in of `backgroundBehind`). A paint that draws nothing (`transparent`, zero alpha) or cannot be read
 * (`none`, a typo) must not reach the luminance test as `toRgb`'s mid grey, which would lay the chart out for a dark
 * slide.
 */
const canvasOf = (background: string): string => {
  if (background === UNPAINTED_ON_DARK) return "#10151c";
  const laid = layoutBackground(background);
  return laid === "transparent" ? "#ffffff" : laid;
};

/** `transparent` for a chart with light ink: it paints nothing either, and what is mixed toward it is mixed toward a dark slide. */
const UNPAINTED_ON_DARK = "rgba(16,21,28,0)";

/** `background` as `layoutBackground` reads it, for a chart written in `text`: where none is painted, the ink tells what slide is behind it. */
export function backgroundBehind(background: unknown, text: unknown): string {
  const laid = layoutBackground(background);
  return laid === "transparent" && isReadableColor(text) && relLuminance(text as string) > 0.5
    ? UNPAINTED_ON_DARK
    : laid;
}

/** The fill of a plate behind a text: the canvas, and the white slide where there is none, for a plate that paints nothing hides nothing. */
export const plateFill = (background: unknown): string => flatOver(canvasOf(background as string), "#ffffff");

/**
 * `style.background` as the LAYOUTS read it: one answer for every spelling of "no canvas", resolved once where the
 * style is built (`resolveStyle`). Layouts both mix colours toward it and paint with it, and `toRgb` answers mid grey
 * for what it cannot read, so the spellings are normalised here rather than at every call site.
 *
 *  - a colour that draws something → itself, byte for byte;
 *  - a paint that draws nothing (zero alpha in any form, and `none`) → the `transparent` keyword, which `toRgb` reads
 *    as the white slide behind it and `alphaOf` as 0, so a stroke or fill in it stays invisible in every sink
 *    (`backgroundBehind`, which `resolveStyle` calls, answers a dark stand-in instead where the text is light);
 *  - a paint no sink can read (`off-white`, `""`, junk, a non-string) → `#ffffff`, how the canvas itself is drawn.
 *
 * The CANVAS PAINT is not touched: the pane and the deck read `cfg.style.background` from the config, so a
 * transparent chart stays transparent in the SVG and on the slide.
 */
export function layoutBackground(background: unknown): string {
  const c = paintText(background);
  if (/^none$/i.test(c)) return "transparent";
  if (toRgb(c) === UNREADABLE) return "#ffffff";
  return alphaOf(c) === 0 ? "transparent" : (background as string);
}

/**
 * A background panel/zone tint (weekend shading, marginal-total strips, scatter quadrants) that stays subtle on
 * either theme. The charts hardcode tints tuned for a white canvas. On a LIGHT canvas the tint is multiplied in (the
 * literal on white). On a DARK canvas the canvas is lifted by the same CONTRAST RATIO the tint has against white, as
 * `noDataFill` does; an equal step in linear light made a faint stripe louder than the gridlines.
 */
export function zoneFill(background: string, lightFill: string): string {
  const canvas = canvasOf(background);
  const lum = relLuminance(canvas);
  if (lum >= 0.5) {
    const tint = hexToRgb(lightFill);
    const on = hexToRgb(canvas);
    return on.every((c) => c === 255) ? lightFill : rgbToHex(tint.map((c, i) => toSrgb(toLin(c) * toLin(on[i]))));
  }
  const ratio = 1.05 / (relLuminance(lightFill) + 0.05);
  return lerpColor(canvas, "#ffffff", Math.min(1, ((ratio - 1) * (lum + 0.05)) / (1 - lum)));
}

/**
 * "No data" fill for the canvas in play. A missing cell must read as ABSENT, quieter than every value on the scale.
 * White keeps the literal (default charts are byte-identical), a light canvas darkens it as `zoneFill` does, and a
 * dark canvas keeps the CONTRAST RATIO the grey has on white, so the gaps do not become the loudest marks.
 */
export function noDataFill(background: string): string {
  const bg = relLuminance(canvasOf(background));
  if (bg >= 0.5) return zoneFill(background, NO_DATA);
  // The ratio NO_DATA keeps against a white canvas, re-solved against this one.
  const ratio = 1.05 / (relLuminance(NO_DATA) + 0.05);
  const target = Math.max(0, Math.min(1, ratio * (bg + 0.05) - 0.05));
  const c = Math.round(255 * (target <= 0.0031308 ? target * 12.92 : 1.055 * Math.pow(target, 1 / 2.4) - 0.055));
  return rgbToHex([c, c, c]);
}

/**
 * Sequential scale: a 12% tint of the CANVAS (`from` sets another; kept off the bare canvas so a low value never
 * reads as "no data") → the full color. The empty end is the background, not white: on a dark slide a near-white low
 * cell would be the brightest mark.
 */
export function sequentialScale(
  min: number,
  max: number,
  color: string,
  background = "#ffffff",
  from = 0.12,
): (v: number) => string {
  // A see-through colour is tinted as it is seen: its own letters would give a stronger tint than the colour itself.
  const full = flatOver(color, background);
  const lo = lerpColor(canvasOf(background), full, from);
  const span = max - min || 1;
  return (v) => lerpColor(lo, full, (v - min) / span);
}

/**
 * Diverging scale through the canvas colour, symmetric around zero so equal distances from zero get equal intensity.
 * Zero vanishes into the slide rather than being a hardcoded white block on a dark canvas.
 */
export function divergingScale(
  min: number,
  max: number,
  positive: string,
  negative: string,
  background = "#ffffff",
): (v: number) => string {
  const extent = Math.max(Math.abs(min), Math.abs(max)) || 1;
  const canvas = canvasOf(background);
  const [up, down] = [flatOver(positive, canvas), flatOver(negative, canvas)];
  return (v) => (v >= 0 ? lerpColor(canvas, up, v / extent) : lerpColor(canvas, down, -v / extent));
}

/** WCAG 2.x contrast ratio (1..21) between two colours. */
export function contrastRatio(a: string, b: string): number {
  const x = relLuminance(toHex6(a));
  const y = relLuminance(toHex6(b));
  return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05);
}

/**
 * The least contrast a series colour needs against the canvas to be the colour of a NAME on it. Under WCAG's 3:1 on
 * purpose: the palette's own green and yellow are 2.8:1 and 2.2:1 on white, and at 3:1 half of an ordinary chart's
 * names would lose the colour that ties them to their line.
 */
const NAME_CONTRAST = 2;

/**
 * A series colour as the ink of a name or number written straight on the canvas: the colour itself while it reads there
 * (`NAME_CONTRAST`), else `fallback`, the chart's own text colour. A palette is picked for marks, not text.
 */
export function inkOnCanvas(color: string, background: string, fallback: string): string {
  return contrastRatio(flatOver(color, background), background) >= NAME_CONTRAST ? color : fallback;
}
