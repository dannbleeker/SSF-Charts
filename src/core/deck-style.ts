/**
 * The style file, stored in the DECK (a presentation-scoped custom XML part) so it
 * follows the presentation rather than the browser's `localStorage`. Chart CONFIG
 * stays in shape tags instead, because a config must travel with its shape.
 *
 * This module is the pure half: the part's XML, and which style wins when the deck
 * and the browser disagree. The host calls are in `src/render/deck-style.ts`.
 */
import { finiteNumber } from "./authored-number";

/**
 * The namespace the part is filed under: a schema URI (what `getByNamespace`
 * requires), an identifier and not a URL. Versioned in the path so a newer shape can
 * be a second namespace; an older build then reads it as "no style I know".
 */
export const DECK_STYLE_NS = "https://ssf-chart.struktureretsundfornuft.dk/schemas/style/1.0";

/** The style defaults a deck carries. Every field optional — a partial style is normal. */
export interface DeckStyle {
  palette?: string[];
  fontFamily?: string;
  fontSize?: number;
  negative?: string;
  neutral?: string;
}

/** Which style wins when the deck carries one and this browser has one too. */
export type StylePreference = "deck" | "mine";

/** Caps, so a deck from somebody else cannot hand the pane something absurd. */
const MAX_PALETTE = 48;
const MAX_TEXT = 200;
const MIN_FONT = 2;
const MAX_FONT = 400;

/** A string, or undefined — never a number, an object, or something enormous. */
function textOr(v: unknown): string | undefined {
  if (typeof v !== "string") return undefined;
  const t = v.trim();
  return t && t.length <= MAX_TEXT ? t : undefined;
}

/**
 * Everything this module hands back, coerced and bounded. Built on a NULL-PROTOTYPE
 * object and copied key by key from a fixed list, so a deck carrying `{"__proto__": …}`
 * cannot reach `Object.prototype` through a later plain lookup.
 */
export function normalizeDeckStyle(raw: unknown): DeckStyle {
  const out = Object.create(null) as DeckStyle;
  if (!raw || typeof raw !== "object") return out;
  const r = raw as Record<string, unknown>;
  const palette = Array.isArray(r.palette)
    ? r.palette
        .map(textOr)
        .filter((c): c is string => !!c)
        .slice(0, MAX_PALETTE)
    : [];
  if (palette.length) out.palette = palette;
  const family = textOr(r.fontFamily);
  if (family) out.fontFamily = family;
  const size = finiteNumber(r.fontSize);
  if (size != null && size >= MIN_FONT && size <= MAX_FONT) out.fontSize = size;
  const negative = textOr(r.negative);
  if (negative) out.negative = negative;
  const neutral = textOr(r.neutral);
  if (neutral) out.neutral = neutral;
  return out;
}

/** True when the style carries nothing worth storing. */
export function isEmptyStyle(style: DeckStyle | null | undefined): boolean {
  return !style || Object.keys(style).length === 0;
}

const ESCAPES: Record<string, string> = { "&": "&amp;", "<": "&lt;", ">": "&gt;" };

/**
 * The part's XML: one element, the style as JSON inside it (the same JSON the pane
 * exports and the style box takes). Escaped, not CDATA, because CDATA cannot carry
 * `]]>` and a palette entry or font family is user text.
 */
export function styleToXml(style: DeckStyle): string {
  const json = JSON.stringify(normalizeDeckStyle(style));
  // The two characters JSON writes as they are and XML may not hold: PowerPoint would offer to repair the deck.
  const escaped = json.replace(/[\uFFFE\uFFFF]/g, "").replace(/[&<>]/g, (c) => ESCAPES[c]);
  return `<powerchartStyle xmlns="${DECK_STYLE_NS}" version="1">${escaped}</powerchartStyle>`;
}

/** The largest style part read; a bigger one is treated as unreadable, like a malformed one. */
const MAX_STYLE_XML = 64 * 1024;

/**
 * The text between the first `<powerchartStyle ...>` and the `</powerchartStyle>`
 * after it, or null. Found with indexOf, not a lazy regex, which is quadratic in
 * the number of unclosed openings.
 */
function styleElementBody(xml: string): string | null {
  const OPEN = "<powerchartStyle";
  const CLOSE = "</powerchartStyle>";
  const closeAt = xml.lastIndexOf(CLOSE);
  if (closeAt < 0) return null;
  for (let from = xml.indexOf(OPEN); from >= 0 && from < closeAt; from = xml.indexOf(OPEN, from + OPEN.length)) {
    // `<powerchartStyleX` is another element: the name must end here.
    if (/[A-Za-z0-9_]/.test(xml.charAt(from + OPEN.length))) continue;
    const tagEnd = xml.indexOf(">", from + OPEN.length);
    if (tagEnd < 0) return null;
    const close = xml.indexOf(CLOSE, tagEnd + 1);
    return close < 0 ? null : xml.slice(tagEnd + 1, close);
  }
  return null;
}

/**
 * The style a part carries, or null when it carries none this build understands.
 *
 * Forgiving about the XML around the payload (whitespace, attribute order) but it
 * must carry this module's namespace. Not parsed with `DOMParser`, which the
 * headless renderer and the test runner lack.
 */
export function styleFromXml(xml: string | null | undefined): DeckStyle | null {
  if (typeof xml !== "string" || xml.length > MAX_STYLE_XML || !xml.includes(DECK_STYLE_NS)) return null;
  const inner = styleElementBody(xml);
  if (inner === null) return null;
  const text = inner
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    // LAST, or `&amp;lt;` would come back as a real `<`.
    .replace(/&amp;/g, "&");
  try {
    const style = normalizeDeckStyle(JSON.parse(text));
    return isEmptyStyle(style) ? null : style;
  } catch {
    // Null, not an empty style: neither must overwrite what the user has in front of them.
    return null;
  }
}

/**
 * Which style the pane draws with, and why.
 *
 * THE DECK WINS BY DEFAULT, so a deck keeps its branding when it changes hands;
 * `prefer: "mine"` is the pane's override, and the buttons that change the style say which is in force.
 * Not a merge, deliberately: a mixed style is one neither source shows.
 */
export function resolveStyleFile(
  deck: DeckStyle | null | undefined,
  mine: DeckStyle | null | undefined,
  prefer: StylePreference = "deck",
): { style: DeckStyle; from: "deck" | "mine" | "none" } {
  const deckHas = !isEmptyStyle(deck);
  const mineHas = !isEmptyStyle(mine);
  if (prefer === "deck" && deckHas) return { style: deck as DeckStyle, from: "deck" };
  if (mineHas) return { style: mine as DeckStyle, from: "mine" };
  if (deckHas) return { style: deck as DeckStyle, from: "deck" };
  return { style: Object.create(null) as DeckStyle, from: "none" };
}
