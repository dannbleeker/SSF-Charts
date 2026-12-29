import { labelLines } from "./scene";

/**
 * The longest text any one field of a chart or an element may hold, in UTF-16 code units. Every text is measured, clipped and drawn
 * character by character, so a huge one is slow to lay out; text past the cap is cut and ends in an ellipsis.
 * Far above any real label. Documented in MANUAL.md ("Limits").
 */
export const MAX_TEXT_CHARS = 2000;

/** The most lines a text may hold. Each pass that places labels reads all lines of every label. More than a slide has room for in small text. */
export const MAX_TEXT_LINES = 40;

function firstLines(text: string): string {
  const lines = labelLines(text);
  return lines.length > MAX_TEXT_LINES ? `${lines.slice(0, MAX_TEXT_LINES).join("\n")}…` : text;
}

/**
 * `text` cut to `max` characters and `MAX_TEXT_LINES` lines with an ellipsis, never through a surrogate pair; anything else is returned as it came. A tab
 * (a list pasted from Word has one after each number) is a space, as it is measured and previewed: PowerPoint would jump to a tab stop.
 */
export function capText(text: string, max?: number): string;
export function capText(text: unknown, max?: number): unknown;
export function capText(text: unknown, max = MAX_TEXT_CHARS): unknown {
  if (typeof text !== "string") return text;
  if (text.length <= max) return firstLines(text).replace(/\t/g, " ");
  let end = max - 1;
  const last = text.charCodeAt(end - 1);
  if (last >= 0xd800 && last <= 0xdbff) end--;
  return firstLines(`${text.slice(0, end)}…`).replace(/\t/g, " ");
}

/**
 * A label as text, for whatever turned up where a label belongs: a number becomes its text, and null, undefined, an
 * object and a text with nothing to see in it (spaces, line breaks) become blank, which is what a gap in a category strip
 * looks like. The one place that says what a blank text is.
 */
export const labelText = (v: unknown): string => {
  const text = capText(v == null || typeof v === "object" ? "" : typeof v === "string" ? v : String(v));
  return /[^\s\p{Default_Ignorable_Code_Point}\p{Cc}\u2800]/u.test(text) ? text : "";
};

/**
 * The longest name of a category or a series. Lower than any other text's cap: a title is drawn once and a name in every label, and
 * each reader of a label (its width, its lines, its direction) reads all of it. A line of the smallest text across a slide is shorter.
 */
export const MAX_NAME_CHARS = 300;
export const nameText = (v: unknown): string => capText(labelText(v), MAX_NAME_CHARS);

/** A value that says nothing where a text belongs: an object or a list, and `true` or `false`, which is a switch (`"title": false`). */
export const isNoText = (v: unknown): boolean => (v !== null && typeof v === "object") || typeof v === "boolean";

/** Is this name the engine's own word for the rest ("Other")? A chart that has it already gets the rest in it, never a second one. */
export const isRest = (name: string, labels: { other?: string } | undefined): boolean =>
  name.trim().toLowerCase() === restName(labels).trim().toLowerCase();
export const restName = (labels: { other?: string } | undefined): string => labels?.other ?? "Other";

/** A label for a place with room for one line (a KPI tile's texts, an agenda's rows): its lines, less the blank ones, with a space between them. */
export const oneLine = (v: unknown): string =>
  labelLines(isNoText(v) ? "" : labelText(v))
    .map((line) => line.trim())
    .filter(Boolean)
    .join(" ");
