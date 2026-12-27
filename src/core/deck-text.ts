/** How long a piece of text read from a deck (a title, a kind) may be where a note or a trace repeats it. */
export const DECK_TEXT_CHARS = 80;

/**
 * A deck's text as one short line: cut to `max` characters with an ellipsis, never between the halves of a surrogate pair.
 * Line breaks and other controls are spaces, and the marks that would turn round the text after them are left out.
 * Whatever a stored file holds is accepted: a number reads as its digits, anything that is not text or a number as nothing.
 */
export function clipDeckText(value: unknown, max = DECK_TEXT_CHARS): string {
  const raw =
    typeof value === "string" ? value : typeof value === "number" && Number.isFinite(value) ? String(value) : "";
  // The controls are the point of the pattern.
  const text = raw
    .replace(/[\u202a-\u202e\u2066-\u2069]/g, "")
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u001f\u007f-\u009f\u2028\u2029]+/g, " ");
  if (text.length <= max) return text;
  let end = max - 1;
  const last = text.charCodeAt(end - 1);
  if (last >= 0xd800 && last <= 0xdbff) end--;
  return text.slice(0, end) + "…";
}
