/**
 * WHAT STANDS FOR A LINE BREAK INSIDE A CELL, in the grid's inputs.
 *
 * `parseClipboardGrid` keeps the break in a quoted cell — Alt+Enter in a header
 * is the most ordinary thing in a finance table — and the model holds
 * "Revenue\n(EURm)". But each grid cell is an `<input type=text>`, and a text
 * input's value sanitisation strips line breaks. So the grid SHOWED
 * "Revenue(EURm)", the words run together over a label that the chart draws on
 * two lines, and the input listener wrote that stripped text back into the model
 * on the first keystroke: the break was gone for good with the words glued, in
 * the cell the user had only meant to add a character to. A label loaded from a
 * config ("Q1\n2024") failed the same way, since `dataToSheet` hands the grid
 * whatever the config holds.
 *
 * The model keeps the break — taking it out on the way in would alter the chart
 * of anyone who merely opened it — and the input shows a visible stand-in that
 * `readBreaks` turns back on the way out. Deleting the glyph deletes the break,
 * which is the only edit that should.
 *
 * The single-line text boxes of the options panel (footnote, axis title, label
 * suffix) and the chart title use the same mapping, for the same reason.
 */
export const BREAK_GLYPH = "\u{21b5}";
/**
 * A text that really contains the glyph (or the escape below) must come back as it went in, so each is shown
 * behind an invisible WORD JOINER: "↵" is a break, "\u2060↵" the glyph itself, "\u2060\u2060" the joiner itself.
 * Every escape in the shown text is a two-character token, so reading it left to right is unambiguous.
 */
const ESCAPE = "\u2060";
export const showBreaks = (cell: string): string =>
  String(cell ?? "")
    .replace(/[\u2060\u{21b5}]/gu, (c) => ESCAPE + c)
    .replace(/\r\n|[\r\n]/g, BREAK_GLYPH);
export const readBreaks = (shown: string): string =>
  shown.replace(/\u2060([\u2060\u{21b5}])|\u{21b5}/gu, (_all, escaped?: string) => escaped ?? "\n");
