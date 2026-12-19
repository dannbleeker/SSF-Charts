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

/**
 * COPY, CUT AND PASTE ACROSS THE STAND-INS.
 *
 * The browser's own copy takes the text the box SHOWS, so a header with an Alt+Enter break
 * left "Revenue↵(EURm)" on the clipboard and a literal arrow came out behind an invisible word
 * joiner: the stand-ins this file invents for the input's sake leaked into Excel, Word and the
 * next chart. A copy or cut of a selection that holds a stand-in now writes `readBreaks` of it, the
 * text the cell really holds; a selection with none is left to the browser. Paste is the
 * other direction: a text input strips the newlines of what is pasted into it (the words run
 * together), so a pasted break goes in as the same stand-in a typed one shows.
 *
 * Every single-line text box that shows breaks is wired through these two. The grid's cells take only
 * the first: their paste has a handler of its own (a block of cells, a European number).
 */
export function wireBreakCopy(el: HTMLInputElement): void {
  const selected = () => el.value.slice(el.selectionStart ?? 0, el.selectionEnd ?? 0);
  const out = (e: ClipboardEvent, cut: boolean) => {
    const shown = selected();
    if (!/[⁠\u{21b5}]/u.test(shown) || !e.clipboardData) return;
    e.clipboardData.setData("text/plain", readBreaks(shown));
    e.preventDefault();
    if (cut) {
      el.setRangeText("", el.selectionStart ?? 0, el.selectionEnd ?? 0, "end");
      el.dispatchEvent(new Event("input", { bubbles: true }));
    }
  };
  el.addEventListener("copy", (e) => out(e, false));
  el.addEventListener("cut", (e) => out(e, true));
}

/** The paste half: see `wireBreakCopy`. */
export function wireBreakPaste(el: HTMLInputElement): void {
  el.addEventListener("paste", (e) => {
    const text = e.clipboardData?.getData("text/plain") ?? "";
    if (!/[\r\n\u2060\u{21b5}]/u.test(text)) return;
    // One trailing terminator is the clipboard's, not the user's (Excel ends everything it copies with one).
    e.preventDefault();
    el.setRangeText(showBreaks(text.replace(/\r\n$|[\r\n]$/, "")), el.selectionStart ?? 0, el.selectionEnd ?? 0, "end");
    el.dispatchEvent(new Event("input", { bubbles: true }));
  });
}

/** Single-line boxes that show breaks: copy, cut and paste all cross the stand-ins. */
export function wireBreakBox(...boxes: HTMLInputElement[]): void {
  for (const el of boxes) {
    wireBreakCopy(el);
    wireBreakPaste(el);
  }
}
