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

const HAS_STAND_IN = /[\u2060\u{21b5}]/u;

/** Whether `text` holds a character the boxes use as a stand-in (the break glyph, the word joiner): typed into a box it would be read as a break. */
export const hasStandIn = (text: string): boolean => HAS_STAND_IN.test(text);

/**
 * The text a selection of the SHOWN value stands for: what the user sees, with the stand-ins read back. Done per
 * token over the whole value, not by `readBreaks` over the selected slice, because a selection can start inside a
 * two-character escape: the arrow alone (behind its joiner) is a literal arrow, which `readBreaks("↵")` would
 * have turned into a line break; the joiner alone is invisible and copies as nothing.
 */
export function shownSelectionText(shown: string, from: number, to: number): string {
  let out = "";
  for (let i = 0; i < shown.length;) {
    const next = shown[i + 1];
    const pair = shown[i] === ESCAPE && (next === ESCAPE || next === BREAK_GLYPH);
    if (pair) {
      if (from <= i + 1 && i + 1 < to) out += next;
      i += 2;
      continue;
    }
    if (i >= from && i < to) out += shown[i] === BREAK_GLYPH ? "\n" : shown[i];
    i++;
  }
  return out;
}

/** A cell in Excel's clipboard convention: in quotes, inner quotes doubled, so a break or tab stays inside ONE cell. */
export const quoteCell = (text: string): string => `"${text.replace(/"/g, '""')}"`;

/**
 * The reverse, for a pasted text that is exactly one quoted cell (one trailing terminator allowed) holding a line
 * break, a tab or a doubled quote; null for anything else. Narrow on purpose: `"Hello"` pasted into a title keeps its
 * quotes, while `"""Hello"""` (what a grid cell holding `"Hello"` copies as) is the cell `"Hello"`.
 */
export function unquoteCell(text: string): string | null {
  const body = text.replace(/\r\n$|[\r\n]$/, "");
  // Not one regex over the whole text: `(?:[^"]|"")*` recurses once per character, and a ~10 MB quoted paste overflowed
  // the stack before the paste handler could call preventDefault.
  if (body.length < 2 || body[0] !== '"' || body[body.length - 1] !== '"') return null;
  const quoted = body.slice(1, -1).replace(/""/g, "");
  if (quoted.includes('"')) return null;
  const inner = body.slice(1, -1).replace(/""/g, '"');
  return /["\r\n\t]/.test(inner) ? inner.replace(/\r\n|\r/g, "\n") : null;
}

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
 *
 * A GRID CELL TRAVELS AS A CELL (`asCell`). Excel's own convention for a cell that holds a break or a tab is to
 * wrap it in quotes, with inner quotes doubled (it does so for a cell holding a double quote, too), and the grid's paste already reads that back as ONE cell. The
 * bare "Revenue\n(EURm)" this used to write came back as two rows. The single-line boxes copy bare text: it is
 * a title or a footnote, headed for Word or a slide, where the quotes would show.
 */
export function wireBreakCopy(el: HTMLInputElement, asCell = false): void {
  const out = (e: ClipboardEvent, cut: boolean) => {
    const from = el.selectionStart ?? 0;
    const to = el.selectionEnd ?? 0;
    if (!e.clipboardData) return;
    let text = shownSelectionText(el.value, from, to);
    // Excel's own rule: a double quote, a break or a tab means the cell is wrapped. That is a CELL copy. A
    // selection inside the text is the text it shows (Excel's in-cell edit), so a quote alone is left bare;
    // a break or a tab is still wrapped, or it would end the cell where it lands.
    const whole = from === 0 && to >= el.value.length;
    const quote = asCell && (whole ? /["\r\n\t]/ : /[\r\n\t]/).test(text);
    // A selection with no stand-in (and nothing to quote) is left to the browser.
    if (!quote && !HAS_STAND_IN.test(el.value.slice(from, to))) return;
    if (quote) text = quoteCell(text);
    e.clipboardData.setData("text/plain", text);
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
    if (!/[\r\n\u2060\u{21b5}]/u.test(text) && unquoteCell(text) === null) return;
    // One trailing terminator is the clipboard's, not the user's (Excel ends everything it copies with one).
    e.preventDefault();
    // A quoted cell (what a grid cell copies as) is one value with its break, not text wrapped in quotes.
    el.setRangeText(
      showBreaks(unquoteCell(text) ?? text.replace(/\r\n$|[\r\n]$/, "")),
      el.selectionStart ?? 0,
      el.selectionEnd ?? 0,
      "end",
    );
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
