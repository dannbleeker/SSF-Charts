/**
 * Reading clipboard text into a grid of cell strings: quoted TSV first, then CSV with its own number-aware checks.
 *
 * `parseClipboardGrid` / `parseClipboardBlock`, the delimited reader, the sheet's row and column ceilings a paste is
 * cut to, and `isPlainCell` (whether the text is one cell the browser may paste on its own). Writing the block into
 * the sheet, and what the pane says about it, stays in `datasheet.ts`.
 *
 * Moved out of datasheet.ts unchanged.
 */

import { MAX_CATEGORIES, MAX_DATA_CELL_CHARS, MAX_SERIES } from "../core/chart";
import { fromEuropeanNumber, rawCellValue } from "./cell-number";

/**
 * A CLIPBOARD BLOCK READ AS QUOTED TSV, which is what Excel actually writes.
 *
 * This used to be `text.replace(/\r/g, "").split("\n")` and then `split("\t")`
 * per row — unquoted TSV. Excel's `text/plain` clipboard quotes any cell whose
 * content holds a line break, a tab or a double quote, and keeps the break
 * inside the quotes, exactly as it does for CSV. Nothing here knew that.
 *
 * So a wrapped header — the most ordinary thing in a finance table, Alt+Enter
 * inside a cell — arrived as `"Revenue\n(EURm)"\t2024\t2025` and the break was
 * read as the end of the row. One pasted row became two, every later row landed
 * on the wrong series, and the sheet said nothing. Same family as the
 * CHAR(11)/CHAR(10) lesson: the character Alt+Enter really produces is the one
 * nothing was looking for.
 *
 * AND THE TRAILING BLANK, which is the second defect in the same three lines.
 * Excel appends exactly ONE row terminator, but the old code popped empty lines
 * in a `while`. In a single-column copy a blank CELL is an empty line — the
 * comment it sat under said precisely that, and used it to justify keeping
 * INTERIOR blanks before eating the trailing ones. Copying `10, 20, 30, ,` (two
 * deliberate blanks at the end) wrote three cells and left the sheet's old
 * fourth and fifth values showing underneath. Exactly one terminator is
 * dropped now, because exactly one is what is appended.
 */
export function parseClipboardGrid(text: string): string[][] {
  return parseClipboardBlock(text).grid;
}

/**
 * The most a sheet can hold, and so the most a paste can bring: the chart's 4096 categories across and 256 series
 * down, plus the header row and the name column. A clipboard is not bounded by anything, and the grid is one
 * <input> with listeners per cell: 3 MB of line breaks was 3,000,000 rows.
 */
export const MAX_SHEET_ROWS = MAX_SERIES + 1;
export const MAX_SHEET_COLS = MAX_CATEGORIES + 1;

/** What a reader had to leave out: set when the text ran past the sheet's rows or columns. */
interface Cut {
  hit: boolean;
}

/** `parseClipboardGrid`, and whether the text ran past what a sheet holds (the grid then ends at the limit). */
export function parseClipboardBlock(text: string): { grid: string[][]; cut: boolean } {
  const tabCut: Cut = { hit: false };
  const tabbed = parseDelimited(text, "\t", tabCut);
  // Tab-separated is the clipboard's own format and is never second-guessed.
  if (tabbed.some((r) => r.length > 1)) return { grid: tabbed, cut: tabCut.hit };
  const csvCut: Cut = { hit: false };
  const csv = csvBlock(text, tabbed, csvCut);
  return csv ? { grid: csv, cut: csvCut.hit } : { grid: tabbed, cut: tabCut.hit };
}

/**
 * A pasted block with NO tab that is really CSV — a table copied out of an email,
 * a web page, a .csv opened in Notepad — as its columns; null when it is not one.
 *
 * Without this every line landed whole in one cell, "Region,2024,2025" under
 * column A. The test is deliberately strict, because the same text is also what a
 * single column of ordinary values looks like. A comma or a semicolon splits only
 * when EVERY line has the same number of fields, at least two, over at least two
 * lines: one line is one value ("1,234"), and ragged lines are prose. The
 * semicolon is tried first (a decimal-comma Excel writes `1,5;2,5`), then the
 * comma. Two further refusals, both for single-column data that happens to hold
 * commas: a block whose every line is ONE number ("1,234", "1,5" — a column of
 * thousands or of Danish decimals), and a block whose every comma is followed by
 * a space ("Smith, John" — a column of names). Fields in double quotes keep their
 * commas, as in CSV. A block of "3,5 kg" / "DKK 1.234,50" / "1,234 units" is refused
 * like a block of bare numbers: the comma is inside the number (`isOneValue`).
 */
function csvBlock(text: string, whole: string[][], cut: Cut): string[][] | null {
  if (whole.length < 2) return null;
  for (const delim of [";", ","]) {
    cut.hit = false;
    const grid = parseDelimited(text, delim, cut);
    const width = grid[0].length;
    if (width < 2 || grid.some((r) => r.length !== width)) continue;
    if (delim === "," && whole.every((r) => isOneNumber(r[0] ?? ""))) continue;
    // "Smith, John": two fields, the second after a space. With more fields ("Region, 2024, 2025") that is how a CSV is typed.
    if (delim === "," && width === 2 && grid.every((r) => r[1].startsWith(" "))) continue;
    return grid;
  }
  return null;
}

/** A number written with a comma — decimal ("3,5", "1.234,50"), thousands ("1,234") or Swiss ("1'234,50") — and not a year ahead of a comma. */
const COMMA_NUMBER = String.raw`[-+]?(?:\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d{1,3}(?:['’]\d{3})+,\d+|\d{1,3}(?:\.\d{3})*,\d+|(?!(?:19|20)\d\d,)\d+,\d+)`;

/**
 * ISO 4217 codes that are also ordinary words, names or units ("Top", "All", "Try", "Pen", "Cup", "Bob", "Mad",
 * "Ron", "Rub", "Mop", "Kgs"). Only the UPPER-case spelling is a currency: "Top 10,5" is a label and a value.
 */
const WORDLIKE_CODES = new Set(
  "ALL ANG BAM BOB COP CUP DOP GEL KGS LAK MAD MNT MOP NAD PEN RON RUB SOS STN TOP TRY WST".split(" "),
);
/**
 * The words that may stand ahead of such a number as a currency. Any three capitals ("DKK", "TRY") match
 * through the pattern below. Listed here, read in ANY case ("dkk", "Dkk"), are the other ISO 4217 codes and
 * the abbreviations people actually write; the codes that are also words (WORDLIKE_CODES) are left out, so
 * they match in capitals only. A whole list rather than "any short word", because "Week 1,5" and "Jan 5,3"
 * are a label and a value, and must still split.
 */
const CURRENCY_WORDS = [
  ...`AED AFN ALL AMD ANG AOA ARS AUD AWG AZN BAM BBD BDT BGN BHD BIF BMD BND BOB BRL BSD BTN BWP BYN BZD CAD CDF CHF CLP CNY COP CRC
  CUP CVE CZK DJF DKK DOP DZD EGP ERN ETB EUR FJD FKP GBP GEL GHS GIP GMD GNF GTQ GYD HKD HNL HTG HUF IDR ILS INR IQD IRR ISK JMD JOD
  JPY KES KGS KHR KMF KPW KRW KWD KYD KZT LAK LBP LKR LRD LSL LYD MAD MDL MGA MKD MMK MNT MOP MRU MUR MVR MWK MXN MYR MZN NAD NGN NIO
  NOK NPR NZD OMR PAB PEN PGK PHP PKR PLN PYG QAR RON RSD RUB RWF SAR SBD SCR SDG SEK SGD SHP SLE SOS SRD SSP STN SVC SYP SZL THB TJS
  TMT TND TOP TRY TTD TWD TZS UAH UGX USD UYU UZS VES VND VUV WST XAF XCD XOF XPF YER ZAR ZMW ZWL`
    .split(/\s+/)
    .filter((c) => !WORDLIKE_CODES.has(c)),
  ...["kr", "Rs", "Fr", "Sfr", "Ft", "zł", "zl", "Kč", "Kc", "Lei", "Rp", "RM", "kn", "Tk"],
];
/** "kč" as a pattern that reads either case of every letter: [kK][čČ]. (The regex is case-sensitive elsewhere.) */
const anyCase = (word: string): string =>
  [...word].map((c) => (c.toLowerCase() !== c.toUpperCase() ? `[${c.toLowerCase()}${c.toUpperCase()}]` : c)).join("");
const CURRENCY_PREFIX = [...CURRENCY_WORDS.map(anyCase), "[A-Z]{3}"].join("|");
const ONE_VALUE = new RegExp(
  // A currency sign, or a currency CODE or abbreviation ("DKK 1.234,50", "kr. 12,50", "Kč 12,50"), then the number, then
  // a unit ("3,5 kg", "1,234 units"). Not any short word: "Week 1,5" is a label and a value, and must split.
  String.raw`^\s*(?:(?:${CURRENCY_PREFIX})\.?\s*|R\$\s*|[^\p{L}\p{N}\s,;]{1,3}\s*)?${COMMA_NUMBER}(?:\s*[^\p{N}\s,;][^\p{N},;]{0,15})?\s*$`,
  "u",
);

/**
 * One value that has a comma INSIDE its number and a unit or currency beside it. `readNumberText`
 * takes the dressing Excel puts on a displayed number, not a unit, so a column of "3,5 kg" was read
 * as two fields, "3" and "5 kg", and split into two columns.
 */
const isOneValue = (line: string): boolean => line.length <= MAX_DATA_CELL_CHARS && ONE_VALUE.test(line);

/**
 * The line is ONE number: a value the sheet reads ("1,234"), or a comma number ("10,20" can be 10.2), also as Excel displays
 * a European one ("€1.234,50", "(1.234,50)", "1 234,5"). Not "1,2,3" or "2023,2024,2025", which `readNumberText` takes whole as a run of digits and commas but are fields of a row.
 */
const isOneNumber = (line: string): boolean => {
  // Not a date: "Jan 5,3" reads as one, and is a label and a value.
  const reads = (text: string) => {
    const v = rawCellValue(text);
    return Number.isFinite(v.n) && !v.date;
  };
  const t = line.trim();
  // One comma is a decimal mark, unless a year stands ahead of it ("2023,5" is a row).
  const european = t.split(",").length === 2 && !/^(?:19|20)\d\d,/.test(t);
  return reads(t) || isOneValue(line) || (european && reads(fromEuropeanNumber(t)));
};

/** `parseClipboardGrid`'s reader: quoted cells, one terminator, `delim` between cells. */
function parseDelimited(text: string, delim: string, cut: Cut): string[][] {
  const s = String(text ?? "")
    // A byte-order mark opens a UTF-8 file (and Excel's "Unicode Text" copy). It is not data: left on, it joined the
    // first cell, and a quoted first cell never opened its quote because the quote no longer stood at the cell's start.
    .replace(/^\uFEFF/, "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n");
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = "";
  let quoted = false;
  // The text read since the last piece was added to `cell`, as the range [runStart, i): a cell is built from a few
  // slices, never a character at a time. A cell of 32,767 characters built by `+=` is a chain of that many string
  // nodes, and 600 of them cost 2.5 s of garbage collection and another 1.5 s to flatten, before any reader saw them.
  let runStart = 0;
  const flush = (end: number) => {
    if (end > runStart) cell += s.slice(runStart, end);
  };
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (quoted) {
      // `""` inside a quoted cell is one literal quote — Excel's own escape.
      if (ch === '"' && s[i + 1] === '"') {
        flush(i);
        cell += '"';
        i++;
        runStart = i + 1;
      } else if (ch === '"') {
        flush(i);
        quoted = false;
        runStart = i + 1;
      }
      continue;
    }
    // A quote only OPENS a cell at its start. A stray quote mid-cell is data,
    // which is how a cell like `5" pipe` survives.
    if (ch === '"' && cell === "" && runStart === i) {
      quoted = true;
      runStart = i + 1;
    } else if (ch === delim) {
      flush(i);
      if (row.length < MAX_SHEET_COLS) row.push(cell);
      else cut.hit = true;
      cell = "";
      runStart = i + 1;
    } else if (ch === "\n") {
      flush(i);
      if (row.length < MAX_SHEET_COLS) row.push(cell);
      else cut.hit = true;
      rows.push(row);
      row = [];
      cell = "";
      runStart = i + 1;
      // Past the last row a sheet holds: the rest is not read at all, so a huge paste costs what its first rows cost.
      if (rows.length >= MAX_SHEET_ROWS && i + 1 < s.length) {
        cut.hit = true;
        return rows;
      }
    }
  }
  flush(s.length);
  if (row.length < MAX_SHEET_COLS) row.push(cell);
  else cut.hit = true;
  rows.push(row);
  const last = rows[rows.length - 1];
  if (rows.length > 1 && last.length === 1 && last[0] === "") rows.pop();
  return rows;
}

/**
 * IS THIS CLIPBOARD TEXT ONE PLAIN CELL — one the browser can paste into the
 * focused input exactly as it stands?
 *
 * That is the paste gate's stated rule ("a single cell goes to the browser's
 * default"), and it used to be tested as "contains a tab or a newline". Both
 * halves of that were wrong for real clipboards:
 *
 *  - Excel appends a row terminator to EVERYTHING it copies, so a single copied
 *    cell arrives as `value\r\n`. It contains "\n", was taken over, and replaced
 *    the cell's whole content even with the caret in the middle of text the user
 *    was typing — while the identical text copied from anywhere else (no
 *    terminator) was inserted at the caret. Where the text came from decided it.
 *  - A column written with lone carriage returns (older Mac Excel) has neither
 *    "\t" nor "\n", so it skipped `parseClipboardGrid`, which reads a lone CR as
 *    a row break on purpose. The browser joined it into one cell, "10 20 30".
 *
 * So the question is put to the PARSED block: one row, one cell, and a cell that
 * is the clipboard text itself less its single terminator. A cell the parser had
 * to interpret — quotes round an Alt+Enter break — is not plain, because the
 * browser would paste the quotes and turn the break into a space.
 */
export function isPlainCell(text: string, grid: string[][]): boolean {
  return grid.length === 1 && grid[0].length === 1 && grid[0][0] === text.replace(/\r\n$|[\r\n]$/, "");
}
