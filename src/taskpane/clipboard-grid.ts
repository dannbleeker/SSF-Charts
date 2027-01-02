/** Reading clipboard text into a grid of cell strings: quoted TSV first, then CSV with its own number-aware checks. */

import { MAX_CATEGORIES, MAX_SERIES } from "../core/chart";
import { MAX_DATA_CELL_CHARS, parseDateToken } from "../core/format";
import { GROUP_GAP } from "../core/native-digits";
import { fromEuropeanNumber, rawCellValue } from "./cell-number";
import { anyCase, CURRENCY_ABBREVIATION_PATTERN, ISO_CURRENCY_CODES } from "../core/currency-codes";

/**
 * A clipboard block read as QUOTED TSV, which is what Excel writes: a cell holding a line break, a tab or a double quote is quoted
 * and the break stays inside the quotes, so a wrapped header (Alt+Enter) is one cell, not two rows. Exactly ONE trailing row
 * terminator is dropped, because exactly one is appended: a blank cell at the end of a one-column copy is an empty line and stays.
 */
export function parseClipboardGrid(text: string): string[][] {
  return parseClipboardBlock(text).grid;
}

/**
 * The most a sheet can hold, and so the most a paste can bring: the chart's categories across and series down, plus the header row
 * and the name column. A clipboard is unbounded and the grid is one <input> with listeners per cell.
 */
export const MAX_SHEET_ROWS = MAX_SERIES + 1;
export const MAX_SHEET_COLS = MAX_CATEGORIES + 1;

/**
 * Zero in Excel's comma styles, " -   ": the format keeps the room of its decimals and of a parenthesis or a currency behind the dash,
 * three blanks for two decimals, one for none, seven beside a "kr." column. Those blanks tell it from a dash somebody typed. Written
 * into the sheet as 0, because the sheet trims its cells.
 */
const COMMA_STYLE_ZERO = /^[ \u{a0}]{0,3}-[ \u{a0}]{3,20}$/u;
/**
 * The same with fewer blanks, which says it only in a block whose numbers wear the style too. It pads a positive number on both sides
 * (" 1,200 "), a negative one in parentheses ahead of it (" (500)"), and one with a minus behind it ("-500 ").
 */
const PADDED_DASH = /^[ \u{a0}]{1,3}-[ \u{a0}]{1,2}$/u;
const STYLED_NUMBER =
  /^(?:[ \u{a0}]{1,20}[^ \u{a0}](?:.{0,40}[^ \u{a0}])?[ \u{a0}]{1,20}|[ \u{a0}]{1,20}\(.{1,40}\)|-.{0,40}\p{Nd}[ \u{a0}]{1,20})$/u;

/** The grid with those dashes as 0. `padded` is false for a CSV, where people put a blank on both sides of what they type. */
function withZeros(grid: string[][], padded: boolean): string[][] {
  const isStyled = (c: string) => STYLED_NUMBER.test(c) && readsAsOne(c.trim());
  const styled = padded && grid.some((r) => r.some(isStyled));
  const isZero = (c: string) => COMMA_STYLE_ZERO.test(c) || (styled && PADDED_DASH.test(c));
  return grid.map((r) => r.map((c) => (isZero(c) ? "0" : c)));
}

/** What a reader had to leave out: set when the text ran past the sheet's rows or columns. */
interface Cut {
  hit: boolean;
}

/** `parseClipboardGrid`, and whether the text ran past what a sheet holds (the grid then ends at the limit). */
export function parseClipboardBlock(text: string): { grid: string[][]; cut: boolean } {
  const tabCut: Cut = { hit: false };
  const tabbed = parseDelimited(text, "\t", tabCut);
  // Tab-separated is the clipboard's own format and is never second-guessed.
  if (tabbed.some((r) => r.length > 1)) return { grid: withZeros(tabbed, true), cut: tabCut.hit };
  const csvCut: Cut = { hit: false };
  const csv = csvBlock(text, tabbed, csvCut);
  return csv ? { grid: withZeros(csv, false), cut: csvCut.hit } : { grid: withZeros(tabbed, true), cut: tabCut.hit };
}

/**
 * A pasted block with NO tab that is really CSV (a table from an email, a web page, a .csv in Notepad), as its columns; null when it
 * is not one. Deliberately strict, because a single column of ordinary values looks the same: a comma or semicolon splits only when
 * EVERY line has the same number of fields, at least two, over at least two lines. The semicolon is tried first (a decimal-comma
 * Excel writes `1,5;2,5`). Refused as single-column data: lines that are each ONE number ("1,234", "1,5"), two-field lines whose
 * second field starts with a space ("Smith, John"), whole dates with commas, and a number with its unit or currency (`isOneValue`).
 */
function csvBlock(text: string, whole: string[][], cut: Cut): string[][] | null {
  if (whole.length < 2) return null;
  for (const delim of [";", ","]) {
    cut.hit = false;
    const grid = parseDelimited(text, delim, cut);
    const width = grid[0].length;
    if (width < 2 || grid.some((r) => r.length !== width)) continue;
    // A first line that is one heading ("Sales, net, USD", "Owner (Last,First)") is not counted: the lines under it decide.
    const from = delim === "," && isOneHeading(whole[0][0] ?? "") && !namesAKeyedTable(whole) ? 1 : 0;
    const lines = whole.slice(from);
    if (delim === "," && lines.every((r) => isOneNumber(r[0] ?? ""))) continue;
    // "Smith, John": two fields, the second after a space. With more fields ("Region, 2024, 2025") that is how a CSV is typed.
    if (delim === "," && width === 2 && grid.slice(from).every((r) => r[1].startsWith(" "))) continue;
    // "Monday, January 5, 2026" (Excel's long date) or "Jan 5, 2026, 10:30 AM": one cell a line.
    if (delim === "," && lines.every((r) => DATE_WITH_COMMAS.test(r[0] ?? "") && parseDateToken(r[0]) != null))
      continue;
    return grid;
  }
  return null;
}

/** A cell that is a whole date with commas in it: a weekday and a date, or a month, its day and a four-digit year, then at most a time. "Mar 1, 2026, 150" and "Jan 5,100" are rows of a table. */
const DATE_WITH_COMMAS =
  /^\s*(?:(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*\.?,[^,]*(?:,\s*\d{4}(?: \d{1,2}:\d\d[^,]*|\s*))?|[a-z]{3,9}\.? \d{1,2}, \d{4}(?: \d{1,2}:\d\d[^,]*|\s*))(?:,\s*\d{1,2}:\d\d[^,]*)?$/i;

/**
 * ISO 4217 codes that are also ordinary words or units ("Top", "All", "Try", "Kgs"). Only the UPPER-case spelling is a currency:
 * "Top 10,5" is a label and a value.
 */
const WORDLIKE_CODES = new Set(
  "ALL ANG BAM BOB COP CUP DOP GEL KGS LAK MAD MNT MOP NAD PEN RON RUB SOS STN TOP TRY WST".split(" "),
);
/**
 * The ISO codes that may stand ahead of such a number as a currency, read in ANY case ("dkk"); WORDLIKE_CODES are left out, so they
 * match in capitals only, and any three capitals match through `[A-Z]{3}`. A whole list rather than "any short word", because
 * "Week 1,5" and "Jan 5,3" are a label and a value and must still split.
 */
const CURRENCY_PREFIX = [...ISO_CURRENCY_CODES.filter((c) => !WORDLIKE_CODES.has(c)).map(anyCase), "[A-Z]{3}"].join(
  "|",
);
const UNIT = String.raw`(?:%|'000|000s|kg|g|t|km|m2|m²|m|mio|mia|mill|mn|bn|k|thousands?|millions?|billions?|hrs?|pcs|stk|FTE|${CURRENCY_PREFIX}|${CURRENCY_ABBREVIATION_PATTERN}|[$€£¥])\.?`;
/** An ISO code or a currency's own abbreviation or sign, as a unit in a heading carries it. */
const MONEY = `(?:${CURRENCY_PREFIX}|${CURRENCY_ABBREVIATION_PATTERN}|[$€£¥])`;
/** A heading's words, in any case ("Units", "Pct.", "FTEs"): counted things, shares, times, sizes and what a CO2 figure is in. */
const HEADING_WORDS =
  "pct percent procent units? hours? timer days? dage weeks? uger months? måneder years? år tonnes? tons? litres? liters? thousands? millions? billions? tusinde? pcs stk styk hrs? ftes? co2e? m3 m³ m2 m² mio mia mill min minutes? sek seconds? antal index headcount kg km bn millioner mdr kvm km2 sqm bps"
    .split(" ")
    .map((word) => word.replace(/\p{Ll}/gu, (c) => `[${c}${c.toUpperCase()}]`))
    .join("|");
/**
 * The units a heading ends on beside those of a number: a thousand of money ("t.kr.", "tDKK", "1000 kr.", "DKKm", "MDKK", "$m"),
 * a million of one ("mio.kr.", "mia. kr."), "DKK in millions", shares, weights of CO2, data sizes and the words above. Only a
 * heading reads these: in a cell they are no part of a number.
 */
const HEADING_ONLY = String.raw`per cent|% of total|(?:[mM](?:io|ia)|bn|[tT]usind)\.? ?[kK]r\.?|[tT]\.? ?(?:[kK]r\.?|${MONEY})|(?:thousands?|millions?|billions?) of ${MONEY}|${MONEY} in (?:thousands|millions|billions)|1[.,]?000|${MONEY}(?:m|mn|bn|k|mio|t)\.?|(?:[mMk]|bn|BN|mio)${MONEY}|${HEADING_WORDS}|pp|[kKmM]?[tT]CO2e?|[kK]?[tT]|[kKMGT]B|[kMGT]?Wh|[kMG]W|cm|mm|ha|M|000|(?:pct\.?|%)-point|[lL]/100 ?km`;
const HEADING_ANY = `(?:${HEADING_ONLY}|${UNIT})`;
/** What a unit may be per: any unit, and the things that name a column when they stand alone ("DKK/share", "km/h", "l/100 km"). */
const HEADING_TOKEN = `${HEADING_ANY}(?:/(?:${HEADING_ANY}|share|h|s|100 ?km))?`;
/** One token of what a heading ends on, in brackets or not, and the spaces behind it. Sticky: read once each, left to right. */
const HEADING_UNIT_AT = new RegExp(String.raw`\(?(?:${HEADING_TOKEN})\.?\)?(?=[ /]|$) *`, "uy");

/** Whether `tail`, what follows a heading's last comma, is a space and then units only ("USD", "mio. kr.", "i mio. kr.", "in %"). */
const endsOnUnit = (tail: string): boolean => {
  const lead = /^ +(?:(?:in|i) +)?/.exec(tail);
  if (!lead || lead[0].length === tail.length) return false;
  HEADING_UNIT_AT.lastIndex = lead[0].length;
  while (HEADING_UNIT_AT.test(tail)) if (HEADING_UNIT_AT.lastIndex === tail.length) return true;
  return false;
};

/**
 * A heading that ends on one bare word ("Month, Index", "Age, antal") over three or more lines whose first field counts up by one: those are
 * a table's row numbers, so the word is a column name and not a unit of the one column.
 */
const namesAKeyedTable = (lines: string[][]): boolean => {
  const heading = lines[0][0] ?? "";
  if (!/, +\p{L}+\p{Nd}?\s*$/u.test(heading) || lines.length < 4) return false;
  const keys = lines.slice(1).map((r) => /^\s*(\d+),/.exec(r[0] ?? "")?.[1]);
  return keys.every((k, i) => k !== undefined && (i === 0 || Number(k) === Number(keys[i - 1]) + 1));
};

/** One heading with commas in it: they all stand inside brackets, or what follows the last is its unit. */
const isOneHeading = (line: string): boolean => {
  let depth = 0;
  let commas = 0;
  let outside = 0;
  for (const c of line) {
    if (c === "(") depth++;
    else if (c === ")") depth--;
    else if (c === ",") {
      commas++;
      if (depth <= 0) outside++;
    }
  }
  if (!commas) return false;
  const last = line.slice(line.lastIndexOf(",") + 1).trimEnd();
  return outside === 0 || (last.length <= 40 && endsOnUnit(last));
};

/** The digits a unit has of its own stand right behind a letter, or inside it behind a slash or a caret ("m2", "CO2", "l/100 km", "m^2"). Right behind the number a slash is a date's ("3/15/2026"), and after a space they are another field's ("5 Jan 2024"). A power is one digit behind a minus ("m s-2"); "Jan-24" is a month. */
const UNIT_DIGITS = String.raw`[\p{L}/^]\p{Nd}{1,4}|[\p{L}^][\u{2212}-]\p{Nd}(?!\p{Nd})`;
/** What the number between them is spelled with, up to its last digit: a mark behind that is the unit's ("5,5'"). `readsAsOne` says whether it is one. */
const NUMBER_BODY = String.raw`[-+\u{2212}]?\p{Nd}(?:(?:[.,]|${GROUP_GAP})*\p{Nd})*`;
const DRESSED_VALUE = new RegExp(
  // A currency sign, code or abbreviation ("DKK 1.234,50", "kr. 12,50"), then the number, then a unit ("3,5 kg", "4,5 m²", "1,5 t CO2e"). Not any short word.
  String.raw`^\s*(?:(?:(?:${CURRENCY_PREFIX})\.?|${CURRENCY_ABBREVIATION_PATTERN})\s*|R\$\s*|[^\p{L}\p{N}\s,;]{1,3}\s*)?(${NUMBER_BODY})(?:\s*(?:\p{L}\p{Nd}{1,4}|[^\p{N}\s,;])(?:${UNIT_DIGITS}|[^\p{Nd},;]){0,15})?\s*$`,
  "u",
);

/** The text is one number, as the sheet reads it, or with a comma for its decimals. */
const readsAsOne = (t: string): boolean => {
  // Not a date: "Jan 5,3" reads as one, and is a label and a value.
  const reads = (text: string) => {
    const v = rawCellValue(text);
    return Number.isFinite(v.n) && !v.date;
  };
  // Two dots and no comma group a European number ("1.234.567"). One comma is a decimal mark, unless a year stands ahead of it ("2023,5" is a row).
  const commas = t.split(",").length - 1;
  const european = commas === 1 ? !/^(?:19|20)\d\d,/.test(t) : commas === 0 && t.split(".").length > 2;
  return reads(t) || (european && reads(fromEuropeanNumber(t)));
};

/**
 * One value with a unit or currency beside its number. `readNumberText` takes the dressing Excel puts on a displayed number, not a
 * unit, so "3,5 kg" would otherwise split into "3" and "5 kg". The number itself is asked of the same reader as one that stands alone.
 */
const isOneValue = (line: string): boolean => {
  const body = line.length <= MAX_DATA_CELL_CHARS ? DRESSED_VALUE.exec(line)?.[1] : undefined;
  return body !== undefined && readsAsOne(body.trim());
};

/**
 * The line is ONE number: a value the sheet reads ("1,234"), a comma number ("10,20" can be 10.2), or a European one as Excel
 * displays it ("€1.234,50", "(1.234,50)", "1 234,5"). Not "1,2,3" or "2023,2024,2025", which are fields of a row.
 */
const isOneNumber = (line: string): boolean => readsAsOne(line.trim()) || isOneValue(line);

/** `parseClipboardGrid`'s reader: quoted cells, one terminator, `delim` between cells. */
function parseDelimited(text: string, delim: string, cut: Cut): string[][] {
  const s = String(text ?? "")
    // A byte-order mark is not data: left on, it joined the first cell, and a quoted first cell never opened its quote.
    .replace(/^\uFEFF/, "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n");
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = "";
  let quoted = false;
  // The text since the last piece was added to `cell`, as the range [runStart, i): a cell is built from slices, not a character at a
  // time, because a 32,767-character cell built by `+=` is a chain of string nodes that costs seconds in garbage collection.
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
 * Whether this clipboard text is ONE plain cell, which the browser can paste into the focused input as it stands. Asked of the
 * PARSED block: one row, one cell, equal to the text less its single terminator. Excel appends a terminator to everything it
 * copies, so a single cell arrives as `value\r\n`; a column of lone carriage returns has no tab or newline but is still rows. A cell
 * the parser interpreted (quotes round an Alt+Enter break) is not plain: the browser would paste the quotes.
 */
export function isPlainCell(text: string, grid: string[][]): boolean {
  return grid.length === 1 && grid[0].length === 1 && grid[0][0] === text.replace(/\r\n$|[\r\n]$/, "");
}
