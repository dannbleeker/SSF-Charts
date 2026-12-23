import { isImeKey } from "./ime-key";
import type { ChartData } from "../core/types";
import { MAX_CATEGORIES, MAX_DATA_CELL_CHARS, MAX_SERIES } from "../core/chart";
import { maxOf, minOf } from "../core/agg";
import { isTotalToken } from "../core/layout/waterfall";
import { GANTT_DATE_ROW, localeTag, parseDateToken } from "../core/format";
import { readBreaks, showBreaks, wireBreakCopy } from "./line-breaks";
import { ISO_CURRENCY_PATTERN } from "./currency-codes";
import { pluralKey } from "./i18n";
import { tableTextFromHtml } from "./clipboard-html";
import {
  blockNote,
  clipChartData,
  fitBlockToBudget,
  growNote,
  cellBudget,
  sheetWindow,
  windowNote,
  windowRefusal,
} from "./sheet-budget";

export interface SheetModel {
  /** Raw cell text; row 0 = category names, column 0 = series names. */
  cells: string[][];
}

// --- Formulas ----------------------------------------------------------------

/** Column letters → 0-based index (A=0, Z=25, AA=26 …). */
function colIndex(letters: string): number {
  let v = 0;
  for (const ch of letters.toUpperCase()) v = v * 26 + (ch.charCodeAt(0) - 64);
  return v - 1;
}

/** 0-based index → column letters (0=A, 25=Z, 26=AA …), colIndex's inverse. */
function colLetters(index: number): string {
  let s = "";
  for (let i = index; i >= 0; i = Math.floor(i / 26) - 1) s = String.fromCharCode(65 + (i % 26)) + s;
  return s;
}

/**
 * The grid's rows and columns must address the SAME number of cells, or a
 * transpose cannot be total — a row with no column to become is a reference the
 * sheet is unable to write down.
 *
 * They did not. Rows went to 999 (`[0-9]{1,3}` in every reference pattern) and
 * columns stopped at ZZ (`[A-Za-z]{1,2}`, index 701), so `=SUM(B2:B999)` — the
 * whole-column sum an Excel user types without thinking, and one this engine
 * evaluates correctly — came back from Transpose as `=SUM(B2:ALK2)`, three
 * letters, which no pattern here matches. The formula silently evaluated to
 * nothing and the total column went BLANK. Exactly the failure transposeFormula
 * was written to prevent, arriving from the other side: it is not enough for the
 * reference to MOVE correctly, the destination has to be sayable.
 *
 * So columns read three letters, and are capped at the index a row can become.
 * Rows now read four digits, because the grid holds 4096 categories below its
 * header (row 4097) and `SUM(A1:A1000)` was no formula at all; both spaces are
 * therefore 0..4096 (three letters reach FNT and beyond), which makes the swap total: every
 * reference this parser accepts transposes to one it also accepts, and
 * transposing twice is the identity.
 */
const LAST_INDEX = 4096;
/**
 * One A1-style reference — two capture groups, shared by the evaluator's three
 * patterns and by `transposeFormula`, so the two cannot drift apart. That they
 * match the SAME set of references is what the totality above rests on.
 *
 * The trailing `(?![0-9])` makes it a whole token rather than a prefix of one.
 * `A1000` used to match its first four characters: the evaluator read "A100",
 * choked on the leftover "0" and answered null, while the transposer rewrote
 * that prefix and left the digit behind — so `=A1000` came back as `=CV10`, a
 * real cell holding a real number where there had been a blank. Wrong in the
 * worse direction than blank.
 *
 * An optional `$` before the letters and before the digits (`$B$2`, `B$2`, `$B2`) is
 * Excel's "absolute" marker. It changes nothing about WHICH cell is meant, only
 * how Excel moves the reference when it is copied, so the evaluator ignores it and
 * `transposeFormula` carries it along. The `$`s are not capture groups, so the
 * groups the evaluator reads stay the letters and the digits.
 */
const REF = "\\$?([A-Za-z]{1,3})\\$?([0-9]{1,4})(?![0-9])";
/** The patterns the evaluator reads a token with, built once: a sheet at the cap reads millions. */
const REF_AT = new RegExp(`^${REF}`);
const RANGE_AT = new RegExp(`^${REF}:${REF}`);
const ONE_REF_AT = new RegExp(`^${REF}\\s*(?=[,)])`);
/** A reference's cell, or null when it is outside the address space above. */
function refCell(letters: string, digits: string): { row: number; col: number } | null {
  const col = colIndex(letters);
  const row = Number(digits) - 1;
  return col > LAST_INDEX || row > LAST_INDEX ? null : { row, col };
}

/** `numericValue`'s one-reading shape: "12", "-3", "0.5", "-12.75". */
const PLAIN_DECIMAL = /^-?\d+(?:\.\d+)?$/;

/**
 * A cell's number, accepting the US thousands grouping Excel copies ("1,234")
 * and the dressing Excel puts around a number it DISPLAYS — see `readNumberText`.
 * A comma ANYWHERE ELSE is not a separator we can read: stripping every comma
 * turned a European "1.234,5" into 1.2345 (a silent 1000× error) and "1,5" into
 * 15. Refuse those instead — a visible gap beats a wrong number.
 */
function numericValue(text: string): number {
  if (text.length > MAX_DATA_CELL_CHARS) return NaN;
  // The commonest cell by far, and one with a single reading: ASCII digits, at most one leading minus, at
  // most one ". digits". Nothing below can read it any other way (no dressing, no group mark, no native
  // digit), and it cost ~3 us of regexes per cell: seconds for a sheet of a million.
  if (PLAIN_DECIMAL.test(text)) return Number(text);
  const d = readNumberText(text);
  // The trailing "%" is taken off HERE and not by the caller, so that a percent
  // sign inside accounting parentheses ("(20%)") and one beside a currency sign
  // ("$5%", which is no number) are judged by the same reader that judges the
  // rest of the dressing. Not `replace(/\s*%$/, "")`: that backtracks from every space of a
  // long run and took seconds on one cell of whitespace.
  return d ? d.sign * plainNumber(d.core) : plainNumber(text.endsWith("%") ? text.slice(0, -1).trimEnd() : text);
}

/**
 * Decimal syntax and nothing else: what the last resort below may hand to
 * `Number()`, which also takes radix literals ("0x1A" is 26, "0b101" is 5) and
 * reads an empty string as 0 (a cell holding only "%", once the percent is off).
 * "Genuinely not a number" stays a gap (see `DRESSED_NUMBER`).
 */
const DECIMAL = /^\s*[+-]?(\d+(?:\.\d*)?|\.\d+)(e[+-]?\d+)?\s*$/i;

/** The number in text that carries nothing but digits and separators. */
function plainNumber(text: string): number {
  if (US_GROUPED.test(text) || LAKH_GROUPED.test(text)) return Number(text.replace(/,/g, ""));
  return DECIMAL.test(text) ? Number(text) : NaN;
}

/**
 * "1,234" / "1,234.5" — the US thousands grouping Excel copies.
 *
 * The first group opens with a NON-ZERO digit, and so does `EU_GROUPED`'s: a
 * number never starts with a zero group, so "0,500" is not five hundred, it is the
 * decimal 0.5 a Dane's Excel prints at three decimals. It matched as a US group,
 * read as 500 by `plainNumber`, and counted as AMERICAN evidence in
 * `looksEuropean` — so the rest of a Danish block was refused its conversion too.
 */
const US_GROUPED = /^[+-]?[1-9]\d{0,2}(,\d{3})+(\.\d+)?$/;

/**
 * "12,34,567.89" / "1,00,000" — the Indian grouping en-IN and hi-IN print: ONE
 * group of three at the end, then groups of two. The comma is still a thousands
 * mark with a dot decimal, so it reads like `US_GROUPED` and is as unambiguous:
 * no other convention puts a two-digit group before a three-digit one, which is
 * also why a bare "12,34" (a decimal comma) never matches. It used to read as a
 * gap, with nothing said, on a sheet that is otherwise a plain Excel paste.
 *
 * The first group opens with a NON-ZERO digit, as `US_GROUPED`'s does and for the
 * same reason: en-IN never prints "0,12,345", so it is no number, and it matched
 * here, read as 12345 and counted as AMERICAN evidence in `looksEuropean`. It was
 * left alone when M2e fixed its two siblings, on the belief that no cell holds it;
 * a cell holds any text, and a Danish block with one such cell lost its conversion.
 */
const LAKH_GROUPED = /^[+-]?[1-9]\d?(,\d{2})+,\d{3}(\.\d+)?$/;

/**
 * "1.234" / "1.234.567,89" — dot groups, optionally with a comma decimal.
 *
 * A thousands group cannot START with a zero (see `US_GROUPED`), and the first one
 * is the group whose digits this pattern did not check: "0.500" matched, lost its
 * dot in `fromEuropeanNumber` and was stored as 500 — a silent 1000x error on a
 * dot decimal inside a block that was judged European for other cells' sake. It
 * matches nothing now, is returned as typed, and the sheet reads it as 0.5.
 */
const EU_GROUPED = /^[+-]?[1-9]\d{0,2}(\.\d{3})+(,\d+)?$/;

/** "987,5" — a plain comma decimal, no grouping. */
const EU_DECIMAL = /^[+-]?\d*,\d+$/;

/**
 * ONE CURRENCY SIGN, as Excel prints it: any Unicode currency symbol, or the
 * Nordic "kr" / "kr." that Danish, Swedish and Norwegian Excel put on a currency
 * format, or an ISO 4217 code in capitals ("DKK 1.234,50", "1,234 USD"), which is what an ERP
 * export prints. The ISO list is CLOSED (`currency-codes.ts`): a rule that reads any three
 * letters as a currency reads "ABC 5" as 5 and text as data, so "abc 5", "Total 5" and
 * "TOP 10" stay words and only a real code is a sign. (It was left out altogether until nit 12.)
 *
 * A SYMBOL MAY CARRY UP TO THREE LETTERS IN FRONT OF IT, which is how Excel
 * prints every dollar that is not THE dollar: "R$ 1.234,50" (pt-BR), "US$ 5",
 * "NZ$", "HK$", "C$". The sign is still one symbol and the letters only say whose;
 * it is the bare code with no symbol ("USD") that stays a word. This was a bare
 * `\p{Sc}`, so a pt-BR paste read its "R$" cells as gaps — and a gap casts no
 * vote in `looksEuropean`, which is what let the dot-grouped integers beside them
 * ("1.234") be read 1000x too small with no note, where "€ 1.234,50" beside the
 * same integers converted the whole block.
 */
// No `i` flag on these patterns: the ISO codes are capitals only, so the letters of "R$" and "kr" are spelled both ways here.
const CURRENCY = String.raw`(?:[a-zA-Z]{0,3}\p{Sc}|[kK][rR]\.?|${ISO_CURRENCY_PATTERN})`;
const CURRENCY_ALL = new RegExp(CURRENCY, "gu");
/** The minus signs a cell may open with: the true minus, the figure dash, the en dash, and the small and full-width hyphen-minus. */
const MINUS_SIGNS = String.raw`\u{2212}\u{2012}\u{2013}\u{fe63}\u{ff0d}`;
const LEADING_MINUS = new RegExp(`[${MINUS_SIGNS}-]`, "gu");
const LEADING_SIGN = new RegExp(`[${MINUS_SIGNS}+-]`, "gu");
/**
 * What a thousands group may be separated by: a plain, no-break, narrow no-break
 * (fr-FR) or thin space, or the APOSTROPHE de-CH, fr-CH and it-CH print
 * ("1'234.50", and U+2019 in "1’234"). Nothing else uses an apostrophe between
 * digits, so unlike a comma it names a thousands mark and nothing more; it read as
 * a gap, silently.
 */
const GROUP_GAP = String.raw`[ \u{a0}\u{202f}\u{2009}'\u{2019}]`;
const GROUP_GAP_ALL = new RegExp(GROUP_GAP, "gu");

/**
 * A NUMBER AS EXCEL DISPLAYS IT: the digits, and the dressing round them.
 *
 *     [ sign | ( ] [ currency ]  digits-and-separators  [ currency | % | ) ]
 *
 * Excel's text/plain clipboard carries the DISPLAYED text, and this file already
 * leaned on that for "35%" and "1,234" — then stopped. The standard finance
 * displays all came through as gaps, with nothing said: the accounting negative
 * `(20)`, a currency sign `$1,234` / `1.234,50 €` / `kr. 1.234`, the true minus
 * sign (U+2212) some locales print, and a space or no-break space as the
 * thousands group `1 234`. On a waterfall whose last column is an `e` total the missing
 * step simply left the running sum, so the total PRINTED WRONG (100 for 100 and
 * (20)), and a stacked chart's column total with it. None of these is ambiguous
 * the way a comma is — nobody writes `(20)` for anything but minus twenty.
 *
 * What it will NOT do is guess. A comma that is not a US group still reads as a
 * gap here (`plainNumber`), and the dressing must be coherent or the cell is not
 * a number: one sign, one currency, balanced parentheses, and never a parenthesis
 * AND a minus ("(-5)"), a percent AND a currency ("$5%"), or two currencies.
 * "Genuinely not a number" stays a gap, as before.
 *
 * A MINUS AFTER THE DIGITS is a negative, and is the one sign allowed there:
 * "45-", "1.234,50-". SAP and most ERP list exports write every negative that
 * way, as text, and nothing else puts a lone hyphen straight after a number — a
 * part number ("2024-05"), a range ("3-5") and a fraction ("1/2") all have more
 * digits behind the separator, so none of them matches. It is the same decision as
 * "(45)": unambiguous per cell, and it used to fall through to the DATE reader,
 * which took "45-" for 1 January 2045 and charted it as 27,394 (`rawCellValue`).
 * Only a minus ADJOINING the digits counts, so "45 -" stays a gap as before.
 *
 * NATIVE DIGITS are read as the digits they are (`latinNumerals`, every Unicode Nd
 * block): ar-EG and fa-IR Excel print "٢٥" and "٣٫٥", bn-BD "১২", mr-IN "१२", and
 * every pattern here is anchored on ASCII.
 *
 * `pre` and `post` are handed back VERBATIM so `fromEuropeanNumber` can rewrite
 * the digits inside them and put the cell's own dressing back — a share table
 * must still read as a share in the grid, and `(1.234,50)` must still be a
 * negative after it has become `(1234.50)`. That is also how the European vote
 * learned to see through percent signs (found 2026-09-28: every pattern is
 * anchored, so "12,5%" matched none of them and a share table's decimal comma was
 * never converted). The same shape as the CHAR(11)/CHAR(10) lesson: a rule
 * written for one spelling of a cell silently skips the others — and so this is
 * the one place a cell's dressing is understood, for the reader AND the vote.
 *
 * THE SPACED GROUP OPENS WITH A NON-ZERO DIGIT, like `US_GROUPED`'s (M2e). Its
 * head was `\d{1,3}`, so "0 500" read as the core "0500" and was charted as 500, and
 * "0 500,5" voted European and was rewritten to 0500.5. Nothing prints a number that
 * way — a group is never led by zero, and no reading makes "0 500" a decimal — so it
 * matches nothing here and stays a gap, which `rawCellValue` then refuses as it does
 * any other text. BACKLOG.md had called this sibling unreachable; a cell is free text.
 */
const DRESSED_NUMBER = new RegExp(
  String.raw`^([\s(+${MINUS_SIGNS}-]*(?:${CURRENCY}[\s(+${MINUS_SIGNS}-]*)?)` +
    String.raw`([1-9]\d{0,2}(?:${GROUP_GAP}\d{3})+(?:[.,]\d+)?|\d[\d.,]*|[.,]\d+)` +
    String.raw`([\u{2212}-]?[\s)%]*(?:${CURRENCY}[\s)%]*)?)$`,
  "u",
);

interface ReadNumber {
  /** -1 for a minus sign or an accounting parenthesis, else 1. */
  sign: 1 | -1;
  /** The digits and separators alone: unsigned, and with a space grouping closed up. */
  core: string;
  /** Whatever stood before and after the digits, as it was written. */
  pre: string;
  post: string;
}

/**
 * The code point of the "0" of every Unicode decimal-digit block (general category
 * Nd), ascending. Every Nd block is ten contiguous code points, so a digit's value
 * is its distance from the nearest zero at or below it. A literal, not a scan at
 * load; `test/datasheet-native-digits.test.ts` asserts it equals a scan of `\p{Nd}`
 * over the BMP and the SMP, so a Unicode upgrade cannot leave it stale.
 */
export const DECIMAL_DIGIT_ZEROS: readonly number[] = [
  0x30, 0x660, 0x6f0, 0x7c0, 0x966, 0x9e6, 0xa66, 0xae6, 0xb66, 0xbe6, 0xc66, 0xce6, 0xd66, 0xde6, 0xe50, 0xed0, 0xf20,
  0x1040, 0x1090, 0x17e0, 0x1810, 0x1946, 0x19d0, 0x1a80, 0x1a90, 0x1b50, 0x1bb0, 0x1c40, 0x1c50, 0xa620, 0xa8d0,
  0xa900, 0xa9d0, 0xa9f0, 0xaa50, 0xabf0, 0xff10, 0x104a0, 0x10d30, 0x10d40, 0x11066, 0x110f0, 0x11136, 0x111d0,
  0x112f0, 0x11450, 0x114d0, 0x11650, 0x116c0, 0x116d0, 0x116da, 0x11730, 0x118e0, 0x11950, 0x11bf0, 0x11c50, 0x11d50,
  0x11da0, 0x11de0, 0x11f50, 0x16130, 0x16a60, 0x16ac0, 0x16b50, 0x16d70, 0x1ccf0, 0x1d7ce, 0x1d7d8, 0x1d7e2, 0x1d7ec,
  0x1d7f6, 0x1e140, 0x1e2f0, 0x1e4f0, 0x1e5f1, 0x1e950, 0x1fbf0,
];

/** The value 0-9 of a decimal-digit code point (Nd), found from its block's zero. */
function digitValue(cp: number): number {
  let lo = 0;
  let hi = DECIMAL_DIGIT_ZEROS.length - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (DECIMAL_DIGIT_ZEROS[mid] <= cp) lo = mid;
    else hi = mid - 1;
  }
  return cp - DECIMAL_DIGIT_ZEROS[lo];
}

/**
 * Text with native digits and separators spelled the way every pattern in this
 * file expects: "٢٥" -> "25", "১,২৩৪.৫" -> "1,234.5", "٣٫٥" -> "3.5", "٢٥٪" -> "25%".
 *
 * Every Unicode decimal digit (`\p{Nd}`) is read as its value: ar-EG prints
 * U+0660-0669, fa-IR U+06F0-06F9, and bn-BD, mr-IN, ne-NP, my-MM and others their
 * own blocks, which `formatNumber` prints and the datasheet must read back. The
 * Arabic decimal (U+066B) and thousands (U+066C) marks and the percent sign
 * (U+066A) are the same kind of thing — a number in those digits with an ASCII "."
 * would not be one — and each names exactly one separator, so mapping them is not a
 * guess. The invisible direction marks (ALM, LRM, RLM) that RTL locales put round a
 * number are dropped: `trim` does not remove them, and they stood between the cell
 * and every pattern. Latin input passes through untouched.
 */
export function latinNumerals(text: string): string {
  return text
    .replace(/[\u{61c}\u{200e}\u{200f}]/gu, "")
    .replace(/\p{Nd}/gu, (d) => (d <= "9" ? d : String(digitValue(d.codePointAt(0) as number))))
    .replace(/\u{66b}/gu, ".")
    .replace(/\u{66c}/gu, ",")
    .replace(/\u{66a}/gu, "%");
}

function readNumberText(text: string): ReadNumber | null {
  // No number, date or percent is this long (`MAX_DATA_CELL_CHARS`): not walked, so one cell of 32,767 characters costs nothing.
  const raw = String(text ?? "").trim();
  if (raw.length > MAX_DATA_CELL_CHARS) return null;
  const m = DRESSED_NUMBER.exec(latinNumerals(raw).trim());
  if (!m) return null;
  const [, pre, spaced, post] = m;
  const count = (s: string, re: RegExp) => (s.match(re) ?? []).length;
  const trailing = count(post, /[-\u{2212}]/gu);
  const signs = count(pre, LEADING_SIGN) + trailing;
  const open = count(pre, /\(/g);
  const percents = count(post, /%/g);
  const currencies = count(pre + post, CURRENCY_ALL);
  if (signs > 1 || open > 1 || open !== count(post, /\)/g) || (open && signs)) return null;
  if (currencies > 1 || percents > 1 || (percents && currencies)) return null;
  const negative = open > 0 || count(pre, LEADING_MINUS) + trailing > 0;
  return { sign: negative ? -1 : 1, core: spaced.replace(GROUP_GAP_ALL, ""), pre, post };
}

/** The digits-and-separators of a cell for the European vote, or the cell itself when it is no number. */
const bareNumber = (cell: unknown): string => {
  const t = String(cell ?? "").trim();
  // A cell too long to be a number says nothing about how the numbers are written: no pattern is run on it.
  if (t.length > MAX_DATA_CELL_CHARS) return "";
  return readNumberText(t)?.core ?? t;
};

/**
 * The decimal mark a locale writes: "," for da-DK, de-DE and fr-FR, "." otherwise (and for a locale the runtime does not know).
 *
 * Through `localeTag`, the engine's own reading of the string, so the pane parses
 * numbers in the locale the chart PRINTS in. It asked Intl for `de_DE` as written,
 * which Intl refuses, so a config that spelled its locale the POSIX way had a chart
 * printing 1.234,5 beside boxes that read the typed "3.000" as three (a dot-mark
 * locale's decimal) and "1,500" as fifteen hundred, the reverse of what a German
 * reader means by either.
 */
export function decimalMark(locale: string): "." | "," {
  try {
    return new Intl.NumberFormat(localeTag(locale)).format(1.5).includes(",") ? "," : ".";
  } catch {
    // `RangeError` for a tag the runtime cannot parse: a config's locale is user JSON.
    return ".";
  }
}

/**
 * A locale whose grouping is NOT every three digits: the pattern of a number written in it, and its marks.
 * Null for one whose grouping is.
 *
 * en-IN and hi-IN write a lakh as 1,00,000: a group of three, then groups of two. The
 * three-digit rule below read that as no number at all, in the locale whose own
 * output it is. Read off the runtime's own formatting (the integer parts of a
 * sample), so no locale is hard-coded; only a "," or "." group mark is taken, the
 * two the rest of this reader understands.
 */
interface IrregularGrouping {
  pattern: RegExp;
  group: string;
  decimal: string;
}
const irregularGrouping = new Map<string, IrregularGrouping | null>();
function localeGrouping(locale: string): IrregularGrouping | null {
  if (irregularGrouping.has(locale)) return irregularGrouping.get(locale)!;
  let found: IrregularGrouping | null = null;
  try {
    const parts = new Intl.NumberFormat(localeTag(locale)).formatToParts(123456789.5);
    const sizes = parts.filter((p) => p.type === "integer").map((p) => p.value.length);
    const group = parts.find((p) => p.type === "group")?.value;
    const decimal = parts.find((p) => p.type === "decimal")?.value;
    const primary = sizes[sizes.length - 1];
    const secondary = sizes[sizes.length - 2];
    if (group && decimal && sizes.length > 2 && secondary !== primary && (group === "," || group === ".")) {
      const [g, d] = [`\\${group}`, `\\${decimal}`];
      const grouped = `[1-9]\\d{0,${secondary - 1}}(?:${g}\\d{${secondary}})*${g}\\d{${primary}}`;
      found = { pattern: new RegExp(`^${grouped}(?:${d}\\d+)?$`), group, decimal };
    }
  } catch {
    // an unparseable tag: the three-digit rule stands
  }
  irregularGrouping.set(locale, found);
  return found;
}

/**
 * A NUMBER TYPED INTO ONE OF THE PANE'S OWN BOXES — Axis scale, Axis break, a
 * Value line — read in the convention of the chart's locale.
 *
 * Those boxes read `Number(text)`, which is the machine spelling and nothing
 * else: "0,5" is NaN and the setting vanished with no word said, and "3.000" is 3
 * to a Dane who meant three thousand. The datasheet has a whole European-number
 * path for what is PASTED; a box has no block of cells to take evidence from, so
 * the evidence is the locale the chart is labelled in.
 *
 * Only the ONE shape that is ambiguous is left to the locale: a single mark
 * followed by exactly three digits, "1,500" / "3.000". Where the locale writes
 * that mark as its decimal it is a decimal (1.5, 3), and where it is the group
 * mark it is a group (1500, 3000). Every other spelling has one reading and gets
 * it in any locale — "0,5" and "1.25" are decimals, "1.234.567" and "1,234,567"
 * are groups, "1.234,5" and "1,234.5" put the decimal where the LAST mark is —
 * because nothing else can be meant by them. A leading zero ("0.500") cannot open
 * a thousands group, so it is a decimal where a decimal reading exists, and where
 * none does ("0.500.500", "0.500,5", "0 500") it is NaN, never a group: every one of
 * the group patterns below opens with a non-zero digit, as `US_GROUPED`'s does. Only
 * the single-mark case had the guard, so "0.500.500" was read as 500500 and "0 500"
 * as 500 in a box that told the person nothing. Anything that is none of these is
 * NaN, the same refusal `numericValue` gives a comma it cannot place.
 */
export function typedNumber(text: string, locale = "en-US"): number {
  const m = /^([+-]?)([\d.,' \u{a0}\u{202f}\u{2009}\u{2019}]+)(e[+-]?\d+)?$/iu.exec(
    latinNumerals(String(text ?? ""))
      .trim()
      .replace(/\u{2212}/gu, "-"),
  );
  if (!m || !/\d/.test(m[2])) return NaN;
  const [, sign, spaced, exponent = ""] = m;
  let body = spaced;
  // A space or apostrophe is a group mark and nothing else — but only between
  // digits in threes, or it is not a number.
  if (new RegExp(GROUP_GAP, "u").test(body)) {
    if (!new RegExp(String.raw`^[1-9]\d{0,2}(?:${GROUP_GAP}\d{3})+(?:[.,]\d+)?$`, "u").test(body)) return NaN;
    body = body.replace(GROUP_GAP_ALL, "");
  }
  const dots = body.split(".").length - 1;
  const commas = body.split(",").length - 1;
  let n: number;
  const own = localeGrouping(locale);
  if (own?.pattern.test(body)) {
    n = Number(body.split(own.group).join("").replace(own.decimal, "."));
  } else if (dots && commas) {
    const mark = body.lastIndexOf(".") > body.lastIndexOf(",") ? "." : ",";
    const group = mark === "." ? "," : ".";
    if (!new RegExp(`^[1-9]\\d{0,2}(?:\\${group}\\d{3})+\\${mark}\\d+$`).test(body)) return NaN;
    n = Number(body.split(group).join("").replace(mark, "."));
  } else if (!dots && !commas) {
    n = Number(body);
  } else {
    const mark = dots ? "." : ",";
    const parts = body.split(mark);
    const grouped =
      parts.length > 2 || (parts[1].length === 3 && /^[1-9]\d{0,2}$/.test(parts[0]) && mark !== decimalMark(locale));
    if (grouped) {
      if (!/^[1-9]\d{0,2}$/.test(parts[0]) || parts.slice(1).some((p) => !/^\d{3}$/.test(p))) return NaN;
      n = Number(parts.join(""));
    } else {
      // One mark, read as the decimal point. "5," / "5." is a number still being typed.
      if (!/^\d*$/.test(parts[0]) || !/^\d*$/.test(parts[1]) || (!parts[0] && !parts[1])) return NaN;
      n = Number(`${parts[0] || "0"}.${parts[1] || "0"}`);
    }
  }
  const value = exponent ? Number(`${n}${exponent}`) : n;
  return sign === "-" ? -value : value;
}

/** A number as a box in `locale` shows it, so `typedNumber` reads back what was written: 1.5 -> "1,5" in da-DK. */
export function spellNumber(n: number, locale = "en-US"): string {
  return decimalMark(locale) === "," ? String(n).replace(".", ",") : String(n);
}

/**
 * The entries of a "Value line" box. A semicolon always separates; a comma does
 * too, except where the locale writes its decimal with one — there "1,5" is ONE
 * value, and a comma only separates when it is followed by a space ("50, 100").
 */
export function splitValueList(text: string, locale = "en-US"): string[] {
  if (text.includes(";")) return text.split(";");
  return decimalMark(locale) === "," ? text.split(/,\s+/) : text.split(",");
}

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

/**
 * The parsed block cut to what fits from the cell it lands on, and whether anything was left out.
 *
 * Only what would EXTEND the sheet past what a chart holds is cut. A sheet may already be longer than
 * `MAX_SHEET_ROWS` (a transposed one has a row per category: 365 days is 366 rows), and a block that lands inside
 * what is there replaces cells and adds none, so it is never cut: the sheet's own size raises the limit.
 *
 * Then the CELL budget (`MAX_SHEET_CELLS`): the sheet the block would leave may not pass it. `budget` says that
 * was what cut it, for the note.
 */
function fitBlock(
  parsed: { grid: string[][]; cut: boolean },
  ri: number,
  ci: number,
  cells: string[][],
): { grid: string[][]; cut: boolean; budget: boolean } {
  const rows = Math.max(0, Math.max(MAX_SHEET_ROWS, cells.length) - ri);
  const cols = Math.max(0, Math.max(MAX_SHEET_COLS, lastColumnOf(cells) + 1) - ci);
  const capped = parsed.grid.slice(0, rows).map((r) => (r.length > cols ? r.slice(0, cols) : r));
  const grid = fitBlockToBudget(capped, ri, ci, cells);
  const shorter = (a: string[][], b: string[][]) => a.length < b.length || a.some((r, i) => r.length < b[i].length);
  const budget = shorter(grid, capped);
  return { grid, cut: parsed.cut || budget || shorter(capped, parsed.grid), budget };
}

/** "− Row" at `row`: false when the sheet is down to its minimum or `row` is the header. */
function removeRow(cells: string[][], row: number, onStructure: (change: SheetStructureChange) => void): boolean {
  if (cells.length <= 2 || row <= 0) return false;
  const at = Math.min(row, cells.length - 1);
  const si = isSeriesRow(cells, at) ? seriesIndexOfRow(cells, at) : null;
  cells.splice(at, 1);
  shiftFormulas(cells, { axis: "row", op: "remove", at });
  if (si != null) onStructure({ kind: "series-remove", index: si });
  return true;
}

/** − Column at `col`: false when there is nothing to remove (the header column, or the last category). */
function removeColumn(cells: string[][], col: number, onStructure: (change: SheetStructureChange) => void): boolean {
  if (cells[0].length <= 2 || col <= 0) return false;
  const at = Math.min(col, cells[0].length - 1);
  // A row whose only content was in this column is blank afterwards, and
  // a blank row is a stack separator: that series is gone, and the owner
  // has to hear it or the next series takes its colour and type.
  const was = seriesRows(cells);
  cells.forEach((r) => r.splice(at, 1));
  shiftFormulas(cells, { axis: "col", op: "remove", at });
  onStructure({ kind: "category-remove", index: at - 1 });
  reportRowFlips(was, cells, onStructure);
  return true;
}

/** ⇄ Transpose, saying BEFORE the swap what it replaces: the owner carries its per-series and per-category lists by these counts. */
function transposeAndReport(model: SheetModel, onStructure: (change: SheetStructureChange) => void): SheetModel {
  const was = { series: seriesNamesOf(model).length, categories: Math.max(0, model.cells[0].length - 1) };
  const next = transposeSheet(model);
  onStructure({ kind: "reset", ...was });
  return next;
}

/** The note for a transpose that would pass what a chart holds, or null when it fits. */
function transposeOverflow(cells: string[][]): [string, Record<string, number>] | null {
  const width = cells.reduce((w, r) => Math.max(w, r.length), 0);
  const series = Math.max(0, width - 1);
  const categories = Math.max(0, cells.length - 1);
  // The swap keeps the cell count, so it passes the budget only if the sheet already did; said anyway, as growNote does.
  if (series <= MAX_SERIES && categories <= MAX_CATEGORIES && cells.length * width <= cellBudget()) return null;
  return [
    "Transpose would make {series} series and {categories} categories; a chart holds at most {maxSeries} series and {maxCategories} categories. Nothing was changed.",
    { series, categories, maxSeries: MAX_SERIES, maxCategories: MAX_CATEGORIES },
  ];
}

/** The note for a block that was cut: an EN catalogue key and its parameters. */
function cutNote(grid: string[][]): [string, Record<string, number>] {
  return [
    "Pasted the first {rows} rows and {cols} columns; a chart holds at most {series} series and {categories} categories.",
    {
      rows: grid.length,
      cols: grid.reduce((w, r) => Math.max(w, r.length), 0),
      series: MAX_SERIES,
      categories: MAX_CATEGORIES,
    },
  ];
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
    if (delim === "," && whole.every((r) => readNumberText((r[0] ?? "").trim()) !== null || isOneValue(r[0] ?? "")))
      continue;
    if (delim === "," && grid.every((r) => r.slice(1).every((c) => c.startsWith(" ")))) continue;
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
function isPlainCell(text: string, grid: string[][]): boolean {
  return grid.length === 1 && grid[0].length === 1 && grid[0][0] === text.replace(/\r\n$|[\r\n]$/, "");
}

/**
 * IS THIS PASTE WRITTEN IN THE EUROPEAN CONVENTION — dot for thousands, comma
 * for the decimal?
 *
 * The comma half was already refused, deliberately, by `numericValue`: it reads
 * a US grouping and turns anything else with a comma into a visible gap, on the
 * stated rule that a gap beats a wrong number. The DOT half had no such care,
 * and there `Number()` is only too willing — so one paste out of a Danish Excel
 * came apart three different ways:
 *
 *     1.234   ->    1.234    a thousand two hundred, read as one and a bit
 *     2.500   ->    2.5      likewise
 *     987,5   ->    null     correctly refused
 *
 * Two cells silently wrong by a factor of a thousand, one visibly refused, on a
 * sheet whose only difference from a US one is the punctuation.
 *
 * PER CELL IT CANNOT BE DECIDED. "1.234" is a perfectly good en-US decimal and
 * always will be. Across a PASTE it usually can, because the evidence arrives in
 * the same clipboard block: a comma that is not a thousands group is a decimal
 * comma, and a decimal comma means the dots are groups.
 *
 * So this asks for evidence in BOTH directions and answers only when one side is
 * unopposed. A block carrying both — a mixed paste, or a category named "1,5" —
 * gets today's reading, which is the honest outcome when the sheet contradicts
 * itself.
 */
export function looksEuropean(cells: string[][]): boolean {
  let european = false;
  let american = false;
  for (const row of cells) {
    for (const cell of row) {
      // A cell's dressing (a percent sign, a currency sign, accounting
      // parentheses) is taken off before ANY of these are asked, because every
      // pattern here is anchored and a share table is the likeliest paste of
      // all. See `readNumberText`.
      const t = bareNumber(cell);
      if (!t) continue;
      if (EU_GROUPED.test(t) && t.includes(",")) european = true;
      else if (EU_DECIMAL.test(t) && !US_GROUPED.test(t)) european = true;
      // A US grouping (or its Indian cousin, "12,34,567.89" — a comma that is a
      // thousands mark all the same), or a dot decimal that CANNOT be a group
      // because it does not carry exactly three digits ("987.5", "1.2"). A bare
      // "1.234" is not evidence either way and is deliberately not counted. Nor is
      // "0.500": a leading zero means it is no group, but it is 0.5 in either
      // reading, and counting it as American would take the conversion away from
      // every European cell beside it.
      if (US_GROUPED.test(t) || LAKH_GROUPED.test(t)) american = true;
      else if (/^[+-]?\d+\.\d+$/.test(t) && !/^[+-]?\d{1,3}(\.\d{3})+$/.test(t)) american = true;
    }
  }
  return european && !american;
}

/**
 * One cell rewritten from the European convention into the one this sheet
 * stores — which is the plain machine form `Number()` reads.
 *
 * REWRITTEN AT PASTE TIME, INTO THE GRID, and that is the point rather than an
 * implementation detail. The alternative was to teach `numericValue` the
 * convention and convert on every read, which would make the same characters
 * mean different things depending on cells elsewhere, and would hide the
 * decision where nobody could see or correct it. Here the user watches 1.234
 * become 1234 in the cell, and if the guess is ever wrong the value is right
 * there to fix.
 *
 * Anything that is not a number in that convention — text, a date, a formula —
 * comes back untouched.
 */
export function fromEuropeanNumber(text: string): string {
  // The dressing is carried through rather than dropped: `rawCellValue` strips
  // it later, and a share table must still READ as a share in the grid (and
  // "(1.234,50)" as a negative). Without the split "12,5%" matched nothing and
  // came back unconverted, so the comma survived into a cell the rest of the
  // sheet reads as a number — and "1.234,50 €" did the same.
  const d = readNumberText(text);
  if (!d) return text;
  if (EU_GROUPED.test(d.core)) return d.pre + d.core.replace(/\./g, "").replace(",", ".") + d.post;
  if (EU_DECIMAL.test(d.core)) {
    // ",5" has no digit before the comma: it becomes 0.5, which every reader of this sheet takes the same way.
    const point = d.core.replace(",", ".");
    return d.pre + (point.startsWith(".") ? `0${point}` : point) + d.post;
  }
  return text;
}

/** What the pane says when a paste carries HTML with no table in it and no plain text. */
const NO_TABLE_NOTE =
  "Nothing was pasted — the clipboard holds no text and no table the sheet can read. Copy the cells again, or paste them as plain text.";

/**
 * The text of a paste: the clipboard's plain text, or when it has none and carries HTML, the text of that HTML's first table. `null`
 * when the paste is answered here: HTML with no table in it, which pastes nothing and says so (it was silently nothing).
 */
function pastedText(e: ClipboardEvent, onNote: (message: string) => void): string | null {
  const text = e.clipboardData?.getData("text/plain") ?? "";
  const html = text === "" ? (e.clipboardData?.getData("text/html") ?? "") : "";
  if (!html) return text;
  const fromTable = tableTextFromHtml(html);
  if (fromTable === null) {
    e.preventDefault();
    onNote(NO_TABLE_NOTE);
  }
  return fromTable;
}

/** What the pane says when it rewrites cells out of the European convention: after a paste, and after a typed cell. */
const EUROPEAN_NOTE_ONE =
  "Read as European numbers — 1.234 as 1234, 987,5 as 987.5. Rewrote 1 cell; edit it if it is wrong.";
const EUROPEAN_NOTE_MANY =
  "Read as European numbers — 1.234 as 1234, 987,5 as 987.5. Rewrote {n} cells; edit any that are wrong.";
/** The note for `n` rewritten cells, as the `[message, params]` an `onNote` takes. */
const europeanNote = (n: number): [string, { n: number }] => [
  pluralKey(n, EUROPEAN_NOTE_ONE, EUROPEAN_NOTE_MANY),
  { n },
];

/**
 * A DECIMAL COMMA TYPED INTO A CELL, read as the same text pasted as that one cell would be.
 *
 * "12,5" pasted became 12.5 with a note, and the same characters typed key by key became a gap: `numericValue` refuses a
 * comma it cannot place, which is right for an unknown cell and wrong for one that can only be a decimal comma. So a typed
 * data cell gets the paste's own question (`looksEuropean` of that one cell, which says yes to 12,5 / 0,75 / 1.234,5 and
 * no to 1,234 (a US grouping, today's reading), to "1.234" and to text) and the paste's own rewrite (`fromEuropeanNumber`).
 * Returns the rewritten text, or null when the cell is to be left as typed.
 *
 * THE SHEET READS IT AT EVERY KEY, THE BOX CHANGES WHEN THE CELL IS LEFT. Rewriting the box key by key would turn the
 * "1,2" on the way to "1,234" into 1.2 for good; the sheet's copy of the text is re-read from what is in the box each
 * time instead, so it ends as "1,234" there, and the box itself is rewritten (and the note said) only when the person
 * leaves the cell (`wireTypedDecimal`). A formula ("=SUM(1,5)", arguments told apart by commas) is never a number, and a label (row 0, column 0) is a
 * word whatever it looks like, as it is in a paste.
 */
export function typedDecimal(text: string, ri: number, ci: number): string | null {
  if (ri === 0 || ci === 0 || !text.includes(",") || text.trimStart().startsWith("=")) return null;
  if (!looksEuropean([[text]])) return null;
  const out = fromEuropeanNumber(text);
  return out === text ? null : out;
}

/** What the sheet keeps of a cell's typed text: its decimal-comma reading where there is one, else the text as it is. */
function keptText(text: string, ri: number, ci: number): string {
  return typedDecimal(text, ri, ci) ?? text;
}

/** Wire the leaving of a data cell to `typedDecimal`: the cell shows the number as read, and the pane says so. */
function wireTypedDecimal(
  input: HTMLInputElement,
  ri: number,
  ci: number,
  cells: () => string[][],
  changed: () => void,
  said: (message: string, params: { n: number }) => void,
): void {
  input.addEventListener("change", () => {
    const out = typedDecimal(readBreaks(input.value), ri, ci);
    if (out === null) return;
    cells()[ri][ci] = out;
    input.value = showBreaks(out);
    changed();
    said(...europeanNote(1));
  });
}

/**
 * The number a raw cell holds, and whether it got there as a calendar date.
 *
 * The single place a typed cell becomes a number. `parseRow` and `cellNumeric`
 * each carried their own version and they had drifted: only parseRow stripped a
 * trailing "%" (how Excel copies a share table, the canonical source for a 100%
 * chart) and only parseRow read a date, so "35%" was 35 to the chart and an
 * error to `=SUM` over it, and a Gantt duration `=B3-B2` over two ISO dates came
 * back blank.
 *
 * THE DATE READER IS ASKED ONLY ABOUT TEXT THAT CAN BE A DATE. It used to be the
 * catch-all for whatever the number reader refused, and `Date.parse` accepts
 * nearly anything made of digits and punctuation: "45-" came back as 1 January
 * 2045 and charted as 27,394 (a waterfall total off by 27,439), "1/2" as 2
 * January 2001, "1:100" as the year 100, "5 12" as 12 May — each one flipping the
 * whole ChartData into date mode. "Genuinely not a number stays a gap" held for
 * `numericValue` and stopped one layer up. Two doors are closed here:
 *
 *  - a cell the number reader recognised WITH its dressing ("1,5-", "(1,5)") is a
 *    number whose separator could not be placed, and is refused as one. A bare
 *    "15.01.2026" also matches the number pattern and is no such thing, so only
 *    DRESSED text is shut out; the undressed shapes are `mayBeDate`'s to judge.
 *  - digits-only text must be spelled like a date (`NUMERIC_DATE`).
 */
function rawCellValue(raw: string): { n: number; date: boolean } {
  if (raw.length > MAX_DATA_CELL_CHARS) return { n: NaN, date: false };
  const num = numericValue(raw);
  if (Number.isFinite(num)) return { n: num, date: false };
  const dressed = readNumberText(raw);
  if (dressed && (dressed.pre.trim() || dressed.post.trim())) return { n: NaN, date: false };
  const day = mayBeDate(raw) ? parseDateToken(raw) : null;
  return day != null ? { n: day, date: true } : { n: NaN, date: false };
}

/**
 * A date spelled in digits alone, with the separators `parseDateToken` reads: a
 * year in full first ("2026-01-15", "2026/01", "2026.01.15"), or three numbers
 * ("15.01.2026", "01/15/26", "1/1/2026"), or a month and a year in full
 * ("01/2026"), and optionally a time of day and a UTC offset after it. Anything
 * else made of digits and separators is a fraction, a ratio, a pair or a stray
 * sign — "1/2", "1:100", "5 12", "45-" — and is not a date however leniently
 * `Date.parse` reads it.
 */
const NUMERIC_DATE =
  /^(?:\d{4}[-/.]\d{1,2}(?:[-/.]\d{1,2})?|\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}|\d{1,2}[-/.]\d{4})(?: \d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?\s*(?:[+-]\d{2}:?\d{2})?)?$/;

/** Text with a letter in it names a month, a weekday or a zone and is judged by `parseDateToken`'s own word list. */
function mayBeDate(raw: string): boolean {
  const t = raw.trim();
  return /[a-z]/i.test(t) || NUMERIC_DATE.test(t);
}

/**
 * How many levels deep one evaluation may go: parentheses, unary minus, function
 * calls and the hop from a formula to the cell it names, all counted together.
 *
 * Excel itself stops a formula at 64 nested levels; this is eight times that,
 * because a chain of cells each naming the one before ("=B2+C2", a running total
 * across a year of daily categories) costs a level per cell and is ordinary. What
 * it is NOT is unbounded. The parser is recursive descent and every level is a
 * handful of stack frames, so 3,000 "(" — a string nobody types, and one a paste
 * can carry — threw "Maximum call stack size exceeded" out of `sheetToData`, and
 * from there out of `currentConfig`, `renderPreview` and every action that builds
 * the config: one cell took the pane's preview and Insert down until it was cleared.
 */
const MAX_NESTING = 500;

/** The levels one formula's text may open before each further one is charged to the pass: every ordinary formula is under it. */
const FREE_STEPS = 16;

/** The end of one operand, whitespace, the start of another: a formula with no operator between two tokens. */
const ADJACENT_OPERANDS = /[0-9A-Za-z_.$)%]\s+[0-9A-Za-z_.$(]/;

/** A run of signs or opening parentheses that cannot be parsed within `MAX_NESTING` levels. */
const TOO_DEEP_RUN = /[+-]{501,}|\({500,}/;

/** Thrown from deep inside the parser to unwind it, and caught at `evaluateFormula`'s door. */
class FormulaTooDeep extends Error {}

/**
 * The longest formula read, in characters. A cell past it reads as no value, the
 * way a formula that does not parse does. The formula's own length is the lever
 * for everything below: a 1.1 KB cell naming a large range a hundred times is
 * 1.6 million cell reads, and a thousand of them took 48 seconds, synchronously,
 * from a chart tag, a template, a JSON import or a link.
 */
const MAX_FORMULA_LENGTH = 1000;

/**
 * How much UNCACHED work one pass (one `formulaReader`, one `evaluateFormula`)
 * may do, in units: a plain cell evaluated for the first time is one (a formula
 * cell, which is also parsed, eight and more); walking a range's new cells is a
 * quarter of a unit per cell it covers (most are cache hits and a hit is cheap);
 * naming a range already walked is one unit, and folding it with a function it
 * has not been folded with is a thirty-second (an eighth when it is one of several arguments). Past the budget
 * every formula of the pass reads as no value.
 *
 * It used to charge a range by its size up front AND each non-blank cell again
 * inside `cellNumeric`, hits included, against 1,000,000. A sheet of shares
 * (`B2/SUM(B$2:B$301)` down 300 rows and across 10 series) spent it re-reading
 * one column, and 1,337 of its 3,000 formulas came back blank; two 900-row
 * running totals lost 387. Work that is memoised is not work, so it is not charged
 * like it, and the budget is sized so that a sheet at the engine's cap (4096
 * categories x 256 series) whose formulas are ordinary - totals, shares, running
 * totals - evaluates in full (`test/formula-read-budget.test.ts`). What it still
 * stops is the hostile sheet: every unit is a handful of microseconds of real
 * work at most, so a hostile pass is bounded to a few seconds (about twice what a
 * full sheet at the cap costs) whatever the formulas say; it was not bounded at
 * all while each deep cell's fallback walk was handed a fresh budget.
 */
const MAX_CELL_READS = 3_000_000;

/** A range covering at least this many cells is remembered by its bounds; smaller ones are cheaper to walk again. */
const RANGE_CACHE_MIN = 64;

/** Thrown when a pass has read `MAX_CELL_READS` cells. */
class FormulaOverBudget extends Error {}

/** What a pass has spent. One per `formulaReader` or `evaluateFormula` call. */
interface ReadBudget {
  reads: number;
}

/** A whole number with no separator, sign dressing or leading zero: `rawCellValue` reads it as itself. */
const PLAIN_INTEGER = /^(?:0|-?[1-9]\d{0,14})$/;

/** The index of the last column any row reaches, or -1 for an empty sheet. */
function lastColumnOf(cells: string[][]): number {
  let n = -1;
  for (const row of cells) if (row.length - 1 > n) n = row.length - 1;
  return n;
}

/** A walked range: the cells' values and, like a cell, how deep the walk of them could go. */
interface RangeEntry {
  values: (number | null)[];
  height: number;
  /** What SUM, AVG, MIN and MAX of the whole range came to, once asked: a share names the same total on every row. */
  folded?: Map<string, number>;
  /** The last row it reaches: a longer range down the same columns starts from it. */
  rEnd: number;
}

/**
 * What a pass remembers of the ranges it has walked.
 *
 * `exact` answers the same range again (a share's `SUM(B$2:B$301)`, named by
 * every row). `frontier` holds the longest range walked down each set of
 * columns, which a longer one extends instead of walking again: a running total
 * (`SUM(B$2:B2)`, `SUM(B$2:B3)`, ...) is then linear in its length and not
 * quadratic. `cells` bounds what `exact` may keep.
 */
interface RangeCache {
  exact: Map<string, RangeEntry>;
  frontier: Map<string, RangeEntry>;
  cells: number;
}

/** The most values `RangeCache.exact` keeps: a running total's every prefix is a different range. */
const RANGE_CACHE_CELLS = 4_000_000;

function newRangeCache(): RangeCache {
  return { exact: new Map(), frontier: new Map(), cells: 0 };
}

/** Charge `n` cell reads to the pass; unwinds it when the budget is gone. */
function charge(ctx: EvalContext, n: number): void {
  ctx.budget.reads += n;
  if (ctx.budget.reads > MAX_CELL_READS) throw new FormulaOverBudget();
}

/**
 * What parsing a top-level formula costs, in budget units: one per 32 characters, so a formula short
 * enough to be ordinary is free and the 3,000,000 units bound the text a pass parses. A formula that reads
 * no cell (`=+-+-...`, a run of commas, a run of junk) used to cost nothing here, however many were pasted.
 * A formula read as a CELL is charged in `cellNumeric`, with its read.
 */
function chargeParse(ctx: EvalContext, expr: string): void {
  charge(ctx, expr.length >> 5);
}

/** A cell's value, and what walking to it costs. */
interface MemoEntry {
  v: number;
  /**
   * At least as many levels as a walk from this cell could go below it, however
   * much of its graph that walk finds cached: every level its own walk reached,
   * and every cached cell it met charged at that cell's own height. An upper
   * bound, which is all `formulaReader` needs to know an answer is the one a
   * formula walked alone gives (see there).
   */
  height: number;
}

/**
 * Shared state for one formula evaluation pass: cycle guard, value cache, nesting
 * budget. One pass is one top-level formula; the cache may outlive it and serve
 * the formulas after it (`formulaReader`), the cycle guard and budget may not.
 */
interface EvalContext {
  visiting: Set<number>;
  memo: Map<number, MemoEntry>;
  /** The ranges this pass has walked, by their bounds: see `rangeValues`. */
  ranges: RangeCache;
  /** Levels in use right now — see `MAX_NESTING`. */
  depth: number;
  /** The deepest level this pass could reach, cached cells charged their height. */
  peak: number;
  /** The cell reads this pass may still make: see `MAX_CELL_READS`. */
  budget: ReadBudget;
  /** The last column any row of the sheet reaches, read once: a range clamps to it. */
  lastCol: number;
}

/** Numeric value of a cell, following "=" formulas with cycle protection. */
function cellNumeric(cells: string[][], row: number, col: number, ctx: EvalContext, met?: Set<number>): number {
  // A number, not a string: this is the innermost call of every formula and a
  // 4096 x 256 sheet makes a million of them. Rows and columns are both below 2^16.
  const key = row * 65536 + col;
  // Memoised: the cycle guard is added before a descent and removed after, so a
  // formula naming the same cell twice re-walked its whole subtree twice, and a
  // chain of such cells cost 2^depth evaluations — a ~25-row sheet froze the
  // pane for minutes, on the UI thread, on every debounced keystroke.
  //
  // EVERY ANSWER IS CACHED, A NaN INCLUDED. This used to cache finite values
  // alone, "because a NaN can come from a cycle, and a cycle's answer depends on
  // the path that reached it". Which cell REPORTS the cycle does depend on the
  // path; the value does not. A cell that reaches a cell still waiting above it
  // sits on a cycle with it, and NaN runs through every operator and function
  // here (`minOf` and `maxOf` carry it, SUM and AVG add it, `*` and `/` keep it),
  // so that cell is NaN however it is entered. What the finite-only rule threw
  // away was every NaN that is NOT a cycle's: a text cell ("TBD", "n/a") or an
  // error token ("#DIV/0!") is NaN on every path. A chain where each cell names
  // the one before TWICE ("=B2+B2*0.05") with such a cell at its root was
  // re-walked 2^depth times again — 7 seconds at 20 columns and doubling, on the
  // UI thread, on every keystroke, including the ones that typed the text into
  // the first cell — and so was a chain that ends in a cycle.
  //
  // A HIT COSTS NOTHING TO WALK BUT IS CHARGED ITS HEIGHT, so `peak` stays an
  // upper bound on how deep this formula would go walked alone: see
  // `formulaReader`, which is what the bound is for.
  //
  // ONCE PER FORMULA (`met`, the cells this formula's text has already named).
  // Walked alone, a cell named a second time in the same formula is a cache hit
  // there too, so it reaches no deeper. Charged again, `=B2+(B2*0.05)` added
  // two levels a hop where a walk alone adds one: past column 250 every balance
  // fell back to a fresh walk, and the row cost n^2 again.
  const hit = ctx.memo.get(key);
  if (hit !== undefined) {
    if (!met?.has(key)) {
      const reach = ctx.depth + hit.height;
      if (reach > ctx.peak) ctx.peak = reach;
      met?.add(key);
    }
    return hit.v;
  }
  if (ctx.visiting.has(key)) return NaN; // circular reference
  const raw = (cells[row]?.[col] ?? "").trim();
  // Only a cell that is actually evaluated is work: a memo hit above is not. A
  // formula is parsed as well as read, which costs several times a number.
  charge(ctx, raw.startsWith("=") ? 8 + (raw.length >> 5) : 1);
  let v: number;
  let height = 0;
  if (raw === "") {
    v = 0;
  } else if (raw.startsWith("=")) {
    const entry = ctx.depth;
    const outerPeak = ctx.peak;
    ctx.peak = entry;
    ctx.visiting.add(key);
    v = evaluateWith(cells, raw.slice(1), ctx) ?? NaN;
    ctx.visiting.delete(key);
    height = ctx.peak - entry;
    ctx.peak = Math.max(outerPeak, ctx.peak);
  } else {
    // A non-numeric NON-blank cell (text, an error token) is not a value — NaN
    // propagates as an error, the same stance parseRow takes when it returns
    // null for the same cell in place. (A BLANK cell stays 0 above, so SUM still
    // treats gaps as zero — Excel's convention.) The old silent 0 meant a stray
    // "n/a" in a referenced cell vanished into a computed total.
    // A plain whole number is the same in every locale: skip the reading of dressings.
    v = PLAIN_INTEGER.test(raw) ? Number(raw) : rawCellValue(raw).n;
  }
  ctx.memo.set(key, { v, height });
  met?.add(key);
  return v;
}

/**
 * Evaluate a spreadsheet formula against the datasheet: A1-style refs
 * (row 1 = the category header row), + - * / ( ), and SUM/AVG/MIN/MAX
 * over ranges like B2:E2. Returns null on parse errors, cycles, or a formula
 * nested deeper than `MAX_NESTING` — never throws on the shape of the text.
 */
export function evaluateFormula(cells: string[][], expr: string): number | null {
  return evaluateAlone(cells, expr, { reads: 0 });
}

/**
 * One formula walked alone (a fresh cache, so nothing another formula walked
 * shortens it) and charged to `budget`. `formulaReader` falls back to this for
 * a formula that goes deeper than `MAX_NESTING`, and passes ITS budget: with a
 * fresh one per fallback, three hundred deep cells each re-walked a heavy shared
 * subtree for free and took 36 seconds.
 */
function evaluateAlone(cells: string[][], expr: string, budget: ReadBudget): number | null {
  const ctx: EvalContext = {
    visiting: new Set(),
    memo: new Map(),
    ranges: newRangeCache(),
    depth: 0,
    peak: 0,
    budget,
    lastCol: lastColumnOf(cells),
  };
  try {
    chargeParse(ctx, expr);
    return evaluateWith(cells, expr, ctx);
  } catch (err) {
    if (err instanceof FormulaOverBudget) return null;
    // The whole evaluation is refused, not just the level that ran out: a cell
    // reached through a chain that is too deep would answer differently from a
    // shorter one, and unwinding at once also stops the re-walk that a partial
    // answer would invite. What it returns is what any formula it cannot read does.
    if (err instanceof FormulaTooDeep) return null;
    throw err;
  }
}

/**
 * `evaluateFormula` for many formulas over one unchanging sheet, answering
 * exactly what each answers alone, without walking again what an earlier one
 * walked. The reader must not outlive an edit to `cells`.
 *
 * ONE CACHE PER SHEET, because one per formula made a running total cost n^2:
 * every cell of a 365-day cumulative row re-walked the row before it, about
 * 200ms of every keystroke. What a shared cache cannot share is the REFUSAL: a
 * formula walked alone is refused once it goes `MAX_NESTING` levels deep, and
 * with the cell before it cached, the 600th cell of a 900-cell chain is two
 * levels deep. So each walk carries an upper bound on the depth it would reach
 * alone (`peak`, cached cells charged their `height`), and:
 *  - a finite answer whose bound is within the limit is the lone walk's answer:
 *    values do not depend on the path (see `cellNumeric`), and the lone walk
 *    cannot go deeper than the bound;
 *  - anything else, which is only ever a formula at or past the limit, is asked
 *    again the old way, alone.
 * The first version charged only cells another formula had cached, and took a
 * cell's height from a walk where its deep descendant was already a free hit:
 * hundreds of levels short, so it answered cells the lone walk refuses and
 * refused one it answers. fix-k4-pane-data-in.test.ts holds those sheets.
 */
export function formulaReader(cells: string[][]): (expr: string) => number | null {
  const memo = new Map<number, MemoEntry>();
  const ranges = newRangeCache();
  const budget: ReadBudget = { reads: 0 };
  const lastCol = lastColumnOf(cells);
  return (expr) => {
    // A spent budget answers nothing, however cheap the formula: see `MAX_CELL_READS`.
    if (budget.reads > MAX_CELL_READS) return null;
    const ctx: EvalContext = { visiting: new Set(), memo, ranges, depth: 0, peak: 0, budget, lastCol };
    let v: number | null;
    try {
      chargeParse(ctx, expr);
      v = evaluateWith(cells, expr, ctx);
    } catch (err) {
      if (err instanceof FormulaOverBudget) return null;
      if (!(err instanceof FormulaTooDeep)) throw err;
      // Not walked again alone: the lone walk goes through every level this one did (a cached cell only
      // shortens a walk), so it is refused at the same place. Walking it again was a second full parse.
      return null;
    }
    return v === null || ctx.peak <= MAX_NESTING ? v : evaluateAlone(cells, expr, budget);
  };
}

// A blank cell in a range is `null`, not 0: Excel's MIN/MAX/AVG ignore empty
// cells (only SUM treats them as 0, which it still does below). Distinguish a
// blank from a real 0 by looking at the raw cell before cellNumeric coerces it.
// Rows and columns the SHEET actually has. A reference past the end reads as
// blank whatever we do, so clamping to the grid changes no answer — it only
// stops the walk being as large as the reference someone typed. `=SUM(A1:ZZ999)`
// is 702 x 999 cells, and it did not merely take a while: it threw
// "Maximum call stack size exceeded" out of `sheetToData`, through
// `currentConfig`, and into the pane's live preview. One typed cell.
function rangeValues(cells: string[][], ctx: EvalContext, met: Set<number>, m: RegExpExecArray): RangeEntry {
  const lastRow = cells.length - 1;
  const lastCol = ctx.lastCol;
  const c1 = colIndex(m[1]);
  const r1 = Number(m[2]) - 1;
  const c2 = colIndex(m[3]);
  const r2 = Number(m[4]) - 1;
  const rStart = Math.max(0, Math.min(r1, r2));
  const cStart = Math.max(0, Math.min(c1, c2));
  const rEnd = Math.min(Math.max(r1, r2), lastRow);
  const cEnd = Math.min(Math.max(c1, c2), lastCol);
  const size = Math.max(0, rEnd - rStart + 1) * Math.max(0, cEnd - cStart + 1);
  // A range walked before is answered from what it held (its cells do not change
  // inside a pass) for a sixty-fourth of a unit a cell; the depth it reached
  // when it was walked is carried over, so the nesting bound stays an upper one.
  const key = size >= RANGE_CACHE_MIN ? `${rStart},${cStart},${rEnd},${cEnd}` : undefined;
  const seen = key === undefined ? undefined : ctx.ranges.exact.get(key);
  if (seen) {
    charge(ctx, 1);
    if (ctx.depth + seen.height > ctx.peak) ctx.peak = ctx.depth + seen.height;
    return seen;
  }
  // A longer range down the same columns as one walked before starts from it.
  const down = key === undefined ? undefined : `${rStart},${cStart},${cEnd}`;
  const prior = down === undefined ? undefined : ctx.ranges.frontier.get(down);
  const cols = Math.max(0, cEnd - cStart + 1);
  // Longer than this one: its first rows ARE this range (the values run row by row).
  const from = prior && prior.rEnd < rEnd ? prior : undefined;
  const out: (number | null)[] = from ? from.values.slice() : prior ? prior.values.slice(0, size) : [];
  const first = from ? from.rEnd + 1 : prior ? rEnd + 1 : rStart;
  // What is carried over is a sixty-fourth of a unit a cell; the walk of new
  // cells an eighth, blank ones included; every cell in it that is not yet
  // known is charged again, once, by `cellNumeric`.
  charge(ctx, Math.ceil(out.length / 64) + Math.ceil((Math.max(0, rEnd - first + 1) * cols) / 4));
  const entry = ctx.depth;
  const outerPeak = ctx.peak;
  ctx.peak = entry;
  for (let r = first; r <= rEnd; r++)
    for (let c = cStart; c <= cEnd; c++)
      out.push((cells[r]?.[c] ?? "").trim() === "" ? null : cellNumeric(cells, r, c, ctx, met));
  const height = Math.max(ctx.peak - entry, prior?.height ?? 0);
  ctx.peak = Math.max(outerPeak, ctx.peak, entry + height);
  if (key !== undefined && down !== undefined) {
    const made: RangeEntry = { values: out, height, rEnd };
    // Full: start again rather than stop remembering. What is asked for NOW is
    // what is likely to be asked again (a running total's old prefixes are not).
    if (ctx.ranges.cells + out.length > RANGE_CACHE_CELLS) {
      ctx.ranges.exact.clear();
      ctx.ranges.cells = 0;
    }
    ctx.ranges.exact.set(key, made);
    ctx.ranges.cells += out.length;
    if (!prior || prior.rEnd < rEnd) ctx.ranges.frontier.set(down, made);
    return made;
  }
  return { values: out, height, rEnd };
}

/**
 * SUM, AVG, MIN or MAX of the values a function's arguments came to.
 */
function fold(name: string, args: (number | null)[]): number {
  if (!args.length) return NaN;
  // SUM counts a blank range cell as 0 (Excel convention); MIN/MAX/AVG ignore
  // it — an all-negative range with a gap must not report a max of 0.
  if (name === "SUM") return args.reduce((a: number, b) => a + (b ?? 0), 0);
  const nums = args.filter((v): v is number => v != null);
  if (!nums.length) return NaN;
  if (name === "AVG") return nums.reduce((a, b) => a + b, 0) / nums.length;
  // Folded, not spread, for the same reason as the append above: a big
  // enough range makes `Math.min(...nums)` an argument list. Folded with the
  // two-argument `Math.min`/`Math.max` (`minOf`/`maxOf`) and not a hand-written
  // comparison, because only those carry a NaN through. `b < a ? b : a` is
  // false whenever either side is NaN, so a text cell ("n/a" is NaN to
  // `cellNumeric`) survived only as the FIRST argument and was dropped in any
  // other position — and a cycle, which also arrives as NaN, came back as the
  // other argument: `MIN(5,B2)` in B2 was 5 while `MIN(B2,5)` was a cycle.
  // SUM and AVG have always failed on the same cells.
  return name === "MIN" ? minOf(nums) : maxOf(nums);
}

/**
 * A function over what its arguments came to: the one range it names, folded
 * once and remembered (a share names the same total on every row), or the
 * arguments laid end to end.
 */
function foldParts(name: string, parts: (RangeEntry | number | null)[], ctx: EvalContext): number {
  const only = parts.length === 1 && typeof parts[0] === "object" && parts[0] !== null ? parts[0] : undefined;
  if (only) {
    const known = only.folded?.get(name);
    if (known !== undefined) {
      charge(ctx, 1);
      return known;
    }
    charge(ctx, Math.ceil(only.values.length / 32));
    const v = fold(name, only.values);
    (only.folded ??= new Map()).set(name, v);
    return v;
  }
  const args: (number | null)[] = [];
  for (const part of parts) {
    if (part !== null && typeof part === "object") {
      charge(ctx, Math.ceil(part.values.length / 8));
      for (const v of part.values) args.push(v);
    } else args.push(part);
  }
  return fold(name, args);
}

/** `evaluateFormula` on a context that a cell's own formula continues, so the nesting budget is shared. */
function evaluateWith(cells: string[][], expr: string, ctx: EvalContext): number | null {
  if (expr.length > MAX_FORMULA_LENGTH) return null;
  // Whitespace separates tokens: two operands with nothing but space between them (`1 2`, `B2 3`) are a
  // formula with a missing operator, not the one number or reference the space would otherwise glue together.
  if (ADJACENT_OPERANDS.test(expr)) return null;
  const s = expr.replace(/\s+/g, "");
  // A run of more signs or opening parentheses than the nesting cap is refused before it is parsed: each one
  // is a level (the first sign of a run may be a binary operator, and the operand after the run is one more).
  if (TOO_DEEP_RUN.test(s)) throw new FormulaTooDeep();
  let i = 0;
  /** The cells this formula has named so far: see `cellNumeric`. */
  const met = new Set<number>();
  /** The levels this formula's own text has opened: see `factor`. */
  let steps = 0;

  const ref = () => {
    const m = REF_AT.exec(s.slice(i));
    if (!m) return null;
    // Not advanced past a reference outside the address space: `factor` then
    // takes its unparseable-token branch, which is what such a token got when
    // the pattern was two letters wide and could not match it at all.
    const at = refCell(m[1], m[2]);
    if (!at) return null;
    i += m[0].length;
    return cellNumeric(cells, at.row, at.col, ctx, met);
  };
  function expr0(): number {
    let v = term();
    while (s[i] === "+" || s[i] === "-") {
      const op = s[i++];
      const r = term();
      v = op === "+" ? v + r : v - r;
    }
    return v;
  }
  function term(): number {
    let v = factor();
    while (s[i] === "*" || s[i] === "/") {
      const op = s[i++];
      const r = factor();
      v = op === "*" ? v * r : v / r;
    }
    return v;
  }
  // Every recursion in this parser — unary minus, a parenthesis, a function's
  // argument, the hop into another cell's formula — passes through `factor`, so
  // that is the one place the levels are counted.
  function factor(): number {
    if (++ctx.depth > MAX_NESTING) throw new FormulaTooDeep();
    // The parse work of a formula that reads nothing: a thousand characters of `(`, `1+`, `,` or `-(` is
    // hundreds of levels, each worth a microsecond or two (more the deeper it is) and each otherwise free.
    if (++steps > FREE_STEPS) charge(ctx, 1 + (ctx.depth >> 6));
    if (ctx.depth > ctx.peak) ctx.peak = ctx.depth;
    try {
      let v = factorAt();
      // A trailing percent sign is Excel's postfix operator: `10%` is 0.1, and so is
      // `(5+5)%` or `B2%`. It binds tighter than `*`, so `=B2*10%` is B2 times 0.1.
      while (s[i] === "%") {
        i++;
        v /= 100;
      }
      return v;
    } finally {
      ctx.depth--;
    }
  }
  function factorAt(): number {
    if (s[i] === "-") {
      i++;
      return -factor();
    }
    // Excel reads a unary plus (`=+B2`, `=B2*+C2`) as no sign at all.
    if (s[i] === "+") {
      i++;
      return factor();
    }
    if (s[i] === "(") {
      i++;
      const v = expr0();
      // An unclosed group is as unreadable as an unopened `)`: both leave the formula unbalanced.
      if (s[i] !== ")") return NaN;
      i++;
      return v;
    }
    const fn = /^(SUM|AVG|MIN|MAX)\(/i.exec(s.slice(i));
    if (fn) {
      i += fn[0].length;
      // What the arguments came to: a range's entry (not copied), or one value.
      const parts: (RangeEntry | number | null)[] = [];
      while (i < s.length && s[i] !== ")") {
        const range = RANGE_AT.exec(s.slice(i));
        if (range) {
          i += range[0].length;
          // Appended, never spread. `push(...values)` passes one argument per
          // value, so a range wider than the engine's argument limit overflows
          // the stack — the crash above arrived here, not in the walk.
          parts.push(rangeValues(cells, ctx, met, range));
        } else {
          // A BARE cell reference must contribute the cell's EMPTINESS, not
          // expr0()'s 0 — otherwise MIN/MAX/AVG over comma-separated args counted a
          // blank as a real 0 while the range form correctly ignores it, so
          // =MIN(B2,C2,D2) returned 0 where =MIN(B2:D2) returned 10.
          const one = ONE_REF_AT.exec(s.slice(i));
          const at = one && refCell(one[1], one[2]);
          if (one && at) {
            i += one[0].length;
            const { row: rr, col: cc } = at;
            parts.push((cells[rr]?.[cc] ?? "").trim() === "" ? null : cellNumeric(cells, rr, cc, ctx, met));
          } else {
            parts.push(expr0());
          }
        }
        if (s[i] === ",") i++;
      }
      if (s[i] !== ")") return NaN; // the argument list ran off the end: an unclosed call
      i++;
      const name = fn[1].toUpperCase();
      return foldParts(name, parts, ctx);
    }
    // An exponent (`1e1`, `1E-3`, `2.5e+2`) is part of the literal. The reference patterns already refuse an
    // `E5` that follows a digit, so `1E5` was never a cell; it was an unreadable token.
    const num = /^[0-9]*\.?[0-9]+(?:[eE][+-]?[0-9]+)?/.exec(s.slice(i));
    if (num) {
      i += num[0].length;
      return Number(num[0]);
    }
    const r = ref();
    if (r != null) return r;
    i++;
    return NaN;
  }

  const result = expr0();
  return i >= s.length && Number.isFinite(result) ? result : null;
}

/**
 * How the name cell of an unnamed series that has no values is written, and read
 * as no name. A fully blank row is the stack separator (typed by hand, documented
 * in the manual), so a series that is blank all the way across needs a mark to be
 * told from one; the empty-string literal of a CSV or a formula is the least
 * surprising one, and it is shown only on that row. A series literally named
 * `""` therefore reads back unnamed, which no one asked for.
 */
const EMPTY_NAME = `""`;
const seriesNameOfCell = (cell: string | undefined): string => {
  const name = (cell ?? "").trim();
  return name === EMPTY_NAME ? "" : name;
};

/** think-cell's special datasheet rows, matched by row name. */
// The "=" is REQUIRED, as "extent" is for XEXTENT_ROW below: a series called
// "100%" or "100 %" is a series (decided 2026-12-18). With it optional, a pane round
// trip took that series for the denominator row, dropped it and shifted every
// later colour. dataToSheet always writes "100%=".
const HUNDRED_ROW = /^100\s*%\s*=$/i;
// "extent" is REQUIRED: scatter/bubble use a series literally named "X"
// (layout/scatter.ts matches /^x$/i), and a lenient pattern here silently ate it
// into the Mekko-only xExtent field on every pane round-trip. dataToSheet only
// ever writes the full "X extent", so nothing legitimate depends on the short form.
const XEXTENT_ROW = /^x\s*extent$/i;

// Every Gantt row whose values are calendar positions — the same set layoutGantt
// feeds through its time scale (core/layout/gantt.ts). With only start/end/
// milestone here, re-opening your own calendar Gantt showed the raw epoch day
// ("20494") where you had typed "2026-02-10", so the row could only be edited in
// epoch days. "% complete" and "After" are NOT dates and stay out.
// Declared in `core/format.ts` beside `parseDateToken`, because the engine now
// needs the same answer: a config authored anywhere but this grid — the skill, a
// hand-written JSON, a POWERCHART_CONFIG tag — was losing its dates in silence.

/**
 * An epoch-day value as "YYYY-MM-DD", or null when it is not a calendar day.
 *
 * `new Date(v * 86400000).toISOString()` THROWS RangeError past the Date range,
 * and a Gantt row can hold anything a cell can: an epoch-second or -millisecond
 * timestamp pasted from an export, or a typo. The exception escaped through
 * applyConfig into the template/selection change listeners, so the chart never
 * loaded and nothing was reported. Values that survive Date but leave its
 * four-digit-year window ("20260105" → "+057440-04-…") are equally unusable, so
 * the check is on the rendered string, not on the number.
 */
function isoDay(v: number): string | null {
  if (!Number.isFinite(v) || Math.abs(v) > 1e8) return null;
  const d = new Date(v * 86400000);
  if (Number.isNaN(d.getTime())) return null;
  const s = d.toISOString().slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : null;
}

/**
 * Reorder series so every stack group is contiguous, keeping the chart the same.
 *
 * The grid can only say which series stack together by putting them NEXT TO each
 * other and separating groups with a blank row — so a group interrupted in the
 * series list, `stack: [0, 1, 0]`, cannot be written down at all. `dataToSheet`
 * emitted a separator whenever the stack changed from the previous series and
 * `sheetToData` then renumbered by separator count, so [0,1,0] came back as
 * [0,1,2]: two columns became three, and merely loading such a chart into the
 * pane restructured it on the next update.
 *
 * Grouping by first appearance draws the identical chart — within a group the
 * paint order is unchanged, and groups keep the column order they already had —
 * so this loses nothing except an ordering the sheet was never able to express.
 * `undefined` counts as group 0, which is what `sheetToData` assigns it anyway.
 *
 * Idempotent, and returns the SAME object when nothing needs moving, so a caller
 * can lean on identity.
 */
export function contiguousStacks(data: ChartData): ChartData {
  if (!data.series.some((s) => s.stack != null)) return data;
  const groups = new Map<number, ChartData["series"]>();
  for (const s of data.series) {
    const key = s.stack ?? 0;
    const bucket = groups.get(key);
    if (bucket) bucket.push(s);
    else groups.set(key, [s]);
  }
  const series = [...groups.values()].flat();
  return series.every((s, i) => s === data.series[i]) ? data : { ...data, series };
}

/**
 * A label cell, ALWAYS as a string — the same coercion `normalizeConfig` runs.
 *
 * `SheetModel.cells` is declared `string[][]` and every reader leans on it:
 * `sheetToData` calls `.trim()` on the name cell, `transposeSheet` calls
 * `.startsWith("=")`, and `mountDatasheet` writes the cell into an input's
 * `value`. `dataToSheet` is the only place a ChartData becomes a SheetModel and
 * it TRUSTED `Series.name: string` — which a config arriving as JSON is under no
 * obligation to honour.
 *
 * A series written as `{ "values": [1, 2, 3] }` is the case that matters, and it
 * is not exotic. `src/core/chart.ts` calls it "the obvious way to write a
 * single-series chart" and repairs it; `valueExtent` carries its own note about
 * the skill writing exactly that into a POWERCHART_CONFIG tag and was repaired
 * too. THE PANE WAS THE CALL SITE MISSED: `s.name` arrived as `undefined`, the
 * grid showed the literal word "undefined" under the series, and
 * `currentConfig()` then died on `undefined.trim()` inside `sheetToData` — so
 * the preview read "Could not render", and Insert, Update chart, Save template,
 * Copy link and JSON export every one failed, on a chart the engine, the SVG
 * preview and the skill's own .pptx all render correctly. Opening such a chart
 * from its shape tag ("Edit selected chart") is the primary way in.
 *
 * Categories are coerced for the same reason — `["2022"]` written as `[2022]` is
 * the other obvious thing an author does — so the SheetModel this returns really
 * does hold strings. A no-op on any label that already is one, so a well-formed
 * config produces a byte-identical grid.
 */
// A name or category is text. A hand-edited config can hold anything there, and String({}) is
// "[object Object]" in the grid, the swatch captions and the drawn axis; only text-like values are shown.
const cellText = (v: unknown): string =>
  typeof v === "string" ? v : typeof v === "number" || typeof v === "boolean" ? String(v) : "";

export function dataToSheet(input: ChartData): SheetModel {
  // Cut to what a chart holds (sheet-budget.ts), not to what the grid mounts: the grid shows a window of the sheet.
  const data = contiguousStacks(clipChartData(input));
  const cells: string[][] = [["", ...data.categories.map(cellText)]];
  const numRow = (name: string, values: (number | null)[]) => [
    name,
    ...data.categories.map((_, i) => (values[i] == null ? "" : String(values[i]))),
  ];
  if (data.hundredPercent) cells.push(numRow("100%=", data.hundredPercent));
  if (data.xExtent) cells.push(numRow("X extent", data.xExtent));
  let prevStack: number | undefined;
  for (const s of data.series) {
    // Blank separator row between stack groups (clustered-stacked round trip).
    //
    // Normalised with `?? 0`, which is what `contiguousStacks` above and
    // `sheetToData` below both do. Comparing the RAW values instead meant a
    // boundary next to a series with no `stack` was never written: a config of
    // `[{name:"Plan"}, {name:"Actual", stack:1}]` — the ordinary way to write a
    // two-group clustered-stacked chart, since the first group needs no marker
    // — came back out of the grid with both stacks gone, and drew ONE stacked
    // column where the author had two side by side.
    const stack = s.stack ?? 0;
    if (prevStack != null && stack !== prevStack) {
      cells.push(Array.from({ length: data.categories.length + 1 }, () => ""));
    }
    prevStack = stack;
    // Calendar Gantt round trip: show epoch-day values as ISO dates again.
    const name = cellText(s.name);
    const asDate = data.dates && GANTT_DATE_ROW.test(name.trim());
    const values = data.categories.map((_, i) => {
      const v = s.values[i];
      return v == null ? "" : ((asDate ? isoDay(v) : null) ?? String(v));
    });
    // An UNNAMED series with nothing in range would be a fully blank row, which
    // is the stack separator: it read back as a split between its neighbours
    // and the series was gone. Its name cell says so instead (EMPTY_NAME).
    const nameCell = name.trim() === "" && values.every((v) => v === "") ? EMPTY_NAME : name;
    cells.push([
      nameCell,
      // One cell per CATEGORY, as `numRow` above already does. Walking the
      // values instead produced a row shorter than the header whenever a series
      // carried fewer values than there are categories — and `mountDatasheet`
      // renders one input per cell, so those categories had no cell at all:
      // nothing to type in, and `handleNav`'s ArrowRight with nowhere to go.
      // The data a user could not reach was the data they most likely opened
      // the sheet to fill in.
      //
      // A date row cell that is not a representable day falls back to its raw
      // number, which round-trips as a number rather than taking the load down.
      ...values,
    ]);
  }
  return { cells };
}

/**
 * The fractional epoch days of a calendar Gantt, per series, for the pane to keep.
 *
 * The grid shows a Gantt date cell as its ISO day and `sheetToData` reads that
 * day back whole, so `19723.5` came out of a pane round trip as `19723`: opening
 * a chart and applying it moved every bar that did not start at midnight.
 *
 * THE FRACTION CANNOT STAY IN THE CELL. Written as the bare number it reads back
 * exactly, but a bare number is not a date to `sheetToData`, so a plan whose
 * dates are all fractional came back with `dates` unset and a calendar timeline
 * turned into a plain numeric one — one defect swapped for a worse. Written as a
 * date-time the cell would have to be read for its time of day, which
 * `parseDateToken` refuses on purpose (a cell names a whole day, the same on
 * every machine) and which cannot hold an arbitrary fraction exactly anyway. So
 * the cell keeps its ISO day, `dates` is still found the way it always was, and
 * the fraction waits in `seriesMeta[i].days`, indexed by category, beside the
 * other things the sheet cannot carry.
 *
 * `undefined` for a series with nothing to keep, so a whole-day Gantt allocates
 * nothing and its pane state is byte-identical to before.
 */
export function fractionalDays(data: ChartData): ((number | null)[] | undefined)[] {
  return data.series.map((s) => {
    if (!data.dates || !GANTT_DATE_ROW.test(cellText(s.name).trim())) return undefined;
    const days = data.categories.map((_, i) => {
      const v = s.values[i];
      return v != null && !Number.isInteger(v) && isoDay(v) != null ? v : null;
    });
    return days.some((d) => d != null) ? days : undefined;
  });
}

/**
 * Give back the fractions `fractionalDays` set aside, in place, to every cell that
 * still shows the day it was written as.
 *
 * Both halves are checked against the SHEET, not trusted: the value read must be
 * the kept day's floor, and the cell text must still be that day's ISO text. So a
 * cell the user retyped to another day is read as typed (the same day typed
 * again cannot be told from an untouched cell), a raw number typed over it is not mistaken
 * for it, and a kept fraction that has drifted out of step with its column can
 * only fail to apply — never apply to a cell that is not its own.
 */
export function restoreFractionalDays(
  data: ChartData,
  sheet: SheetModel,
  metas: ({ days?: (number | null)[] } | undefined)[],
): void {
  if (!metas.some((m) => m?.days)) return;
  const rows = sheet.cells.map((_, r) => r).filter((r) => isSeriesRow(sheet.cells, r));
  data.series.forEach((s, i) => {
    const days = metas[i]?.days;
    const row = sheet.cells[rows[i]];
    if (!days || !row || !GANTT_DATE_ROW.test(s.name.trim())) return;
    days.forEach((d, c) => {
      if (d != null && s.values[c] === Math.floor(d) && (row[c + 1] ?? "").trim() === isoDay(d)) s.values[c] = d;
    });
  });
}

/**
 * The category names `sheetToData` gives its chart, read from the header row alone. The colour pickers of a
 * violin or a box plot are one per category (4096 of them at the cap) and are brought level after every draw,
 * and they read the names through `sheetToData`, which parsed every cell of the sheet to hand back a header.
 */
export function categoriesOf(sheet: SheetModel): string[] {
  const head = sheet.cells[0] ?? [];
  // `""` is how a series with no name and no values keeps its row (see `EMPTY_NAME`), and
  // transposing carries that cell into the header row, where it would otherwise be a
  // category literally called two quote marks.
  return Array.from({ length: Math.max(0, head.length - 1) }, (_, i) => {
    const c = head[i + 1] ?? `Cat ${i + 1}`;
    return c.trim() === EMPTY_NAME ? "" : c;
  });
}

/**
 * `sheetToData`, and what it can say about the cells it read as gaps. `textCells` counts the DATA cells of the series rows that
 * hold text that is no number ("n/a", "tbd"): a gap in the chart, as documented, and the Excel page's note says how many. Not
 * counted: a blank cell, a label (row 1, column A), a formula (`=...`, its own answer), the words the data accepts (a waterfall's
 * "total", a percent, a date, a thousands-grouped number), or a cell past the length a data cell may have.
 */
export interface SheetReadReport {
  textCells: number;
}

export function sheetToData(sheet: SheetModel, waterfallTotals?: Set<number>, report?: SheetReadReport): ChartData {
  const [head = [], ...rows] = sheet.cells;
  const nCats = Math.max(0, head.length - 1);
  const categories = categoriesOf(sheet);
  let sawDate = false;
  const formula = formulaReader(sheet.cells);
  const parseRow = (r: string[], catIdxTotals?: Set<number>, tally?: SheetReadReport) =>
    Array.from({ length: nCats }, (_, i) => {
      const raw = (r[i + 1] ?? "").trim();
      if (raw === "") return null;
      // A data cell this long is no number, date or formula (formulas are read to `MAX_FORMULA_LENGTH`, below it): a gap.
      if (raw.length > MAX_DATA_CELL_CHARS) return null;
      if (catIdxTotals && isTotalToken(raw)) {
        catIdxTotals.add(i);
        return 0;
      }
      if (raw.startsWith("=") && raw.length > 1) {
        return formula(raw.slice(1));
      }
      // A trailing percent sign is stripped the same way the thousands separator
      // is: Excel copies a percent-formatted cell as its DISPLAYED text ("35%"),
      // so a pasted share table — the canonical source for a 100%/stacked chart
      // — arrives percent-suffixed. Calendar dates (Gantt timelines) become days
      // since the epoch. Both live in rawCellValue, which formulas read too.
      const { n, date } = rawCellValue(raw);
      if (!Number.isFinite(n)) {
        // A text cell of the sheet that starts with "=" reaches here with the apostrophe the Excel bridge puts in front of it (`cellText`):
        // the documented "text, not a formula" gap, which is not counted as a cell the user may not know about.
        if (tally && !raw.startsWith("'=")) tally.textCells++;
        return null;
      }
      if (date) sawDate = true;
      return n;
    });

  let hundredPercent: (number | null)[] | undefined;
  let xExtent: (number | null)[] | undefined;
  const series: ChartData["series"] = [];
  // Blank rows split stacks (think-cell's clustered-stacked convention).
  let stack = 0;
  let usedStacks = false;
  rows.forEach((r) => {
    // `?? ""`, matching every other cell read in this function (`r[0] ?? ""`,
    // `r[i + 1] ?? ""`, `head[i + 1] ?? …`). This one read raw and was the line
    // the non-string series name above died on; a SheetModel crosses a module
    // boundary, so the reader defends itself as its siblings already do.
    const blank = r.every((c) => (c ?? "").trim() === "");
    if (blank) {
      if (series.length) {
        stack++;
        usedStacks = true;
      }
      return;
    }
    const name = (r[0] ?? "").trim();
    if (HUNDRED_ROW.test(name)) {
      hundredPercent = parseRow(r);
    } else if (XEXTENT_ROW.test(name)) {
      xExtent = parseRow(r);
    } else {
      // AN EMPTY NAME CELL STAYS EMPTY, and this used to invent
      // `Series ${n}` here. That is the right answer for a LABEL and the wrong
      // one for DATA: this value is written back into the config, into the
      // POWERCHART_CONFIG shape tag and into a saved template.
      //
      // A series authored as `{ "values": [1, 2] }` has no name, the engine
      // normalises it to `""`, and `buildChart` draws no series label for it —
      // so a chart opened in the pane and re-inserted came back carrying
      // "Series 1" / "Series 2" printed beside the bars that had never had a
      // name. A round trip may not add ink.
      //
      // Both callers that wanted the placeholder keep it at their own door,
      // where it stays a display string: `seriesCaptions` (the colour
      // swatch captions) and `src/excel/excel.ts` (a spreadsheet range whose
      // column A is blank). The two grid buttons that add a row never relied on
      // it — "+ Row" and the paste-grown row both SEED the name cell, for the
      // separate reason that a fully blank row is the stack separator.
      series.push({ name: seriesNameOfCell(name), values: parseRow(r, waterfallTotals, report), stack });
    }
  });
  if (!usedStacks) for (const s of series) delete s.stack;
  return { categories, series, hundredPercent, xExtent, dates: sawDate || undefined };
}

/**
 * The names `sheetToData` gives its series, read without a single value. The
 * colour swatch captions want only these, synchronously on every keystroke, and
 * reading them through `sheetToData` parsed every cell to do it: 19ms a keystroke
 * on a 20-series sheet of 1000 categories, before the debounced render parses it
 * all again. The rows are skipped exactly as `sheetToData` skips them, which
 * fix-p3-datasheet.test.ts checks against it.
 */
export function seriesNamesOf(sheet: SheetModel): string[] {
  const [, ...rows] = sheet.cells;
  const names: string[] = [];
  rows.forEach((r) => {
    if (r.every((c) => (c ?? "").trim() === "")) return;
    const name = (r[0] ?? "").trim();
    if (HUNDRED_ROW.test(name) || XEXTENT_ROW.test(name)) return;
    names.push(seriesNameOfCell(name));
  });
  return names;
}

/**
 * Swap the row and column of every A1 reference in a formula. A cell at (r,c)
 * lands at (c,r) after a transpose, so each of its references has to make the
 * same move — carrying "=SUM(B2:B3)" over verbatim left it summing a different
 * set of cells, silently changing the very numbers the transpose preserves.
 */
function transposeFormula(text: string): string {
  // The `$` markers belong to the ROW or COLUMN they were written on, and those swap,
  // so `$B2` (column fixed) becomes `2$B`'s transposed twin, `B$2`: the marker that
  // stood in front of the letters now stands in front of the digits, and back.
  // "Not after a letter, digit or $" is the first group, kept in the answer; a lookbehind is not parsed by Safari 16.3 and older.
  const absolute = new RegExp(`(^|[^A-Za-z0-9$])(\\$?)([A-Za-z]{1,3})(\\$?)([0-9]{1,4})(?![0-9])`, "g");
  return text.replace(
    absolute,
    (m, before: string, colAbs: string, letters: string, rowAbs: string, digits: string) => {
      // Left verbatim when the reference is outside the shared address space (see
      // LAST_INDEX): the parser does not accept it either, so moving it would turn
      // one unreadable reference into a different unreadable reference. Inside the
      // space the swap is total — a transposed reference always parses, and
      // transposing twice gives the text back.
      const at = refCell(letters, digits);
      return at ? `${before}${rowAbs}${colLetters(at.row)}${colAbs}${at.col + 1}` : m;
    },
  );
}

/**
 * What a reference reads as once the row or column it named was removed. The evaluator
 * does not know the token, so a formula holding it evaluates to nothing: a visible gap
 * rather than a number from some other cell.
 */
const REF_ERROR = "#REF!";

/** One row or column edit as the formulas see it: `at` is the 0-based row or column that moved. */
interface ShiftEdit {
  axis: "row" | "col";
  op: "insert" | "remove";
  at: number;
}

/** `n` after the edit, or null when the edit removed it. A range end keeps `lo`/`hi` (see shiftRange). */
function shiftIndex(n: number, edit: ShiftEdit): number | null {
  if (edit.op === "insert") return n >= edit.at ? n + 1 : n;
  if (n === edit.at) return null;
  return n > edit.at ? n - 1 : n;
}

/** One reference as text, rebuilt with the `$` markers it was written with. */
function refText(colAbs: string, col: number, rowAbs: string, row: number): string {
  return `${colAbs}${colLetters(col)}${rowAbs}${row + 1}`;
}

/**
 * The reference(s) at one match of `A1` or `A1:B2`, moved the way a spreadsheet moves them. A cell
 * named by a removed row or column becomes `#REF!`; a range loses only the part that was
 * removed and becomes `#REF!` when nothing of it is left. An insert inside a range widens it.
 * `$` anchors do NOT stop the move: they only govern copying, and this is not a copy.
 */
function shiftRange(m: RegExpExecArray, edit: ShiftEdit): string {
  const [, c1a0, l1, r1a0, d1, c2a0, l2, r2a0, d2] = m;
  let [c1a, r1a, c2a, r2a] = [c1a0, r1a0, c2a0, r2a0];
  let one = refCell(l1, d1);
  let two = l2 === undefined ? one : refCell(l2, d2);
  if (!one || !two) return m[0]; // outside the address space: left as the parser leaves it
  const along = edit.axis;
  // A range written end-first (`D2:B2`, `B4:B2`) means the same cells as `B2:D2`. The shift below reads the
  // first end as the start, so a reversed range lost its whole extent and became #REF!: its ends are put in
  // order first, and it is written back in that order.
  if (l2 !== undefined && one[along] > two[along]) {
    [c1a, r1a, c2a, r2a] = [c2a, r2a, c1a, r1a];
    [one, two] = [two, one];
  }
  const lo = shiftIndex(one[along], edit);
  let hi = shiftIndex(two[along], edit);
  let from = lo;
  if (edit.op === "remove") {
    // The ends of a range that is only PARTLY removed slide inwards: the start stays where the
    // next cell slid into it, the end steps back onto the last cell that is left.
    from = one[along] === edit.at ? edit.at : lo;
    if (two[along] === edit.at) hi = edit.at - 1;
    if (from === null || hi === null || hi < from) return REF_ERROR;
  }
  if (from === null || hi === null) return REF_ERROR;
  const a = edit.axis === "row" ? { row: from, col: one.col } : { row: one.row, col: from };
  const b = edit.axis === "row" ? { row: hi, col: two.col } : { row: two.row, col: hi };
  const first = refText(c1a, a.col, r1a, a.row);
  return l2 === undefined ? first : `${first}:${refText(c2a, b.col, r2a, b.row)}`;
}

/** A formula with every reference moved for one row or column edit (see `shiftRange`). */
function shiftFormula(text: string, edit: ShiftEdit): string {
  const ref = "(\\$?)([A-Za-z]{1,3})(\\$?)([0-9]{1,4})(?![0-9])";
  // `(?!\()` keeps a function name that ends in digits from being read as a cell.
  // The character before the reference (none at the start) is the first group and goes back as it was: a lookbehind is not
  // parsed by Safari 16.3 and older, and "not after a letter, digit or $" is the same test.
  const re = new RegExp(`(^|[^A-Za-z0-9$])${ref}(?:\\:${ref})?(?!\\()`, "g");
  return text.replace(
    re,
    (whole: string, before: string, ...rest: unknown[]) =>
      before + shiftRange([whole.slice(before.length), ...rest] as unknown as RegExpExecArray, edit),
  );
}

/**
 * Move every reference in every formula of the grid for a row or column the grid just
 * inserted (`at` is where the new one stands) or removed (`at` is where it stood). Without
 * it the cells moved and their formulas did not: `=B2+C2` kept its text while B2 and C2
 * went elsewhere, and removing an unrelated column turned `=D2*2` into a self-reference.
 */
function shiftFormulas(cells: string[][], edit: ShiftEdit): void {
  for (const row of cells) {
    for (let c = 0; c < row.length; c++) {
      if (row[c].startsWith("=")) row[c] = shiftFormula(row[c], edit);
    }
  }
}

/** Swap rows and columns (think-cell's Transpose): series become categories. */
export function transposeSheet(sheet: SheetModel): SheetModel {
  const rows = sheet.cells.length;
  const cols = Math.max(0, maxOf(sheet.cells.map((r) => r.length)));
  const cells = Array.from({ length: cols }, (_, c) =>
    Array.from({ length: rows }, (_, r) => {
      const v = sheet.cells[r][c] ?? "";
      return v.startsWith("=") ? transposeFormula(v) : v;
    }),
  );
  return { cells };
}

/**
 * A row/column edit that MOVES data, reported so the caller can carry its own
 * per-series and per-category state along.
 *
 * `state.seriesColors` / `state.seriesMeta` in the pane are positional, and the
 * grid buttons spliced rows in and out without telling anyone: every series
 * below the edit picked up its neighbour's colour and combo type, so a routine
 * datasheet edit silently changed what the chart drew. "reset" is a transpose,
 * after which no positional mapping survives.
 */
export type SheetStructureChange =
  | { kind: "series-insert" | "series-remove" | "category-insert" | "category-remove"; index: number }
  | { kind: "reset"; series?: number; categories?: number };

/**
 * How many SERIES rows precede sheet row `row` — i.e. the series index a row
 * edit at that row lands on. Blank separator rows and the "100%=" / "X extent"
 * rows are not series, so a raw row number is not a series number.
 */
export function seriesIndexOfRow(cells: string[][], row: number): number {
  let n = 0;
  for (let r = 1; r < Math.min(row, cells.length); r++) {
    const cs = cells[r] ?? [];
    if (cs.every((c) => (c ?? "").trim() === "")) continue;
    const name = (cs[0] ?? "").trim();
    if (HUNDRED_ROW.test(name) || XEXTENT_ROW.test(name)) continue;
    n++;
  }
  return n;
}

/** Whether sheet row `row` is itself a series row (see seriesIndexOfRow). */
function isSeriesRow(cells: string[][], row: number): boolean {
  const cs = cells[row];
  if (!cs || row < 1) return false;
  if (cs.every((c) => (c ?? "").trim() === "")) return false;
  const name = (cs[0] ?? "").trim();
  return !HUNDRED_ROW.test(name) && !XEXTENT_ROW.test(name);
}

/** Which sheet rows are series rows right now, by sheet row. */
const seriesRows = (cells: string[][]): boolean[] => cells.map((_, r) => isSeriesRow(cells, r));

/**
 * TELL THE OWNER ABOUT EVERY ROW AN EDIT TURNED INTO A SERIES, OR OUT OF ONE.
 *
 * `onStructure` was fired by the +/- Row, +/- Column and Transpose buttons and by
 * nothing else — but a plain keystroke and a paste can change how many series the
 * sheet has just as well. A fully blank row is `sheetToData`'s stack separator,
 * so typing one character into the separator `dataToSheet` writes between two
 * stacks makes it a series, and clearing a series row's last cell makes it a
 * separator. The pane's `seriesColors` / `seriesMeta` are indexed by SERIES, and
 * nobody had told them: every series below the edit took its neighbour's colour,
 * combo type, pattern and scenario (a line overlay drew as a column). Pasting a
 * block whose blank row lands on a series row did the same.
 *
 * The same event the buttons raise, for the same reason — and raised in sheet
 * order, because each splice shifts the series index of every row below it. The
 * `index` is therefore counted in the sheet AS IT NOW STANDS above the row, which
 * is where the owner's arrays are by the time it applies this one.
 *
 * A row the edit appended is a row that "was" not a series. Rows never go away
 * under an edit (only the row buttons delete them, and they report for
 * themselves). "− Column" deletes none but can blank one, so it asks here too.
 */
function reportRowFlips(was: boolean[], cells: string[][], onStructure: (change: SheetStructureChange) => void): void {
  let index = 0;
  for (let r = 1; r < cells.length; r++) {
    const is = isSeriesRow(cells, r);
    if (was[r] && !is) onStructure({ kind: "series-remove", index });
    else if (!was[r] && is) onStructure({ kind: "series-insert", index });
    if (is) index++;
  }
}

/**
 * Splice a new, empty series row into the grid at `at`; returns the series index it lands on.
 *
 * Seeds the name cell: a FULLY blank row is sheetToData's stack separator, so "+ Row" used to
 * split a stacked chart into two stacks before the user had typed anything. A placeholder name
 * (unique, so it cannot collide with an existing series) reads as a new empty series instead.
 */
function insertSeriesRow(cells: string[][], at: number): number {
  const used = new Set(cells.map((r) => (r[0] ?? "").trim()));
  let n = at;
  while (used.has(`Series ${n}`)) n++;
  const si = seriesIndexOfRow(cells, at);
  cells.splice(
    at,
    0,
    cells[0].map((_, i) => (i === 0 ? `Series ${n}` : "")),
  );
  return si;
}

/** One cell edited by hand, reporting any row it turned into (or out of) a series. */
function editCell(
  cells: string[][],
  ri: number,
  ci: number,
  text: string,
  onStructure: (change: SheetStructureChange) => void,
): void {
  const was = seriesRows(cells);
  cells[ri][ci] = text;
  reportRowFlips(was, cells, onStructure);
}

/**
 * The pasted block with the cells that land on a LABEL blanked: row 0 is the
 * category names and column 0 the series names, and a name is text. "0,5" as a bin
 * label, "1.000" as a series called that, are words, and rewriting them into
 * "0.5" / "1000" changed what the axis said; they are also not evidence about how
 * the numbers beside them are written, so they are left out of that vote too.
 */
function dataCells(grid: string[][], ri: number, ci: number): string[][] {
  return grid.map((row, dr) => row.map((v, dc) => (ri + dr === 0 || ci + dc === 0 ? "" : v)));
}

/**
 * Write a pasted block into the sheet at (`ri`, `ci`), growing it to fit, and
 * return how many cells were rewritten out of the European convention.
 */
function pasteGrid(cells: string[][], grid: string[][], ri: number, ci: number): number {
  /**
   * DECIDED ONCE, FOR THE WHOLE BLOCK, because that is the only place the
   * evidence exists. A single cell cannot say whether "1.234" is a thousand
   * or a fraction; a paste that also carries "987,5" can. See `looksEuropean`.
   */
  const european = looksEuropean(dataCells(grid, ri, ci));
  let converted = 0;
  const grewFrom = cells.length;
  // THE SHEET GROWS ONCE, before anything is written: every row padded to the
  // widest column the block writes, then the rows it runs past the end
  // appended as wide as the header row. This padded every row of the sheet for
  // every pasted CELL, so a block cost pasted cells times rows: 83ms for a
  // 2000x20 block and 129ms for a 10,000-value column, against 1ms now. The end state is the one the
  // per-cell loop reached, which fix-p3-datasheet.test.ts keeps as the
  // definition and checks against.
  let lastRow = -1;
  let width = 0;
  grid.forEach((row, dr) =>
    row.forEach((_, dc) => {
      lastRow = Math.max(lastRow, ri + dr);
      width = Math.max(width, ci + dc + 1);
    }),
  );
  if (lastRow >= 0) {
    for (const mr of cells) while (mr.length < width) mr.push("");
    while (cells.length <= lastRow) cells.push(cells[0].map(() => ""));
  }
  grid.forEach((row, dr) => {
    row.forEach((val, dc) => {
      const r = ri + dr;
      const c = ci + dc;
      // Rewritten into the GRID, so the reading is visible and correctable —
      // see `fromEuropeanNumber`. A cell that is not a European number in the
      // first place comes back identical, so `converted` counts only what
      // actually moved.
      const stored = european && r > 0 && c > 0 ? fromEuropeanNumber(val) : val;
      if (stored !== val) converted++;
      cells[r][c] = stored;
    });
  });
  // A row this paste APPENDED and left FULLY blank is `sheetToData`'s stack
  // separator, so pasting a column that runs past the end of the sheet with a
  // gap in it — an ordinary Excel spacer row — split one stacked column into
  // two side-by-side sub-stacks. No error, no cue. "+ Row" is guarded against
  // creating exactly this row and says so in its own comment; paste grows
  // rows too and never was.
  //
  // Seeded rather than dropped: the blank row is what keeps every later value
  // on the category it was pasted against, which is a separate bug this file
  // already fixed once. A row with a name and no numbers is an empty series,
  // which is what the user pasted.
  const used = new Set(cells.map((r) => (r[0] ?? "").trim()));
  for (let r = grewFrom; r < cells.length; r++) {
    if (cells[r].some((v) => v.trim() !== "")) continue;
    let n = r;
    while (used.has(`Series ${n}`)) n++;
    used.add(`Series ${n}`);
    cells[r][0] = `Series ${n}`;
  }
  return converted;
}

/**
 * EVERY CELL SAYS WHERE IT IS, because a screen reader has nothing else to go
 * on. These are bare `<input>`s in bare `<td>`s — no label, no `<th>`, no
 * caption — so the pane's primary data-entry surface announced "edit, blank"
 * twenty times over, and a keyboard user had no way to tell the 2023 column from
 * the 2024 one.
 *
 * Named from the sheet's OWN headers, which is what a sighted user reads off the
 * first row and column: "Enterprise, 2024". The header cells name themselves by
 * axis instead — their own text is already the label, and repeating it would
 * announce "2024, 2024".
 *
 * Asked again on every render AND on every keystroke in a header cell
 * (`relabelUnder`): renaming a series has to rename the cells under it, and typing
 * the name is the ordinary way to rename one — which never rebuilds the grid, so
 * a name set only at render time went on announcing "Enterprise, 2022" under a
 * row the person had just retitled "Sales" until a button rebuilt the grid.
 */
function cellName(cells: string[][], ri: number, ci: number): string {
  const rowName = cells[ri]?.[0]?.trim();
  const colName = cells[0]?.[ci]?.trim();
  return ri === 0 && ci === 0
    ? "Corner cell, not editable"
    : ri === 0
      ? `Column ${ci} heading`
      : ci === 0
        ? `Row ${ri} heading`
        : `${rowName || `Row ${ri}`}, ${colName || `column ${ci}`}`;
}

/** A header cell was typed in: the data cells in its row (or column) are named from it. */
function relabelUnder(host: HTMLElement, cells: string[][], ri: number, ci: number): void {
  const under = ci === 0 ? `input[data-row="${ri}"]` : `input[data-col="${ci}"]`;
  host.querySelectorAll<HTMLInputElement>(under).forEach((el) => {
    el.setAttribute("aria-label", cellName(cells, Number(el.dataset.row), Number(el.dataset.col)));
  });
}

/**
 * The part of `cells` the grid mounts, and its extent. Whatever handed the grid a sheet, it MOUNTS at most
 * MAX_SHEET_CELLS of it (a window from the top-left cell) and holds all of it: an edit lands on the same cell of
 * the whole sheet, and nothing is cut from the data.
 */
function mountedPart(cells: string[][]): { rows: string[][]; shown: { rows: number; cols: number } } {
  const win = sheetWindow(cells);
  if (!win) return { rows: cells, shown: { rows: cells.length, cols: cells[0]?.length ?? 0 } };
  const rows = cells.slice(0, win.rows).map((r) => r.slice(0, win.cols));
  return { rows, shown: { rows: win.rows, cols: win.cols } };
}

/** Said whenever a sheet that is only shown in part is put in (a chart opened, an undo, a template). */
function sayWindow(cells: string[][], onNote: (message: string, params?: Record<string, number>) => void): void {
  const win = sheetWindow(cells);
  if (win) onNote(...windowNote(win));
}

/**
 * Where focus is inside the grid, as something that survives the grid being
 * rebuilt: the cell it is on, or which of the buttons under the table it is.
 */
function focusPlace(host: HTMLElement): { cell: [number, number] } | { button: number } | null {
  const el = document.activeElement;
  if (!(el instanceof HTMLElement) || !host.contains(el)) return null;
  if (el instanceof HTMLInputElement && el.dataset.row !== undefined)
    return { cell: [Number(el.dataset.row), Number(el.dataset.col)] };
  const at = Array.from(host.querySelectorAll(".sheet-controls button")).indexOf(el);
  return at >= 0 ? { button: at } : null;
}

/** Put focus back where `focusPlace` found it — the nearest cell that is still there. */
function restoreFocus(host: HTMLElement, cells: string[][], place: NonNullable<ReturnType<typeof focusPlace>>): void {
  if ("button" in place) {
    host.querySelectorAll<HTMLButtonElement>(".sheet-controls button")[place.button]?.focus();
    return;
  }
  const row = Math.min(place.cell[0], cells.length - 1);
  const col = Math.min(place.cell[1], (cells[row]?.length ?? 1) - 1);
  host.querySelector<HTMLInputElement>(`input[data-row="${row}"][data-col="${col}"]`)?.focus();
}

/** A blank column at `at`: the cells, the formulas that point past it, and the owner's per-category lists. */
function insertColumn(cells: string[][], at: number, onStructure: (change: SheetStructureChange) => void): void {
  cells.forEach((r) => r.splice(at, 0, ""));
  shiftFormulas(cells, { axis: "col", op: "insert", at });
  onStructure({ kind: "category-insert", index: at - 1 });
}

/**
 * Put focus on the header of column `col` and bring it into view. A column added to a wide sheet is added at the cursor, which
 * may be anywhere in a grid that scrolls in a box of its own: it used to appear past the edge of that box and nothing said so.
 * The header is where the person names it, so that is where focus goes.
 */
function focusColumnHeader(host: HTMLElement, col: number): void {
  const header = host.querySelector<HTMLInputElement>(`input[data-row="0"][data-col="${col}"]`);
  header?.focus();
  header?.scrollIntoView?.({ block: "nearest", inline: "nearest" });
}

/** From this many columns (the label column counted) a grid gets readable minimum widths and scrolls in its own box. */
const WIDE_FROM = 6;

/** Where the grid's own scroll box is scrolled to, so a rebuilt grid can be put back there. */
function scrollOf(host: HTMLElement): { left: number; top: number } | null {
  const box = host.querySelector<HTMLElement>(".sheet-scroll");
  return box && { left: box.scrollLeft, top: box.scrollTop };
}

/**
 * The grid, in a box of its own, in the host.
 *
 * A sheet of eight or more columns used to be squeezed into the pane's width, so a cell of 24 columns was 0 px wide
 * and nothing in it could be read. From `WIDE_FROM` columns each has a readable minimum width (`--sheet-col`, and the
 * row-label column `--sheet-first`; both in taskpane.css) and the grid scrolls sideways INSIDE this box, never the pane. The
 * label column and the header row are `position: sticky` in it. The table says how many columns it has
 * (`--cols`), because a fixed-layout table takes its minimum width from the CSS and not from its cells. The scroll
 * the last grid had is put back (`at`), and the caller then focuses a cell, which scrolls it into view.
 */
function placeGrid(host: HTMLElement, table: HTMLTableElement, cols: number, at: { left: number; top: number } | null) {
  table.style.setProperty("--cols", String(cols));
  const box = document.createElement("div");
  box.className = cols >= WIDE_FROM ? "sheet-scroll wide" : "sheet-scroll";
  box.appendChild(table);
  host.appendChild(box);
  if (at) {
    box.scrollLeft = at.left;
    box.scrollTop = at.top;
  }
}

/**
 * Editable datasheet grid: an HTML table of inputs with Excel-style TSV paste.
 * Calls onChange with the raw sheet on every edit.
 */
export function mountDatasheet(
  host: HTMLElement,
  sheet: SheetModel,
  /** `typed` is the cell a keystroke landed in, so the owner can fold a run of typing into one undo step. */
  onChange: (sheet: SheetModel, typed?: { row: number; col: number }) => void,
  onStructure: (change: SheetStructureChange) => void = () => {},
  /**
   * Something the sheet needs to SAY, not just do.
   *
   * Added for the European paste: rewriting "1.234" to "1234" in the user's grid
   * is a judgement about their data, and a judgement made in silence is the
   * thing this fix exists to stop. Optional so no existing caller changes, and
   * the pane passes its own `note`.
   *
   * `message` is an EN catalogue KEY carrying {placeholders}, filled from
   * `params` after translation — the same shape every other pane note uses. The
   * count must not be interpolated here: baking it in would make "2 cells" and
   * "3 cells" two different keys, and neither would ever be translated.
   */
  onNote: (message: string, params?: Record<string, string | number>) => void = () => {},
): { setSheet(next: SheetModel): void } {
  let model = sheet;
  /**
   * Last focused cell, so row/column operations act at the cursor. NULL when no mounted cell holds it: a new chart
   * was opened in a window, or the grid was rebuilt smaller than the cell the cursor was on. "− Row" / "− Column"
   * then do nothing rather than delete a row or column the grid never showed.
   */
  let cursor: { row: number; col: number } | null = { row: 1, col: 1 };
  /** The rows and columns of `model` the grid mounts: all of them unless the sheet is past the cell budget (a window). */
  let shown = { rows: 0, cols: 0 };

  function focusCell(row: number, col: number) {
    const el = host.querySelector<HTMLInputElement>(`input[data-row="${row}"][data-col="${col}"]`);
    if (el) {
      el.focus();
      el.select();
    }
  }

  /** Excel-style navigation: Enter ↓, arrows move at the text boundaries. */
  function handleNav(e: KeyboardEvent, ri: number, ci: number, input: HTMLInputElement) {
    // A KEY THAT BELONGS TO AN IME is not navigation. During a composition (Japanese,
    // Chinese, Korean) Enter commits the text and the arrows pick a candidate; the
    // browser reports that as `isComposing`, or as keyCode 229 where composition has
    // already ended by the time keydown fires. Moving the cell here took the person out
    // of the box mid-word and left the candidate window open over the wrong cell.
    if (isImeKey(e)) return;
    const atStart = input.selectionStart === 0 && input.selectionEnd === 0;
    const atEnd = input.selectionStart === input.value.length && input.selectionEnd === input.value.length;
    const move = (r: number, c: number) => {
      e.preventDefault();
      focusCell(r, c);
    };
    if (e.key === "Enter" || e.key === "ArrowDown") {
      if (ri < shown.rows - 1) move(ri + 1, ci);
    } else if (e.key === "ArrowUp") {
      if (ri > 0) move(ri - 1, ci);
    } else if (e.key === "ArrowRight" && atEnd) {
      if (ci < shown.cols - 1) move(ri, ci + 1);
    } else if (e.key === "ArrowLeft" && atStart) {
      if (ci > 0) move(ri, ci - 1);
    }
  }

  function render() {
    // THE GRID IS REBUILT FROM SCRATCH, AND THE ELEMENT THE PERSON WAS ON GOES WITH
    // IT. After a paste, "+ Row" or "- Row", "+/- Column", Transpose, Ctrl+Z and
    // Ctrl+Y keyboard focus fell to the page: the next arrow key or character
    // went nowhere until a cell was clicked, and a keyboard user who had pressed a
    // button lost their place in the pane. Measured: `activeElement` was BODY after
    // each of them. The way out is back to the same cell or button.
    const place = focusPlace(host);
    const kept = scrollOf(host);
    const mounted = mountedPart(model.cells);
    shown = mounted.shown;
    if (cursor && (cursor.row >= shown.rows || cursor.col >= shown.cols)) cursor = null;
    host.innerHTML = "";
    const table = document.createElement("table");
    table.className = "datasheet";
    mounted.rows.forEach((row, ri) => {
      const tr = document.createElement("tr");
      row.forEach((cell, ci) => {
        const td = document.createElement("td");
        const input = document.createElement("input");
        input.value = showBreaks(cell);
        wireBreakCopy(input, true);
        input.dataset.row = String(ri);
        input.dataset.col = String(ci);
        if (ri === 0 || ci === 0) input.classList.add("header");
        if (ri === 0 && ci === 0) input.disabled = true;
        input.setAttribute("aria-label", cellName(model.cells, ri, ci));
        input.addEventListener("input", () => {
          editCell(model.cells, ri, ci, keptText(readBreaks(input.value), ri, ci), onStructure);
          if (ri === 0 || ci === 0) relabelUnder(host, model.cells, ri, ci);
          onChange(model, { row: ri, col: ci });
        });
        wireTypedDecimal(
          input,
          ri,
          ci,
          () => model.cells,
          () => onChange(model, { row: ri, col: ci }),
          onNote,
        );
        input.addEventListener("focus", () => {
          cursor = { row: ri, col: ci };
        });
        input.addEventListener("keydown", (e) => handleNav(e, ri, ci, input));
        input.addEventListener("paste", (e) => handlePaste(e, ri, ci));
        td.appendChild(input);
        tr.appendChild(td);
      });
      table.appendChild(tr);
    });
    placeGrid(host, table, shown.cols, kept);

    const controls = document.createElement("div");
    controls.className = "sheet-controls";
    // Row/column operations act at the cursor (insert after / delete at).
    controls.append(
      button("+ Row", () => {
        const full = growNote(model.cells, "row");
        if (full) return onNote(...full);
        const at = Math.min((cursor?.row ?? model.cells.length - 1) + 1, model.cells.length);
        const si = insertSeriesRow(model.cells, at);
        shiftFormulas(model.cells, { axis: "row", op: "insert", at });
        onStructure({ kind: "series-insert", index: si });
        render();
        onChange(model);
      }),
      button("+ Column", () => {
        const full = growNote(model.cells, "col");
        if (full) return onNote(...full);
        const at = Math.min((cursor?.col ?? model.cells[0].length - 1) + 1, model.cells[0].length);
        insertColumn(model.cells, at, onStructure);
        render();
        onChange(model);
        focusColumnHeader(host, at);
      }),
      button("− Row", () => {
        if (cursor && removeRow(model.cells, cursor.row, onStructure)) {
          render();
          onChange(model);
        }
      }),
      button("− Column", () => {
        if (cursor && removeColumn(model.cells, cursor.col, onStructure)) {
          render();
          onChange(model);
        }
      }),
      button("⇄ Transpose", () => {
        // A transpose past what a chart holds would drop series without a word: refuse it. So is one of a sheet
        // that is only shown in part.
        const over = windowRefusal(model.cells) ?? transposeOverflow(model.cells);
        if (over) return onNote(...over);
        model = transposeAndReport(model, onStructure);
        render();
        onChange(model);
      }),
    );
    host.appendChild(controls);
    if (place) restoreFocus(host, model.cells, place);
  }

  function handlePaste(e: ClipboardEvent, ri: number, ci: number) {
    const text = pastedText(e, onNote);
    if (text === null) return;
    // Quoted TSV, and exactly one trailing terminator — see `parseClipboardGrid`.
    // Interior blanks are kept, because in a single-column copy a blank cell IS
    // an empty line and dropping it pulls every later value onto the wrong
    // category. (A multi-column blank row arrives as "\t\t", which is why that
    // only ever bit single-column pastes.)
    const { grid, cut, budget } = fitBlock(parseClipboardBlock(text), ri, ci, model.cells);
    // Single cell — default behavior, unless it is a number the pane has to
    // rewrite out of the European convention. A Danish Excel's "1.234,5" copied
    // as one cell was taken over (it carries a terminator) and converted, and
    // the browser's default would leave it as a gap; `looksEuropean` is as sure
    // of one cell as of a column when the cell is "987,5".
    if (!cut && isPlainCell(text, grid) && !looksEuropean(dataCells(grid, ri, ci))) return;
    e.preventDefault();
    // A block can blank a series row, fill a separator or append rows, and the
    // owner's per-series colours and types follow the series BY POSITION — so the
    // rows that changed hands are reported, exactly as the buttons report theirs.
    const was = seriesRows(model.cells);
    const converted = pasteGrid(model.cells, grid, ri, ci);
    reportRowFlips(was, model.cells, onStructure);
    render();
    onChange(model);
    if (cut) onNote(...(budget ? blockNote(grid, !!sheetWindow(model.cells)) : cutNote(grid)));
    // SAID, not just done. The pane read the user's numbers in a convention it
    // inferred, and rewrote their cells to match — that is a judgement about
    // their data and it has to be visible. The count is what makes it checkable:
    // it names how many cells moved, and they are all on screen.
    if (converted) onNote(...europeanNote(converted));
  }

  function button(label: string, onClick: () => void): HTMLButtonElement {
    const b = document.createElement("button");
    b.type = "button";
    b.textContent = label;
    b.addEventListener("click", onClick);
    return b;
  }

  render();
  return {
    setSheet(next: SheetModel) {
      model = next;
      // A new chart: the old cell means nothing in it. A windowed one has no cursor until a cell is clicked.
      cursor = sheetWindow(model.cells) ? null : { row: 1, col: 1 };
      render();
      sayWindow(model.cells, onNote);
    },
  };
}
