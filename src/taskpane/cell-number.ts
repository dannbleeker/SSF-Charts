/**
 * Reading and spelling a number: what a typed or pasted cell holds, in whatever dress it arrives.
 *
 * Plain and grouped numbers (US, lakh, European), currency, minus and percent dressing, native digits, the locale's
 * decimal mark, the decimal-comma reading of a paste or a typed cell, and the one place a raw cell becomes a number
 * or a calendar day (`rawCellValue`). Pure text in, number out: no DOM, no sheet, no formulas.
 *
 * Moved out of datasheet.ts unchanged; the grid, the formula reader and the clipboard parser all import it from here.
 */

import { MAX_DATA_CELL_CHARS } from "../core/chart";
import { localeTag, parseDateToken } from "../core/format";
import { CURRENCY_ABBREVIATION_PATTERN, ISO_CURRENCY_PATTERN } from "./currency-codes";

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

/**
 * "1.234.567" — TWO or more dot groups and no decimal. Nothing but a grouped number is spelled so, which a single group ("1.234",
 * a US decimal too) is not, so it counts as European evidence. Not a dotted quad: "192.168.100.200" has four parts, each 255 or less.
 */
const EU_MANY_GROUPS = /^[+-]?[1-9]\d{0,2}(\.\d{3}){2,}$/;
const dottedQuad = (t: string): boolean => {
  const parts = t.replace(/^[+-]/, "").split(".");
  return parts.length === 4 && parts.every((p) => Number(p) <= 255);
};

/** "987,5" — a plain comma decimal, no grouping. */
const EU_DECIMAL = /^[+-]?\d*,\d+$/;

/**
 * ONE CURRENCY SIGN, as Excel prints it: any Unicode currency symbol, or the
 * Nordic "kr" / "kr." that Danish, Swedish and Norwegian Excel put on a currency
 * format, or an ISO 4217 code in capitals ("DKK 1.234,50", "1,234 USD"), which is what an ERP
 * export prints. The ISO list is CLOSED (`currency-codes.ts`): a rule that reads any three
 * letters as a currency reads "ABC 5" as 5 and text as data, so "abc 5", "Total 5" and
 * "Top 10" stay words and only a real code, in capitals, is a sign. The codes that are also words ("TOP", "ALL", "TRY")
 * are in the list (see `currency-codes.ts`), so "TOP 10" reads as 10, as "TRY 12,50" does. (It was left out altogether until nit 12.)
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
// No `i` flag on these patterns: the ISO codes are capitals only, so the letters of "R$" and of the words that are nothing else ("kr", "zł") are spelled both ways here;
// the short ones that are also a unit or a code ("Ft", "RM") are spelled as listed only (`currency-codes.ts`).
const CURRENCY = String.raw`(?:[a-zA-Z]{0,3}\p{Sc}|${CURRENCY_ABBREVIATION_PATTERN}|${ISO_CURRENCY_PATTERN})`;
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
  String.raw`^([\s(+${MINUS_SIGNS}-]*(?:%[\s(+${MINUS_SIGNS}-]*)?(?:${CURRENCY}[\s(+${MINUS_SIGNS}-]*)?)` +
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

export function readNumberText(text: string): ReadNumber | null {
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
  // A percent sign ahead of the digits is Turkish ("%50", "-%0,2"): read where a trailing one is, and not both.
  const percents = count(pre + post, /%/g);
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
      else if (EU_MANY_GROUPS.test(t) && !dottedQuad(t)) european = true;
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
  if (ri === 0 || ci === 0 || !/[,.]/.test(text) || text.trimStart().startsWith("=")) return null;
  if (!looksEuropean([[text]])) return null;
  const out = fromEuropeanNumber(text);
  return out === text ? null : out;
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
export function rawCellValue(raw: string): { n: number; date: boolean } {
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
 * year in full first ("2026-01-15", "2026/01", "2026.01.15", "2026. 01. 15."), or three numbers
 * ("15.01.2026", "01/15/26", "1/1/2026", "15 01 2026", "15. 1. 2026": the same separator twice, a space allowed after a dot; the last part is 2 or 4 digits, and exactly 4 when the separator is a space, so "10 20 30" is no date), or a month and a year in full
 * ("01/2026"), and optionally a time of day and a UTC offset after it. Anything
 * else made of digits and separators is a fraction, a ratio, a pair or a stray
 * sign — "1/2", "1:100", "5 12", "45-" — and is not a date however leniently
 * `Date.parse` reads it.
 */
const NUMERIC_DATE =
  /^(?:\d{4}[-/.]\d{1,2}(?:[-/.]\d{1,2})?|\d{4}\. ?\d{1,2}\. ?\d{1,2}\.?|\d{4} \d{1,2} \d{1,2}|\d{1,2}(?:([-/.]) ?\d{1,2}\1 ?\d{2,4}|\s\d{1,2}\s\d{4})|\d{1,2}[-/.]\d{4})(?: \d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?\s*(?:[+-]\d{2}:?\d{2})?)?$/;

/** Text with a letter in it names a month, a weekday or a zone and is judged by `parseDateToken`'s own word list. */
function mayBeDate(raw: string): boolean {
  const t = raw.trim();
  return /[a-z]/i.test(t) || NUMERIC_DATE.test(t);
}
