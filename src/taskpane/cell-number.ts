/**
 * Reading and spelling a number: what a typed or pasted cell holds, in whatever dress it arrives.
 *
 * Plain and grouped numbers (US, lakh, European), currency, minus and percent dressing, native digits, the locale's
 * decimal mark, the decimal-comma reading of a paste or a typed cell, and the one place a raw cell becomes a number
 * or a calendar day (`rawCellValue`). Pure text in, number out: no DOM, no sheet, no formulas.
 */

import { MAX_DATA_CELL_CHARS } from "../core/chart";
import { decimalMarkOf, localeTag, parseDateToken } from "../core/format";
import { CURRENCY_ABBREVIATION_PATTERN, ISO_CURRENCY_PATTERN } from "./currency-codes";

/** `numericValue`'s one-reading shape: "12", "-3", "0.5", "-12.75". */
const PLAIN_DECIMAL = /^-?\d+(?:\.\d+)?$/;

/**
 * A cell's number, accepting the US thousands grouping Excel copies ("1,234") and the dressing Excel puts around a
 * number it DISPLAYS (see `readNumberText`). A comma anywhere else is refused: stripping it would turn a European
 * "1.234,5" into 1.2345 (a silent 1000x error), and a visible gap beats a wrong number.
 */
function numericValue(text: string): number {
  if (text.length > MAX_DATA_CELL_CHARS) return NaN;
  // The commonest cell by far, and one with a single reading: ASCII digits, at most one leading minus and one
  // ". digits". Nothing below can read it differently, and skipping the regexes matters on a sheet of a million.
  if (PLAIN_DECIMAL.test(text)) return Number(text);
  const d = readNumberText(text);
  // The trailing "%" is taken off HERE so that a percent inside accounting parentheses ("(20%)") and one beside a
  // currency sign ("$5%", no number) are judged by the same reader as the rest of the dressing. Not
  // `replace(/\s*%$/, "")`, which backtracks from every space of a long run.
  return d ? d.sign * plainNumber(d.core) : plainNumber(text.endsWith("%") ? text.slice(0, -1).trimEnd() : text);
}

/**
 * Decimal syntax and nothing else: what the last resort may hand to `Number()`, which also takes radix literals
 * ("0x1A") and reads "" as 0 (a cell holding only "%", once the percent is off).
 */
const DECIMAL = /^\s*[+-]?(\d+(?:\.\d*)?|\.\d+)(e[+-]?\d+)?\s*$/i;

/** The number in text that carries nothing but digits and separators. */
function plainNumber(text: string): number {
  if (US_GROUPED.test(text) || LAKH_GROUPED.test(text)) return Number(text.replace(/,/g, ""));
  return DECIMAL.test(text) ? Number(text) : NaN;
}

/**
 * "1,234" / "1,234.5": the US thousands grouping Excel copies. The first group opens with a NON-ZERO digit, as
 * `EU_GROUPED`'s does: "0,500" is the decimal 0.5 a Danish Excel prints, not five hundred, and must not count as
 * American evidence in `looksEuropean`.
 */
const US_GROUPED = /^[+-]?[1-9]\d{0,2}(,\d{3})+(\.\d+)?$/;

/**
 * "12,34,567.89" / "1,00,000": the Indian grouping en-IN and hi-IN print, one group of three at the end and then
 * groups of two. The comma is a thousands mark with a dot decimal, so it reads like `US_GROUPED`; no other
 * convention puts a two-digit group before a three-digit one, so a bare "12,34" (a decimal comma) never matches.
 * The first group opens with a non-zero digit, as `US_GROUPED`'s does: "0,12,345" is no number and must not count
 * as American evidence.
 */
const LAKH_GROUPED = /^[+-]?[1-9]\d?(,\d{2})+,\d{3}(\.\d+)?$/;

/**
 * "1.234" / "1.234.567,89": dot groups, optionally with a comma decimal. A thousands group cannot START with a zero:
 * "0.500" would lose its dot in `fromEuropeanNumber` and be stored as 500, a silent 1000x error. It matches nothing,
 * is returned as typed, and the sheet reads it as 0.5.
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
 * ONE CURRENCY SIGN, as Excel prints it: any Unicode currency symbol, the Nordic "kr" / "kr.", or an ISO 4217 code in
 * capitals ("DKK 1.234,50", "1,234 USD"). The ISO list is CLOSED (`currency-codes.ts`): a rule that read any three
 * letters as a currency would read "ABC 5" as 5, so "abc 5", "Total 5" and "Top 10" stay words and only a real code,
 * in capitals, is a sign. Codes that are also words ("TOP", "ALL", "TRY") are in the list, so "TOP 10" reads as 10.
 *
 * A symbol may carry up to three letters in front of it, which is how Excel prints every dollar that is not THE
 * dollar ("R$ 1.234,50", "US$ 5", "NZ$", "HK$", "C$"): the letters only say whose. A cell read as a gap casts no
 * vote in `looksEuropean`, which would leave the dot-grouped integers beside it read 1000x too small.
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
 * What a thousands group may be separated by: a plain, no-break, narrow no-break (fr-FR) or thin space, or the
 * APOSTROPHE de-CH, fr-CH and it-CH print ("1'234.50", and U+2019). Nothing else uses an apostrophe between digits,
 * so unlike a comma it names a thousands mark and nothing more.
 */
const GROUP_GAP = String.raw`[ \u{a0}\u{202f}\u{2009}'\u{2019}]`;
const GROUP_GAP_ALL = new RegExp(GROUP_GAP, "gu");

/**
 * A NUMBER AS EXCEL DISPLAYS IT: the digits, and the dressing round them.
 *
 *     [ sign | ( ] [ currency ]  digits-and-separators  [ currency | % | ) ]
 *
 * Excel's text/plain clipboard carries the DISPLAYED text: the accounting negative `(20)`, a currency sign (`$1,234`,
 * `1.234,50 €`, `kr. 1.234`), the true minus (U+2212) some locales print, and a space or no-break space as the
 * thousands group (`1 234`). None of these is ambiguous the way a comma is.
 *
 * It does not guess. A comma that is not a US group still reads as a gap here (`plainNumber`), and the dressing must
 * be coherent or the cell is not a number: one sign, one currency, balanced parentheses, and never a parenthesis AND
 * a minus ("(-5)"), a percent AND a currency ("$5%"), or two currencies.
 *
 * A minus AFTER the digits is a negative, and the one sign allowed there ("45-", "1.234,50-"; SAP and most ERP list
 * exports write negatives that way). Nothing else puts a lone hyphen straight after a number: a part number
 * ("2024-05"), a range ("3-5") and a fraction ("1/2") all have more digits behind the separator. Without it the DATE
 * reader would take "45-" for 1 January 2045 (`rawCellValue`). Only a minus ADJOINING the digits counts, so "45 -"
 * stays a gap.
 *
 * NATIVE DIGITS are read as the digits they are (`latinNumerals`, every Unicode Nd block), because every pattern
 * here is anchored on ASCII.
 *
 * `pre` and `post` are handed back VERBATIM so `fromEuropeanNumber` can rewrite the digits inside them and put the
 * cell's own dressing back: a share table must still read as a share in the grid, and `(1.234,50)` as a negative.
 * That also lets the European vote see through percent signs, so this is the one place a cell's dressing is
 * understood, for the reader and the vote.
 *
 * The spaced group opens with a non-zero digit, like `US_GROUPED`'s: "0 500" is no number and stays a gap, which
 * `rawCellValue` then refuses as it does any other text.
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
 * The code point of the "0" of every Unicode decimal-digit block (general category Nd), ascending. Every Nd block is
 * ten contiguous code points, so a digit's value is its distance from the nearest zero at or below it. A literal, not
 * a scan at load; `test/datasheet-native-digits.test.ts` asserts it equals a scan of `\p{Nd}`.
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
 * Text with native digits and separators spelled the way every pattern in this file expects: "٢٥" -> "25",
 * "٣٫٥" -> "3.5", "٢٥٪" -> "25%".
 *
 * Every Unicode decimal digit (`\p{Nd}`) is read as its value. The Arabic decimal (U+066B), thousands (U+066C) and
 * percent (U+066A) marks each name exactly one separator, so mapping them is not a guess. The invisible direction
 * marks (ALM, LRM, RLM) that RTL locales put round a number are dropped: `trim` does not remove them. Latin input
 * passes through untouched.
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
 * The decimal mark a locale writes: "," for da-DK, de-DE and fr-FR, "." otherwise (and for a tag that is no locale).
 *
 * Through `localeTag`, the engine's own reading of the string, so the pane parses numbers in the locale the chart
 * PRINTS in: Intl refuses a POSIX spelling like `de_DE`. The chart's own cached formatter answers.
 */
export function decimalMark(locale: string): "." | "," {
  return decimalMarkOf(locale) === "," ? "," : ".";
}

/**
 * A locale whose grouping is NOT every three digits: the pattern of a number written in it, and its marks. Null for
 * one whose grouping is.
 *
 * en-IN and hi-IN write a lakh as 1,00,000, which the three-digit rule reads as no number. Read off the runtime's own
 * formatting (the integer parts of a sample), so no locale is hard-coded; only a "," or "." group mark is taken, the
 * two the rest of this reader understands.
 */
interface IrregularGrouping {
  pattern: RegExp;
  group: string;
  decimal: string;
}
const irregularGrouping = new Map<string, IrregularGrouping | null>();
function localeGrouping(raw: string): IrregularGrouping | null {
  const locale = localeTag(raw);
  if (irregularGrouping.has(locale)) return irregularGrouping.get(locale)!;
  let found: IrregularGrouping | null = null;
  try {
    const parts = new Intl.NumberFormat(locale).formatToParts(123456789.5);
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
  // The locale is whatever the config says; a pane meets a few.
  if (irregularGrouping.size >= 64) irregularGrouping.clear();
  irregularGrouping.set(locale, found);
  return found;
}

/**
 * A NUMBER TYPED INTO ONE OF THE PANE'S OWN BOXES (Axis scale, Axis break, a Value line), read in the convention of
 * the chart's locale.
 *
 * `Number(text)` is the machine spelling only: "0,5" is NaN and "3.000" is 3 to a Dane who meant three thousand. A
 * box has no block of cells to take evidence from, so the evidence is the locale the chart is labelled in.
 *
 * Only the ONE ambiguous shape is left to the locale: a single mark followed by exactly three digits, "1,500" /
 * "3.000". Where the locale writes that mark as its decimal it is a decimal (1.5, 3), and where it is the group mark
 * it is a group (1500, 3000). Every other spelling has one reading in any locale: "0,5" and "1.25" are decimals,
 * "1.234.567" and "1,234,567" are groups, "1.234,5" and "1,234.5" put the decimal where the LAST mark is.
 * A leading zero ("0.500") cannot open a thousands group, so it is a decimal where a decimal reading exists, and
 * where none does ("0.500.500", "0.500,5", "0 500") it is NaN, never a group: every group pattern below opens with a
 * non-zero digit. Anything that is none of these is NaN, the same refusal `numericValue` gives a comma it cannot
 * place.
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
  // A space or apostrophe is a group mark and nothing else, but only between digits in threes, or it is not a number.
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
 * IS THIS PASTE WRITTEN IN THE EUROPEAN CONVENTION: dot for thousands, comma for the decimal?
 *
 * `numericValue` refuses a comma it cannot place (a gap beats a wrong number), but `Number()` is willing to read the
 * dot half: "1.234" as one and a bit, "2.500" as 2.5, a silent factor of a thousand on a sheet whose only difference
 * from a US one is the punctuation.
 *
 * Per cell it cannot be decided: "1.234" is a good en-US decimal. Across a paste it usually can, because the
 * evidence arrives in the same clipboard block: a comma that is not a thousands group is a decimal comma, and a
 * decimal comma means the dots are groups.
 * So this asks for evidence in BOTH directions and answers only when one side is unopposed. A block carrying both (a
 * mixed paste, or a category named "1,5") gets the plain reading, the honest outcome when the sheet contradicts itself.
 */
export function looksEuropean(cells: string[][]): boolean {
  let european = false;
  let american = false;
  for (const row of cells) {
    for (const cell of row) {
      // A cell's dressing is taken off before any of these are asked: every pattern here is anchored, and a share
      // table is the likeliest paste. See `readNumberText`.
      const t = bareNumber(cell);
      if (!t) continue;
      if (EU_GROUPED.test(t) && t.includes(",")) european = true;
      else if (EU_MANY_GROUPS.test(t) && !dottedQuad(t)) european = true;
      else if (EU_DECIMAL.test(t) && !US_GROUPED.test(t)) european = true;
      // American evidence: a US grouping (or its Indian cousin), or a dot decimal that CANNOT be a group because it
      // does not carry exactly three digits ("987.5", "1.2"). A bare "1.234" is not evidence either way, and neither
      // is "0.500" (0.5 in either reading): counting it would take the conversion away from every European cell
      // beside it.
      if (US_GROUPED.test(t) || LAKH_GROUPED.test(t)) american = true;
      else if (/^[+-]?\d+\.\d+$/.test(t) && !/^[+-]?\d{1,3}(\.\d{3})+$/.test(t)) american = true;
    }
  }
  return european && !american;
}

/**
 * One cell rewritten from the European convention into the one this sheet stores, the plain machine form `Number()`
 * reads.
 *
 * Rewritten at paste time, into the grid, on purpose: converting on every read would make the same characters mean
 * different things depending on cells elsewhere and hide the decision. Here the user watches 1.234 become 1234 in the
 * cell and can fix a wrong guess. Anything that is not a number in that convention (text, a date, a formula) comes
 * back untouched.
 */
export function fromEuropeanNumber(text: string): string {
  // The dressing is carried through rather than dropped: `rawCellValue` strips it later, and a share table must
  // still READ as a share in the grid (and "(1.234,50)" as a negative).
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
 * A DECIMAL COMMA TYPED INTO A CELL, read as the same text pasted as that one cell would be. `numericValue` refuses a
 * comma it cannot place, which is right for an unknown cell and wrong for one that can only be a decimal comma. So a
 * typed data cell gets the paste's own question (`looksEuropean` of that one cell: yes to 12,5 / 0,75 / 1.234,5, no
 * to 1,234, to "1.234" and to text) and the paste's own rewrite (`fromEuropeanNumber`). Returns the rewritten text,
 * or null when the cell is to be left as typed.
 *
 * The sheet reads it at every key, the box changes when the cell is left: rewriting the box key by key would turn the
 * "1,2" on the way to "1,234" into 1.2 for good. The box is rewritten (and the note said) only when the person
 * leaves the cell (`wireTypedDecimal`). A formula ("=SUM(1,5)") is never a number, and a label (row 0, column 0) is
 * a word, as in a paste.
 */
export function typedDecimal(text: string, ri: number, ci: number): string | null {
  if (ri === 0 || ci === 0 || !/[,.]/.test(text) || text.trimStart().startsWith("=")) return null;
  if (!looksEuropean([[text]])) return null;
  const out = fromEuropeanNumber(text);
  return out === text ? null : out;
}

/**
 * The number a raw cell holds, and whether it got there as a calendar date. The single place a typed cell becomes a
 * number.
 *
 * The date reader is asked only about text that can be a date: `Date.parse` accepts nearly anything made of digits
 * and punctuation ("45-" as 1 January 2045, "1/2" as 2 January 2001, "1:100" as the year 100), and each would flip
 * the whole ChartData into date mode. Two doors are closed:
 *
 *  - a cell the number reader recognised WITH its dressing ("1,5-", "(1,5)") is a number whose separator could not be
 *    placed, and is refused as one. A bare "15.01.2026" also matches the number pattern and is no such thing, so only
 *    DRESSED text is shut out; the undressed shapes are `parseDateToken`'s to judge.
 *  - digits-only text must be spelled like a date (`NUMERIC_DATE` in `core/format.ts`).
 */
export function rawCellValue(raw: string): { n: number; date: boolean } {
  if (raw.length > MAX_DATA_CELL_CHARS) return { n: NaN, date: false };
  const num = numericValue(raw);
  if (Number.isFinite(num)) return { n: num, date: false };
  const dressed = readNumberText(raw);
  if (dressed && (dressed.pre.trim() || dressed.post.trim())) return { n: NaN, date: false };
  const day = parseDateToken(raw);
  return day != null ? { n: day, date: true } : { n: NaN, date: false };
}
