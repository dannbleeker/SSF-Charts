/** Excel's date representation, and how to tell it from a quantity. Pure functions, with no DOM dependency. */

/**
 * Whether a number format is a date.
 *
 * Decided from the format code, never the value: a date arrives as a serial (2026-01-05 is 46027), which looks like any
 * quantity. The code is taken apart first (`formatPattern`) so that `"Day"` or `[$-409]0.00` do not read as dates.
 */
export function isDateFormat(code: unknown): boolean {
  const bare = formatPattern(code);
  // `m` is minutes beside h or s; a y or d settles it as a date; a run of m alone is a month.
  return /[yd]/i.test(bare) || (/m/i.test(bare) && !/[hs]/i.test(bare));
}

/** Whether a format shows a time of day or a duration (h:mm, hh:mm AM/PM, [h]:mm, mm:ss): an h or an s in the pattern, which also settles an m. */
export function isTimeFormat(code: unknown): boolean {
  return /[hs]/i.test(formatPattern(code));
}

/**
 * A format code with everything that is not pattern taken out: `[$-409]` and `[Red]` sections, quoted literals, and
 * `\m` / `_m` escapes. "" for a non-string or General.
 *
 * The elapsed-time brackets `[h]`, `[m]`, `[s]` are pattern, not sections: each becomes an `h`, so that `[h]:mm` keeps
 * a time part and its `mm` is not read as a month.
 */
export function formatPattern(code: unknown): string {
  const raw = typeof code === "string" ? code : "";
  if (!raw || raw === "General") return "";
  // Excel limits a number format to 255 characters; a longer code is hostile input, read as General and never taken apart.
  if (raw.length > PATTERN_KEY_MAX) return "";
  const known = PATTERNS.get(raw);
  if (known !== undefined) return known;
  patternsComputed++;
  const pattern = takeApart(raw);
  // Bounded so a workbook of all-distinct formats cannot grow the cache without limit.
  if (PATTERNS.size >= PATTERN_CACHE_MAX) PATTERNS.clear();
  PATTERNS.set(raw, pattern);
  return pattern;
}

/** The pattern of each distinct format code seen: a selection repeats a few codes across many cells. */
const PATTERNS = new Map<string, string>();
const PATTERN_CACHE_MAX = 2000;
/** Longest format code Excel allows. */
const PATTERN_KEY_MAX = 255;
let patternsComputed = 0;

/** How many patterns were actually taken apart rather than remembered; for tests. */
export function _patternsComputedForTest(): number {
  return patternsComputed;
}

function takeApart(raw: string): string {
  return withoutBrackets(
    raw
      .split(/"[^"]*"/)
      .join("")
      .replace(/\[(?:h+|m+|s+)\]/gi, "h"),
  ).replace(/[\\_].?/g, "");
}

/**
 * `text` with every `[...]` block removed, from a `[` to the first `]` after it.
 *
 * Not a regex: unclosed `[` made `/\[[^\]]*\]/` rescan to the end from each one (quadratic). A `[` with no `]` after
 * it means no later `[` has one either, so the rest is kept.
 */
function withoutBrackets(text: string): string {
  let out = "";
  let at = 0;
  for (;;) {
    const open = text.indexOf("[", at);
    if (open < 0) break;
    const close = text.indexOf("]", open + 1);
    if (close < 0) break;
    out += text.slice(at, open);
    at = close + 1;
  }
  return out + text.slice(at);
}

/**
 * Whether the serial is before the first day the workbook can name.
 *
 * On the 1900 system the first day is serial 1, so 0 (shown "1/0/1900"), a time of day like 0.5, and any negative are
 * no day. On the 1904 system serial 0 is 1904-01-01 and only a negative precedes it. A 0 in a date column often means
 * "no date" (`=IF(done, date, 0)`), so it must not read as a real day.
 */
export function precedesFirstDay(serial: number, date1904 = false): boolean {
  return date1904 ? serial < 0 : serial < 1;
}

/** A serial in milliseconds, rounded to the nearest ten so `=A2+1/24` drift does not put midnight on the evening before. */
export const serialMs = (serial: number): number => Math.round(serial * 8640000) * 10;

/**
 * An Excel serial number as an ISO date, or "" when the number names no calendar day (the caller keeps the number).
 *
 * The 1900 epoch is 1899-12-30, not 1900-01-01: Excel reproduces Lotus 1-2-3's belief that 1900 was a leap year, so
 * serial 60 is a day that never existed. That anchor is right from serial 61 on; serials 1 to 59 are anchored one day
 * earlier and serial 60 has no date. A 1904-system workbook counts from 1904-01-01 with no phantom day. UTC
 * throughout, so the day never shifts with the timezone.
 *
 * Any number can arrive in a date-formatted cell (a Unix timestamp, yyyymmdd, an id). `toISOString` throws RangeError
 * past the Date range and returns a signed six-digit year just below it, so the result is checked to be a four-digit
 * year.
 */
export function excelSerialToISO(serial: number, date1904 = false): string {
  if (!Number.isFinite(serial) || Math.abs(serial) > 1e8) return "";
  if (precedesFirstDay(serial, date1904)) return "";
  const ms = serialMs(serial);
  const day = Math.floor(ms / 86400000);
  // The phantom day: the "two days early" anchor below is right only from serial 61.
  if (!date1904 && day === 60) return "";
  const epoch = date1904
    ? Date.UTC(1904, 0, 1)
    : day >= 1 && day < 60
      ? Date.UTC(1899, 11, 31)
      : Date.UTC(1899, 11, 30);
  const when = new Date(epoch + ms);
  if (Number.isNaN(when.getTime())) return "";
  const iso = when.toISOString().slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(iso) ? iso : "";
}

/**
 * Whether the workbook counts from 1904, given what it answered for DATE(2000,1,1) (36526 on 1900, 35064 on 1904).
 * Decoding the answer as a 1904 serial lands on 2000-01-01 only for the 1904 system; any other answer reads as 1900.
 */
export function isDate1904(serialOf2000: unknown): boolean {
  return (
    typeof serialOf2000 === "number" &&
    Number.isFinite(serialOf2000) &&
    excelSerialToISO(serialOf2000, true) === "2000-01-01"
  );
}
