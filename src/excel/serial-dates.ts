/**
 * Excel's date representation, and how to tell it from a quantity.
 *
 * SEPARATE FROM `excel.ts` because that module wires the pane on import — it
 * reaches for `document` at load — so nothing there can be unit-tested without
 * a DOM. These two functions are pure and carry the whole decision, which is
 * the part worth testing: the rest of the bridge is plumbing.
 */

/**
 * IS THIS NUMBER FORMAT A DATE?
 *
 * Decided from the FORMAT CODE, never from the value. Excel returns a date
 * cell's `values` entry as a serial number — 2026-01-05 arrives as 46027 — and
 * a serial number is indistinguishable from a quantity by inspection. 46027 is
 * a perfectly ordinary revenue figure.
 *
 * The code is taken apart before it is read (`formatPattern`), because the
 * parts that are not the pattern can hold anything. Only once those are gone
 * does a y/m/d token mean what it looks like — otherwise `"Day"` or
 * `[$-409]0.00` would read as dates.
 */
export function isDateFormat(code: unknown): boolean {
  const bare = formatPattern(code);
  // `m` is MINUTES when it sits beside h or s; any y or d settles it outright,
  // and a run of m with no time parts around it is a month.
  return /[yd]/i.test(bare) || (/m/i.test(bare) && !/[hs]/i.test(bare));
}

/** Whether a format shows a time of day or a duration (h:mm, hh:mm AM/PM, [h]:mm, mm:ss): an h or an s in the pattern, which also settles an m. */
export function isTimeFormat(code: unknown): boolean {
  return /[hs]/i.test(formatPattern(code));
}

/**
 * A FORMAT CODE WITH EVERYTHING THAT IS NOT PATTERN TAKEN OUT, leaving the
 * tokens Excel reads: `[$-409]` and `[Red]` are locale and colour sections,
 * `"y"` inside quotes is a literal the user typed, and `\m` and `_m` are
 * escapes. "" for a code that is not one, or is General.
 *
 * ELAPSED-TIME TOKENS ARE BRACKETED TOO, and they are the one bracket that is
 * pattern. `[h]`, `[m]` and `[s]` (and their doubled forms) run past 24 hours,
 * 60 minutes and 60 seconds, which is how a timesheet is written. Stripping
 * them with the sections took `[h]:mm` down to `:mm` — an `m` with no `h` or
 * `s` beside it, which `isDateFormat` reads as a MONTH — so every duration
 * arrived as a date in 1899 and charted as -25,568. The only question the `m`
 * rule asks of a code is whether a time part is present, and any of the three
 * is one, so each becomes an `h`. `[mm]:ss` and a lone `[m]` came out right
 * before by luck of what was left over; this makes them right on purpose.
 */
export function formatPattern(code: unknown): string {
  const raw = typeof code === "string" ? code : "";
  if (!raw || raw === "General") return "";
  // Excel's own number-format limit is 255 characters, so a longer code is no real format: it is read as General and
  // never taken apart. It used to be computed on every cell and only not pinned (1500 distinct 200 KB codes would
  // hold ~300M characters as keys), but a code from a workbook is hostile input and a 32,767-character one costs
  // ~1.4 ms a cell: minutes over a big table, for a format Excel would not have let anyone type.
  if (raw.length > PATTERN_KEY_MAX) return "";
  const known = PATTERNS.get(raw);
  if (known !== undefined) return known;
  patternsComputed++;
  const pattern = takeApart(raw);
  // Bounded: a workbook whose formats are all distinct must not grow this without limit.
  if (PATTERNS.size >= PATTERN_CACHE_MAX) PATTERNS.clear();
  PATTERNS.set(raw, pattern);
  return pattern;
}

/**
 * The pattern of each distinct format code seen, because a selection repeats a handful of codes across
 * hundreds of thousands of cells and the take-apart is a split, a replace and a bracket walk each time
 * (a 310-character code made a 500k-cell selection four times slower than "0.00"). A pure function of
 * the code, so the answer is the same cached or not.
 */
const PATTERNS = new Map<string, string>();
const PATTERN_CACHE_MAX = 2000;
/** Longest format code that is one: Excel limits a number format to 255 characters. A longer code reads as General. */
const PATTERN_KEY_MAX = 255;
let patternsComputed = 0;

/** How many times a pattern was actually taken apart rather than remembered; for tests. */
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
 * `text` with every `[...]` block removed: from a `[` to the first `]` after it.
 *
 * What `text.split(/\[[^\]]*\]/).join("")` does, minus its cost: a code made of
 * unclosed `[` made that regex rescan to the end of the string from each one, a
 * quadratic walk on a number format that arrives from a workbook. A `[` with no
 * `]` after it means no later `[` has one either, so the rest is kept as it is.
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
 * IS THIS SERIAL BEFORE THE FIRST DAY THE WORKBOOK CAN NAME?
 *
 * On the 1900 system the first day is serial 1 (1900-01-01), so everything below
 * it is no day: Excel shows 0 as "1/0/1900", a time of day with no date (0.5, from
 * =TIME(12,0,0)) as "1/0/1900 12:00", and a negative as "########". Reading 0.5
 * against the 1899-12-30 anchor invented a day that never existed and put a Gantt
 * bar's end in 1899.
 * On the 1904 system serial 0 IS 1904-01-01 and only a negative is before it.
 * A 0 in a date column is how `=IF(done, date, 0)` says "no date", and reading it
 * against the 1899-12-30 anchor made it a real day that flipped the whole chart
 * into date mode, with every genuine date in the column read 25,569 days off.
 */
export function precedesFirstDay(serial: number, date1904 = false): boolean {
  return date1904 ? serial < 0 : serial < 1;
}

/**
 * A serial in milliseconds, to the nearest ten: a column filled with `=A2+1/24` drifts by up to a millisecond or so,
 * and midnight must not come out as the evening before. The day and the time of a cell are both taken from this.
 */
export const serialMs = (serial: number): number => Math.round(serial * 8640000) * 10;

/**
 * An Excel serial number as an ISO date.
 *
 * The epoch is 1899-12-30, not 1900-01-01: Excel deliberately reproduces Lotus
 * 1-2-3's belief that 1900 was a leap year, so serial 60 is a day that never
 * existed and every later serial sits one further out than the arithmetic
 * suggests. Anchoring two days early is what absorbs that. That holds from serial 61
 * on; serials 1 to 59 (1900-01-01 to 1900-02-28) come BEFORE the phantom day and
 * are anchored one day early, and serial 60 is the phantom day itself, which has
 * no date ("").
 *
 * A WORKBOOK ON THE 1904 DATE SYSTEM counts from 1904-01-01 instead (Excel's
 * "Use 1904 date system", and the default of Mac Excel before 2011). There is
 * no phantom day to absorb, so the anchor is the date itself, and the same day
 * is 1,462 serials smaller: 2026-01-05 is 46027 in one and 44565 in the other.
 * `values` carries only the number, so reading a 1904 serial against the 1900
 * anchor put every date exactly four years and a day early, with nothing on
 * screen to say so.
 *
 * UTC throughout — a local-time Date would shift the day across a timezone and
 * hand back the wrong date for half the world, invisibly to whoever wrote it.
 *
 * "" WHEN THE NUMBER IS NO CALENDAR DAY, and any number can arrive: a cell with a
 * date format holds whatever was typed or pasted into it — a Unix timestamp in
 * milliseconds, a yyyymmdd integer, an id — and Excel shows "########" for all of
 * them. `toISOString` THROWS RangeError past the Date range (about 1e8 serials),
 * which took the whole Generate down with "Failed: Invalid time value" and no
 * cell named; and between Excel's last day (2958465, 9999-12-31) and that edge it
 * returns a signed six-digit year, which `slice(0, 10)` cut into "+057370-04" for
 * 20260105 — a string that `sheetToData` then read as the number 20234525. The
 * answer is checked as a string, the way the datasheet's `isoDay` checks its twin:
 * four-digit year or nothing. The caller keeps the number it was given.
 */
export function excelSerialToISO(serial: number, date1904 = false): string {
  if (!Number.isFinite(serial) || Math.abs(serial) > 1e8) return "";
  if (precedesFirstDay(serial, date1904)) return "";
  const ms = serialMs(serial);
  const day = Math.floor(ms / 86400000);
  // The phantom day sits at serial 60 (Excel's 1900-02-29), so the "two days early"
  // anchor below is right only from serial 61 on. Before it every serial is one day
  // closer to the real calendar: 1 is 1900-01-01 and 59 is 1900-02-28, where the
  // plain anchor said 1899-12-31 and 1900-02-27. Serial 60 itself is no date at
  // all, so it is answered as none and the caller keeps the number, like any other
  // serial that names no calendar day. A time-only value (a serial below 1) was
  // turned away above as before the first day.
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
 * DOES THE WORKBOOK COUNT FROM 1904, given what it answered for DATE(2000,1,1)?
 *
 * Nothing in a cell says which system it was stored in, so the workbook is
 * asked to do the one thing that depends on it: build a date. DATE(2000,1,1) is
 * 36526 on the 1900 system and 35064 on the 1904 one. Decoding the answer as a
 * 1904 serial lands on 2000-01-01 only if that is what it is, so no table of
 * magic numbers is kept here; any other answer (a host that returned an error
 * or nothing) reads as the 1900 system, which is what the bridge assumed
 * before it could ask.
 */
export function isDate1904(serialOf2000: unknown): boolean {
  return (
    typeof serialOf2000 === "number" &&
    Number.isFinite(serialOf2000) &&
    excelSerialToISO(serialOf2000, true) === "2000-01-01"
  );
}
