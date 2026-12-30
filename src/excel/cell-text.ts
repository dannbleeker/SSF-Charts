/** What one cell of the selection says to the datasheet, and which cells of the selection are in the chart. Pure functions of what Excel returned. */
import { MAX_DATA_CELL_CHARS, parseDateToken } from "../core/format";
import { fromEuropeanNumber, looksEuropean } from "../taskpane/cell-number";
import {
  excelSerialToISO,
  formatPattern,
  isDateFormat,
  isTimeFormat,
  precedesFirstDay,
  serialMs,
  withoutLiterals,
} from "./serial-dates";

/**
 * Whether a number format shows the value times 100: only an unquoted, unescaped `%` does (`0.0"%"` and `0.0\%` print
 * a sign beside a number already in percent). Read across all sections; conditional sections are not evaluated.
 */
export function isPercentFormat(code: unknown): boolean {
  return formatPattern(code).includes("%");
}

/**
 * How many times by a thousand the cell is shown smaller than it is: 0 for an ordinary number, 1 for thousands
 * (`#,##0,` shows 1234567 as 1,235), 2 for millions.
 *
 * A comma scales when no digit placeholder follows it before the decimal point or the end; one between placeholders
 * only groups. Read section by section, because the usual thousands format is conditional (`[>=1000]#,##0,"K";0`).
 */
export function thousandsHidden(value: unknown, code: unknown): number {
  if (typeof value !== "number" || !Number.isFinite(value) || value === 0) return 0;
  const scaling = scalingOf(code);
  return scaling ? (scaling.hidden[sectionIndex(value, scaling)] ?? 0) : 0;
}

/**
 * What a number format says about thousands, taken apart once per code and cached (bounded). `null` for a code with no
 * comma, a date, or no real format.
 */
interface Scaling {
  /** Each section's own condition (`[>=1000]`), or null when it has none. */
  conditions: (RegExpExecArray | null)[];
  /** Each section's count of hidden thousands. */
  hidden: number[];
  /** Whether a second section is written, so a negative number takes it. */
  hasNegative: boolean;
}
const SCALINGS = new Map<string, Scaling | null>();
const SCALINGS_MAX = 2000;

function scalingOf(code: unknown): Scaling | null {
  if (typeof code !== "string" || !formatPattern(code).includes(",") || isDateFormat(code)) return null;
  const known = SCALINGS.get(code);
  if (known !== undefined) return known;
  const sections = withoutLiterals(code).split(";");
  const scaling: Scaling = {
    hasNegative: !!sections[1],
    conditions: sections.map((s) => /\[(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)\]/.exec(s)),
    hidden: sections.map((s) =>
      s
        .replace(/\[[^\][]*\]/g, "")
        .split(".")
        .reduce((n, part) => n + (/[0#?](,+)[^0#?,]*$/.exec(part)?.[1].length ?? 0), 0),
    ),
  };
  if (SCALINGS.size >= SCALINGS_MAX) SCALINGS.clear();
  SCALINGS.set(code, scaling);
  return scaling;
}

/** The section of a number format Excel shows `value` with: the first whose condition holds, else by sign. */
function sectionIndex(value: number, { conditions, hasNegative }: Scaling): number {
  if (conditions.some(Boolean)) {
    const holds = (op: string, than: number) =>
      op === "<"
        ? value < than
        : op === ">"
          ? value > than
          : op === "<="
            ? value <= than
            : op === ">="
              ? value >= than
              : op === "="
                ? value === than
                : value !== than;
    const at = conditions.findIndex((c) => !c || holds(c[1], Number(c[2])));
    return at;
  }
  return value < 0 && hasNegative ? 1 : 0;
}

/** A fraction as the percentage points Excel shows for it (0.035 -> 3.5); 15 significant digits, because 0.035 * 100 is 3.5000000000000004. */
function percentPoints(fraction: number): number {
  return Number((fraction * 100).toPrecision(15));
}

/**
 * A date label as the reader takes it: "Jan 26" in a month and two-digit year format gets the hyphen of "Jan-26", because with
 * the space it reads as the 26th of January. Every other label is what the cell shows.
 */
function dateLabel(shown: string, format: unknown): string {
  // Excel spells the one format in several ways: `mmm yy`, `mmm\ yy`, `[$-409]mmm\ yy;@`.
  const code = formatPattern(format).split(";")[0].replace(/\s/g, "");
  return /^mmmm?yy$/i.test(code) ? shown.trim().replace(/ (?=\d\d$)/, "-") : shown;
}

/**
 * Whether a date label's displayed text names the same day as the cell holds, at the resolution the format shows.
 *
 * The pane's date reader is month-first for a dashed date, so a Danish header showing "05-01-2026" (5 January) would
 * read as 1 May; the serial has no locale, so it wins when the two disagree. Only the parts the format has a token for
 * are compared (year, month, day of month): "Jan-26" is the same text for every day of January, so month-end headers
 * are not turned into ISO dates.
 *
 * Text the reader does not take as a date ("Q1 2026", "Monday") is the user's label and is kept, unless it is spelled
 * like a numeric date (three numbers round separators, or two round a slash), which the reader refuses or misreads;
 * the cell is already known to be a date, so the serial speaks.
 */
const NUMERIC_DAY =
  /^(?:\d{1,4}[-/. ]\d{1,2}[-/. ]\d{1,4}|\d{1,2}\/\d{1,2})(?:,?\s+\d{1,2}[:.]\d{2}(?:[:.]\d{2}(?:[.,]\d+)?)?(?:\s*[ap]\.?m\.?)?)?$/i;

function displayNamesTheDay(shown: string, iso: string, format: unknown): boolean {
  const pattern = formatPattern(format).toLowerCase();
  const day = parseDateToken(shown);
  if (day == null) return !NUMERIC_DAY.test(shown.trim());
  const [year, month, dayOfMonth] = iso.split("-").map(Number);
  const read = new Date(day * 86400000);
  if (/y/.test(pattern) && read.getUTCFullYear() !== year) return false;
  if (/m/.test(pattern) && read.getUTCMonth() + 1 !== month) return false;
  // `d` and `dd` are the day of the month; `ddd` and `dddd` are weekday names.
  if (/(?:^|[^d])d{1,2}(?!d)/.test(pattern) && read.getUTCDate() !== dayOfMonth) return false;
  return true;
}

/**
 * The date formats, among one row's or column's labels, whose shown text the pane would read as another day somewhere,
 * or is hidden behind hashes in a cell too narrow for it. All of that row's or column's dates in such a format become ISO, so one axis has one spelling.
 */
export function misreadDateFormats(
  labels: readonly { value: unknown; format: unknown; shown: unknown }[],
  date1904: boolean,
): Set<unknown> {
  const misread = new Set<unknown>();
  for (const { value, format, shown } of labels) {
    if (typeof value !== "number" || typeof shown !== "string" || misread.has(format) || !isDateFormat(format))
      continue;
    const iso = excelSerialToISO(value, date1904);
    if (iso && (/^\s*#+\s*$/.test(shown) || !displayNamesTheDay(dateLabel(shown, format), iso, format)))
      misread.add(format);
  }
  return misread;
}

/** The time of day a date label shows after its day (" 10:30"); nothing where its format shows none. */
function timeShown(serial: number, format: unknown): string {
  const pattern = formatPattern(format).toLowerCase();
  if (!/h/.test(pattern)) return "";
  // The time alone: a day near Excel's last, counted from 1970, is past year 9999 and is written longer.
  // Rounded to the second, as the cell rounds it, and never on into the next day.
  const ms = Math.min(Math.round((serialMs(serial) % 86400000) / 1000) * 1000, 86399000);
  return new Date(ms)
    .toISOString()
    .slice(10, /s/.test(pattern) ? 19 : 16)
    .replace("T", " ");
}

/** The last day Excel has a date for (31-12-9999): a number above it is no time either. */
const LAST_SERIAL = 2958465;

/** A time of day or a duration as a time format without a date shows it, for a cell too narrow to show it itself. */
function timeAlone(value: number, format: unknown): string {
  if (value > LAST_SERIAL) return String(value);
  const raw = withoutLiterals(String(format)).toLowerCase();
  const half = /am\/pm|a\/p/.exec(String(formatPattern(format)).toLowerCase())?.[0];
  const pattern = formatPattern(format)
    .toLowerCase()
    .replace(/am\/pm|a\/p/g, "");
  // Each unit is as wide as its letters ask: "m:ss" shows 5:00 and "[mm]:ss" 05:00.
  const run = (unit: RegExp, text = pattern) => unit.exec(text)?.[0].length ?? 0;
  const pad = (n: number, letters: number) => String(n).padStart(Math.min(2, letters) || 2, "0");
  // Seconds are rounded as the cell rounds them, to as many places as the format shows.
  const places = Math.min(3, /(?:s|\[s+\])\.(0+)/.exec(raw)?.[1].length ?? 0);
  const all = Math.round(value * 86400 * 10 ** places) / 10 ** places;
  const whole = Math.floor(all);
  const fraction = places ? (all - whole).toFixed(places).slice(1) : "";
  const sW = run(/s+/);
  const mW = run(/m+/);
  const seconds = sW ? `:${pad(whole % 60, sW)}${fraction}` : "";
  const minutes = mW ? `:${pad(Math.floor(whole / 60) % 60, mW)}` : "";
  // Brackets count on past the day or the hour, padded to the letters between them.
  const count = (unit: string, n: number) => {
    const letters = new RegExp(`\\[(${unit}+)\\]`).exec(raw)?.[1].length;
    return letters ? String(n).padStart(letters, "0") : undefined;
  };
  const hours = count("h", Math.floor(whole / 3600));
  if (hours) return `${hours}${minutes}${seconds}`;
  const total = count("m", Math.floor(whole / 60));
  if (total) return `${total}${seconds}`;
  const secondsOnly = count("s", whole);
  if (secondsOnly) return `${secondsOnly}${fraction}`;
  if (!pattern.includes("h")) {
    const s = `${pad(whole % 60, sW)}${fraction}`;
    return mW ? `${pad(Math.floor(whole / 60) % 60, mW)}:${s}` : s;
  }
  const hour = Math.floor(whole / 3600) % 24;
  // "a/p" is written as one letter, in the case the format has it.
  const one =
    half === "a/p" ? /a\/p/i.exec(withoutLiterals(String(format)))?.[0].split("/")[hour < 12 ? 0 : 1] : undefined;
  const suffix = half ? ` ${one ?? (hour < 12 ? "AM" : "PM")}` : "";
  return `${pad(half ? hour % 12 || 12 : hour, run(/h+/))}${minutes}${seconds}${suffix}`;
}

/** A percent label as the cell shows it: the format's zeros after the point, and as many more places as it has "#". */
function percentLabel(value: number, format: unknown): string {
  const after = /\.([0#?]+)/.exec(formatPattern(format))?.[1] ?? "";
  const places = Math.min(15, after.length);
  const fixed = Math.min(15, after.lastIndexOf("0") + 1);
  const points = percentPoints(value);
  // Half rounds away from zero, as in the cell, also where the binary number lands just under it.
  const scaled = Math.round(Math.abs(points) * 10 ** places * (1 + 4 * Number.EPSILON));
  let text = ((Math.sign(points) * scaled) / 10 ** places).toFixed(places);
  // Not where `toFixed` answers with an exponent, whose zeros are not places.
  while (!text.includes("e") && places > fixed && text.endsWith("0") && text.split(".")[1]?.length > fixed)
    text = text.slice(0, -1);
  return `${text.replace(/\.$/, "")}%`;
}

export { MAX_DATA_CELL_CHARS };

/**
 * One cell as the text the datasheet reads. `values` holds what a cell stores and the sheet reads what it shows; the
 * number format bridges them.
 *
 *  - A label (first row and column) is the displayed text, so "Jan-26", "10%" and "2024" stay as shown. Exceptions: a
 *    date label whose text the reader would take as another day (`displayNamesTheDay`) is delivered as the serial's ISO
 *    date (plus the time if the format shows the hour), and so are the other dates of that row or column in the same
 *    format (`misreadDateFormats`). A number in a column too narrow ("####") is read from its value, and a date header
 *    that narrow turns its row or column to ISO too.
 *  - A date becomes an ISO string, not its serial, so a Gantt draws a calendar. A number that is no calendar day stays
 *    the number, except one before the first day (0, a negative), which is a gap.
 *  - A percent is multiplied back up (3.5% is stored as 0.035; the pane's paste reads "3.5%" as 3.5).
 *  - Every other cell is untouched.
 */
export function cellText(
  value: unknown,
  format: unknown,
  shown: unknown,
  how: { label: boolean; date1904: boolean; misread?: ReadonlySet<unknown> },
): string {
  if (value == null) return "";
  const date = typeof value === "number" && Number.isFinite(value) && isDateFormat(format);
  // A cell too narrow for its number shows hashes: the column's width talking, so read the value instead.
  const tooNarrow = typeof shown === "string" && /^\s*#+\s*$/.test(shown) && typeof value === "number";
  if (how.label && typeof shown === "string" && !tooNarrow) {
    if (!date) return shown;
    const iso = excelSerialToISO(value, how.date1904);
    const label = dateLabel(shown, format);
    return iso && (how.misread?.has(format) || !displayNamesTheDay(label, iso, format))
      ? iso + timeShown(value, format)
      : label;
  }
  if (typeof value === "number" && Number.isFinite(value)) {
    // A time alone is no date: a label too narrow to show it reads as the time, not as its share of a day.
    if (how.label && !date && value >= 0 && isTimeFormat(format)) return timeAlone(value, format);
    if (date) {
      const iso = excelSerialToISO(value, how.date1904);
      if (iso) return how.label ? iso + timeShown(value, format) : iso;
      // Before the first day (0 from `=IF(done, date, 0)`, a negative) is a gap, not the number 0.
      return precedesFirstDay(value, how.date1904) ? "" : String(value);
    }
    // A label keeps the sign the cell shows: without it 0.1 reads as ten of something.
    if (isPercentFormat(format)) return how.label ? percentLabel(value, format) : String(percentPoints(value));
  }
  // Too long to be a number, a date or a percent: a gap, never walked. Before the formula test, whose apostrophe lengthens it.
  if (typeof value === "string" && !how.label && value.length > MAX_DATA_CELL_CHARS) return "";
  // A text cell starting with "=" would be evaluated as a formula by the datasheet reader, so it gets an apostrophe in
  // front: it reads as text (a gap) rather than blank, so a row of such cells is still a series. Labels are never evaluated.
  // A bare "=" is no formula but the mark a waterfall takes as a total.
  if (typeof value === "string" && !how.label && /^\s*=\s*\S/.test(value)) return "'" + value;
  return String(value);
}

/**
 * Text-typed European numbers ("1.234,5", "12,5") read the way a paste reads them: the vote is the datasheet's own
 * (`looksEuropean`) over the data block, the conversion its `fromEuropeanNumber`.
 *
 * Only text cells vote and are converted: a real number carries no locale (987.5 whatever the separators), and counting
 * it as American evidence would veto the text cells beside it. Labels (first row and column) are excluded. `cells` is
 * what `cellText` made of `values`, cell for cell, so this is called before any edge is trimmed.
 */
export function readEuropeanText(values: unknown[][], cells: string[][]): string[][] {
  const isText = (r: number, c: number) => r > 0 && c > 0 && typeof values[r]?.[c] === "string";
  const votes = cells.map((row, r) => row.map((cell, c) => (isText(r, c) ? cell : "")));
  if (!looksEuropean(votes)) return cells;
  return cells.map((row, r) => row.map((cell, c) => (isText(r, c) ? fromEuropeanNumber(cell) : cell)));
}

/** The selection less the rows and columns that are not in the chart (`keepRow` / `keepCol`): hidden and filtered-out rows are still rows of `values`. */
export function keepVisible<T>(grid: T[][], keepRow: boolean[], keepCol: boolean[]): T[][] {
  return grid.filter((_, r) => keepRow[r]).map((row) => row.filter((_, c) => keepCol[c]));
}

/**
 * How many leading rows and columns of the selection are blank. Asked of the raw values, before `cellText`, because a
 * cell's label status comes from its position, so the leading edge is cut from `values`, `numberFormat` and `text` alike.
 *
 * A blank column in front of a column of numbers with a header is the series-name column of a table with unnamed rows,
 * so one such column is kept; with a blank header cell above the numbers they are row labels and the blank column is
 * padding. Leading blank rows are always cut. "Blank" is what `sheetToData` calls blank: whitespace only.
 */
export function leadingBlank(values: unknown[][]): { rows: number; cols: number } {
  const blank = (v: unknown) => v == null || String(v).trim() === "";
  let rows = 0;
  while (rows < values.length && values[rows].every(blank)) rows++;
  let cols = Infinity;
  for (let r = rows; r < values.length; r++) {
    let c = 0;
    while (c < values[r].length && blank(values[r][c])) c++;
    cols = Math.min(cols, c);
  }
  if (!Number.isFinite(cols)) cols = 0;
  // The blank run is kept (one column) only when the column after it is a data column: numbers under it AND a header
  // above it. Cutting it would make that column the name column. Numbers under a blank header cell are row labels.
  const header = values[rows] ?? [];
  const dataNext = !blank(header[cols]) && values.slice(rows + 1).some((row) => typeof row[cols] === "number");
  if (cols > 0 && dataNext) cols--;
  return { rows, cols };
}

/** The grid with its first `rows` rows and `cols` columns cut off. */
export function dropLeading<T>(grid: T[][] | undefined, edge: { rows: number; cols: number }): T[][] | undefined {
  return grid?.slice(edge.rows).map((row) => row.slice(edge.cols));
}

/**
 * The grid without its trailing blank rows and columns. A trailing blank row is harmless to `sheetToData` but stamps
 * `stack: 0` on every series; a trailing blank column is an empty-label category (`A1:Z20` round a 3 x 4 table drew 25).
 * A blank column in the middle is the user's own gap and stays, as does a column with a header and no values. Leading
 * blanks are cut earlier, off the raw values (`leadingBlank`).
 */
export function trimBlankEdges(cells: string[][]): string[][] {
  const blank = (cell: string | undefined) => (cell ?? "").trim() === "";
  let rows = cells.length;
  while (rows > 0 && cells[rows - 1].every(blank)) rows--;
  const used = cells.slice(0, rows);
  const width = (row: string[]) => {
    let c = row.length;
    while (c > 0 && blank(row[c - 1])) c--;
    return c;
  };
  const cols = used.reduce((n, row) => Math.max(n, width(row)), 0);
  return used.map((row) => row.slice(0, cols));
}
