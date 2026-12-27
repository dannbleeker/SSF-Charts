/**
 * What one cell of the selection says to the datasheet, and which cells of the
 * selection are in the chart at all.
 *
 * SEPARATE FROM `excel.ts` for the reason `serial-dates.ts` is: that module
 * wires the pane on import, so nothing in it can be unit-tested without a DOM,
 * and every decision here is a pure function of what Excel handed back.
 */
import { MAX_DATA_CELL_CHARS } from "../core/chart";
import { parseDateToken } from "../core/format";
import { fromEuropeanNumber, looksEuropean } from "../taskpane/cell-number";
import { excelSerialToISO, formatPattern, isDateFormat, precedesFirstDay, serialMs } from "./serial-dates";

/**
 * IS THIS NUMBER FORMAT A PERCENT — does the cell show its value times 100?
 *
 * Only an unquoted, unescaped `%` does. `0.0"%"` and `0.0\%` print a percent
 * sign beside a number that was already in percent, which is how a column of
 * plain 3.5s is made to read as shares, and multiplying those would be the
 * mistake this exists to prevent in the other direction. The code is read the
 * way `isDateFormat` reads it, through `formatPattern`, and across ALL of its
 * sections: a format whose sections disagree about the `%` is not in common
 * use, and a conditional section (`[<1]0%;0.0`) would need the value tested
 * against its condition to settle, which nothing here has called for.
 */
export function isPercentFormat(code: unknown): boolean {
  return formatPattern(code).includes("%");
}

/**
 * HOW MANY TIMES BY A THOUSAND THIS CELL IS SHOWN SMALLER THAN IT IS: 0 for an ordinary number, 1 for one shown in
 * thousands (`#,##0,` shows 1234567 as 1,235), 2 for millions.
 *
 * A comma scales when no digit placeholder follows it before the decimal point or the end; one between placeholders only
 * groups. The code is read section by section, because the everyday thousands format is conditional
 * (`[>=1000]#,##0,"K";0`) and shows a 500 in the same column as it is.
 */
export function thousandsHidden(value: unknown, code: unknown): number {
  if (typeof value !== "number" || !Number.isFinite(value) || value === 0) return 0;
  const scaling = scalingOf(code);
  return scaling ? (scaling.hidden[sectionIndex(value, scaling)] ?? 0) : 0;
}

/**
 * What a number format says about thousands, taken apart ONCE per code: a selection repeats a handful of codes across
 * hundreds of thousands of cells, and the section split and the regexes were redone for each. A pure function of the code, held
 * the way `formatPattern` holds its answers and bounded the same way. `null` for a code with no comma, a date, or no real format.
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
  const sections = code.replace(/"[^"]*"|[\\_*][^]/g, "").split(";");
  const scaling: Scaling = {
    hasNegative: !!sections[1],
    conditions: sections.map((s) => /\[(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)\]/.exec(s)),
    hidden: sections.map((s) =>
      s
        .replace(/\[[^\]]*\]/g, "")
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

/**
 * A fraction as the percentage points Excel shows for it: 0.035 -> 3.5.
 *
 * Rounded to 15 significant digits because a double holds no more than that
 * exactly, and 0.035 * 100 is 3.5000000000000004, which would reach the JSON
 * box, the grid and the label as written.
 */
function percentPoints(fraction: number): number {
  return Number((fraction * 100).toPrecision(15));
}

/**
 * THE DAY A DATE LABEL'S DISPLAYED TEXT NAMES — does it agree with the day the
 * cell holds, as far as the number format shows it?
 *
 * The pane's date reader is month-first for a dashed date, so a Danish workbook
 * whose headers show "05-01-2026" (5 January) handed over that spelling and the
 * line chart read 1 May: dates out of order, the time axis abandoned or wrong.
 * The cell also holds the serial, which has no locale, so the serial is the
 * truth and the text only wins when it agrees.
 *
 * AGREES AT THE RESOLUTION THE FORMAT SHOWS, which is why this does not compare
 * whole days. "Jan-26" is what `mmm-yy` prints for 1 January and for 31 January
 * alike, and the reader takes it as the 1st; holding it to the day would turn
 * every month-end header (EOMONTH is how finance writes them) into
 * "2026-01-31" — the very thing keeping the displayed text exists to prevent.
 * So only the parts the format has a token for are compared: year, month and day
 * of the month. A format with no year ("mmmm") is not held to one.
 *
 * Text the reader does not read as a date at all ("Q1 2026", "2026", "Monday") is
 * the user's label and is kept — except when it is spelled like a numeric date, three
 * numbers round separators, which the reader refuses when it cannot tell day
 * from month ("05-01-2026"), or two round a slash ("01/26"), which it takes for a fraction. That the CELL is a date is already settled by its
 * format, so there the serial speaks.
 */
const NUMERIC_DAY =
  /^(?:\d{1,4}[-/. ]\d{1,2}[-/. ]\d{1,4}|\d{1,2}\/\d{1,2})(?:,?\s+\d{1,2}[:.]\d{2}(?:[:.]\d{2}(?:[.,]\d+)?)?(?:\s*[ap]\.?m\.?)?)?$/i;

function displayNamesTheDay(shown: string, iso: string, format: unknown): boolean {
  const day = parseDateToken(shown);
  if (day == null) return !NUMERIC_DAY.test(shown.trim());
  const [year, month, dayOfMonth] = iso.split("-").map(Number);
  const read = new Date(day * 86400000);
  const pattern = formatPattern(format).toLowerCase();
  if (/y/.test(pattern) && read.getUTCFullYear() !== year) return false;
  if (/m/.test(pattern) && read.getUTCMonth() + 1 !== month) return false;
  // `d` and `dd` are the day of the month; `ddd` and `dddd` are weekday names.
  if (/(?:^|[^d])d{1,2}(?!d)/.test(pattern) && read.getUTCDate() !== dayOfMonth) return false;
  return true;
}

/**
 * The date formats, among one row's or column's labels, whose shown text the pane would read as another day somewhere. All of
 * that row's or column's dates in such a format become ISO: in a day-first workbook only the days up to the 12th are misread,
 * and one axis went "12-01-2026", "2026-01-13" spelling by spelling.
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
    if (iso && !/^\s*#+\s*$/.test(shown) && !displayNamesTheDay(shown, iso, format)) misread.add(format);
  }
  return misread;
}

/** The time of day a date label shows after its day (" 10:30"), or nothing where its format shows none: hours of one day are different columns. */
function timeShown(serial: number, format: unknown): string {
  const pattern = formatPattern(format).toLowerCase();
  if (!/h/.test(pattern)) return "";
  // The time alone: a day near Excel's last one, counted from 1970, is past the year 9999 and is written longer.
  return new Date(serialMs(serial) % 86400000)
    .toISOString()
    .slice(10, /s/.test(pattern) ? 19 : 16)
    .replace("T", " ");
}

// Where the cap is defined and why: core/chart.ts. Re-exported because this reader and its tests have always named it here.
export { MAX_DATA_CELL_CHARS };

/**
 * ONE CELL AS THE TEXT THE DATASHEET READS.
 *
 * `values` hands back what a cell STORES and the sheet reads what a cell SHOWS,
 * and the number format is the only thing that bridges them:
 *
 *  - A LABEL (the first row and the first column, which `sheetToData` takes as
 *    categories and series names) is the text Excel displays. `Range.text` is
 *    the same string the clipboard carries, so pasting a range into the pane
 *    and generating from it give the same labels: "Jan-26" stays "Jan-26", a
 *    percent header stays "10%", a year stays "2024". The date conversion below
 *    used to run on these too and printed "2026-01-01" under every month. A
 *    label whose displayed text did not come back is read like any other cell.
 *    The one exception is a DATE label whose text the pane would read as a
 *    different day than the cell holds (`displayNamesTheDay`): there the ISO date
 *    of the serial is delivered instead, because a header that DISPLAYS as
 *    "05-01-2026" is 5 January in Danish Excel and 1 May to the date reader. A format that shows the hour keeps it.
 *    The other dates of that row or column in the same format follow it (`misreadDateFormats`), so one axis has one spelling.
 *    A number in a column too narrow to show it displays "####"; that is read from the cell's
 *    value like any other, not kept as a label.
 *  - A DATE becomes an ISO string, not its serial number, so a Gantt built from
 *    a real schedule column draws a calendar instead of a numeric axis (nothing
 *    downstream can tell 46027 from a revenue figure). A number that is no
 *    calendar day at all (`excelSerialToISO` answers "") stays the number it is,
 *    except one before the first day (0, a negative), which is a gap.
 *  - A PERCENT is multiplied back up, because Excel stores 3.5% as 0.035 and
 *    the pane's own paste reads the displayed "3.5%" as 3.5 and stores a share
 *    as 35, never 0.35. `numberFormat.suffix` only APPENDS a "%", so a chart
 *    fed 0.035 printed "0.035%", a hundredth of what the sheet showed.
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
  // A cell too narrow for its number SHOWS a run of hashes, and Office.js hands that back as the
  // text. It is the column's width talking, not the user's label, so the cell is read from what
  // it holds, the way a value cell is (an ISO day for a date, the number otherwise).
  const tooNarrow = typeof shown === "string" && /^\s*#+\s*$/.test(shown) && typeof value === "number";
  if (how.label && typeof shown === "string" && !tooNarrow) {
    if (!date) return shown;
    const iso = excelSerialToISO(value, how.date1904);
    return iso && (how.misread?.has(format) || !displayNamesTheDay(shown, iso, format))
      ? iso + timeShown(value, format)
      : shown;
  }
  if (typeof value === "number" && Number.isFinite(value)) {
    if (date) {
      const iso = excelSerialToISO(value, how.date1904);
      if (iso) return how.label ? iso + timeShown(value, format) : iso;
      // Before the first day (0 from `=IF(done, date, 0)`, a negative) is no day,
      // and a date column's "no date" is a gap rather than the number 0, which
      // would be read as an ordinary quantity beside the ISO dates around it.
      return precedesFirstDay(value, how.date1904) ? "" : String(value);
    }
    if (isPercentFormat(format)) return String(percentPoints(value));
  }
  // Too long to be a number, a date or a percent: a gap, and never walked (`MAX_DATA_CELL_CHARS`). Before the
  // formula test below, whose apostrophe would make a long text longer still.
  if (typeof value === "string" && !how.label && value.length > MAX_DATA_CELL_CHARS) return "";
  // A TEXT cell that starts with "=" is text (typed as '=1+1), and the datasheet reader
  // takes any cell that does for a formula and evaluates it. It has no escape of its
  // own, so the bridge hands over a cell that cannot be mistaken: an apostrophe in
  // front, which is how Excel itself writes "text, not a formula", and which reads
  // as text (a gap) rather than blank, so a row of such cells is still a series.
  // Labels are never evaluated, so theirs stay as they are.
  if (typeof value === "string" && !how.label && /^\s*=/.test(value)) return "'" + value;
  return String(value);
}

/**
 * TEXT-TYPED EUROPEAN NUMBERS, READ THE WAY A PASTE READS THEM.
 *
 * A cell holding the text "1.234,5" or "12,5" (a CSV opened as text, a column
 * formatted as Text) arrives as a string and the datasheet reader refused it, so
 * the chart drew a gap where a paste of the same cells draws the number. The vote
 * is the datasheet's own (`looksEuropean`), taken over the DATA block, and the
 * conversion is its `fromEuropeanNumber`.
 *
 * ONLY TEXT CELLS VOTE AND ARE CONVERTED. A real number carries no locale: it
 * arrives as 987.5 whatever the user's separators are, and counting that as
 * American evidence would veto the text cells beside it. Labels (the first row
 * and column) are excluded, as in `pasteGrid`. `cells` is what `cellText` made of
 * `values`, cell for cell, so it is called before any edge is trimmed.
 */
export function readEuropeanText(values: unknown[][], cells: string[][]): string[][] {
  const isText = (r: number, c: number) => r > 0 && c > 0 && typeof values[r]?.[c] === "string";
  const votes = cells.map((row, r) => row.map((cell, c) => (isText(r, c) ? cell : "")));
  if (!looksEuropean(votes)) return cells;
  return cells.map((row, r) => row.map((cell, c) => (isText(r, c) ? fromEuropeanNumber(cell) : cell)));
}

/**
 * THE SELECTION, LESS THE ROWS AND COLUMNS THAT ARE NOT IN THE CHART.
 *
 * `keepRow` and `keepCol` say which survive. A hidden or filtered-out row is
 * still a row of `values`: Excel's Insert Chart leaves it out by default, the
 * clipboard skips filtered rows, and the bridge used to put every one back.
 */
export function keepVisible<T>(grid: T[][], keepRow: boolean[], keepCol: boolean[]): T[][] {
  return grid.filter((_, r) => keepRow[r]).map((row) => row.filter((_, c) => keepCol[c]));
}

/**
 * HOW MANY LEADING ROWS AND COLUMNS OF THE SELECTION ARE BLANK.
 *
 * Asked of the RAW values, before `cellText`, because `cellText` decides what a label is from
 * the position of a cell (the first row and the first column). A selection that begins with a
 * blank row or column puts the real header in row or column 2, and reading positions off the
 * untrimmed grid made that header an ordinary cell: no displayed text, a date turned to ISO, a
 * percent multiplied. So the leading edge is cut from `values`, `numberFormat` and `text`
 * alike, and every position below it is the trimmed grid's.
 *
 * A blank column directly in front of a column of numbers WITH A HEADER is the series-name column
 * of a table whose rows are unnamed, so one such column is kept. With a blank header cell above
 * the numbers they are row labels and the blank column is padding. Leading blank ROWS are always
 * cut: a row has no name-row counterpart in the sheet-to-data reading, so there is no symmetric rule.
 *
 * "Blank" is what `sheetToData` calls blank: nothing but whitespace. A selection with nothing
 * in it at all is all rows, which the caller turns into its own "nothing to chart".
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
  // A blank run is the (empty) series-name column of an unnamed table, not padding, only when the
  // column after it is a DATA column: numbers under it AND a header above it ("Q1"). Cutting it
  // would make that data column the name column and swallow it, so one blank column is kept.
  // Numbers under a BLANK header cell are row labels (years, date serials) with an empty corner
  // cell: the column after the run is the name column and the whole run is padding.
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
 * THE GRID WITHOUT ITS TRAILING BLANK ROWS AND COLUMNS.
 *
 * A selection is a rectangle and the data in it is not always. A trailing blank
 * ROW is already harmless — `sheetToData` reads it as a stack separator with
 * nothing after it — but it still stamps `stack: 0` on every series. A trailing
 * blank COLUMN is a category with an empty label and nothing in it, and
 * `A1:Z20` around a 3 x 4 table drew 25 categories, the three real ones
 * squeezed into the left tenth of the plot. A blank column in the MIDDLE is the
 * user's own gap and is left alone, as is a column with a header and no values.
 *
 * "Blank" is what `sheetToData` calls blank: nothing but whitespace.
 *
 * The LEADING blanks are cut earlier, off the raw values (`leadingBlank`), because which cell is a
 * label depends on where the grid starts.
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
