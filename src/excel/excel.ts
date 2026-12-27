/**
 * Excel companion pane: turns the selected range into an SSF chart JSON
 * config (same datasheet convention: row 1 = categories, column A = series).
 * Users paste it into SSF Charts' Automation box in PowerPoint and re-run
 * whenever the data changes — the feasible substitute for live data links.
 */
import type { ChartConfig, ChartKind } from "../core/types";
import {
  sheetToData,
  TEXT_CELLS_MANY,
  TEXT_CELLS_ONE,
  transposeSheet,
  type SheetReadReport,
} from "../taskpane/sheet-model";
import { guardHeldKeys } from "../taskpane/held-key";
import { CHART_KINDS } from "../core/samples";
import { clipDeckText } from "../core/deck-text";
import { DEFAULT_SIZE, MAX_CATEGORIES, MAX_SERIES, capText } from "../core/chart";
import {
  cellText,
  dropLeading,
  isPercentFormat,
  keepVisible,
  leadingBlank,
  misreadDateFormats,
  readEuropeanText,
  thousandsHidden,
  trimBlankEdges,
} from "./cell-text";
import { isDate1904, isDateFormat, isTimeFormat } from "./serial-dates";
import {
  BLANK,
  anyColumnVisibleBefore,
  leadEdge,
  readSized,
  readUnsized,
  type Grids,
  type Reading,
} from "./selection-window";

/* global Excel, Office */

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

/**
 * The selected range as the bridge reads it: what the cells hold, what they
 * show, and what the workbook says about how to read them. Hidden and filtered
 * rows and columns are already gone from every grid.
 */
interface SelectedRange {
  values: unknown[][];
  numberFormat?: unknown[][];
  text?: unknown[][];
  address: string;
  date1904: boolean;
  /** How many rows and columns of the selection were left out for being hidden. */
  hiddenRows: number;
  hiddenCols: number;
  /** False where the host cannot say which are hidden, so none were left out. */
  hiddenKnown: boolean;
  /**
   * Set when only the top-left corner of a larger selection was read: the size of what was there
   * (the selection's, or for whole columns and rows the data's used range), and what was read.
   */
  clip?: { rows: number; cols: number; readRows: number; readCols: number; used?: boolean };
  /** True when the hidden or blank cells ahead of the data stopped the reading short of what a chart holds. */
  stopped?: boolean;
  /** True when the used range says cells lie past the window that was read (see `Reading.past`). */
  past?: boolean;
  /** The selection's own size (its used range for whole columns or rows), whatever of it was read. */
  span?: { rows: number; cols: number };
  /** The selection's first row, or first column, was hidden: the first VISIBLE one became the labels, or the names. */
  firstRowHidden?: boolean;
  firstColHidden?: boolean;
}

/**
 * The leading blank rows and columns go first, so the header is row 1 and the series names are
 * column A by the time `cellText` decides what is a label.
 */
function withoutLeadingBlanks(selected: SelectedRange): SelectedRange {
  const edge = leadingBlank(selected.values);
  return {
    ...selected,
    values: dropLeading(selected.values, edge) ?? [],
    numberFormat: dropLeading(selected.numberFormat, edge),
    text: dropLeading(selected.text, edge),
  };
}

/** A number a header row can plausibly hold: a year (2023), a date or a time of day. Anything else is a quantity. */
function isPlausibleHeaderNumber(v: number, format: unknown): boolean {
  return isDateFormat(format) || isTimeFormat(format) || (Number.isInteger(v) && v >= 1900 && v <= 2100);
}

/**
 * A row of plain numbers shown as percent (10%, 20%, 30%) is a header more often than it is data: the steps of a sensitivity
 * table, a discount rate across the top. It is data when the percents are shares of one whole (they add up to 100%), which is
 * how a share table is laid out, so that row still gets the sentence. Not every cell percent-formatted: not this rule's business.
 */
function percentStepsLookLikeHeaders(filled: { v: unknown; format: unknown }[]): boolean {
  if (!filled.every((c) => typeof c.v === "number" && isPercentFormat(c.format))) return false;
  const sum = filled.reduce((s, c) => s + (c.v as number), 0);
  return filled.length < 2 || Math.abs(sum - 1) > 0.01;
}

/**
 * SAY SO WHEN THE SELECTION HAS NO HEADER ROW. The first row becomes the category labels and the first column the
 * series names whatever they hold (the manual says so), so a selection of data rows (Nord 1 2 / Syd 3 4) charts with
 * its first row eaten as labels and nothing said. It is said when every cell of the label row past its corner is a
 * number a header would not hold (years and dates are headers), and the sentence names the row that was used.
 * Empty when the row looks like a header, which is every ordinary selection.
 */
function headerlessSentence(selected: SelectedRange, transpose: boolean, names = false, alsoHeader = false): string {
  const sel = withoutLeadingBlanks(selected);
  // The header row (the labels) is the first row; the names column (the series names) is the first column. Transposed, they swap.
  const byRow = names === transpose;
  const lead = byRow ? (sel.values[0] ?? []) : sel.values.map((row) => row[0]);
  const leadFormat = byRow ? sel.numberFormat?.[0] : sel.numberFormat?.map((row) => row[0]);
  const leadText = byRow ? sel.text?.[0] : sel.text?.map((row) => row[0]);
  const data = lead.map((v, i) => ({ v, format: leadFormat?.[i], text: leadText?.[i] })).slice(1);
  const filled = data.filter((c) => c.v != null && String(c.v).trim() !== "");
  const quantities =
    filled.length > 0 &&
    filled.every((c) => typeof c.v === "number" && Number.isFinite(c.v) && !isPlausibleHeaderNumber(c.v, c.format));
  if (!quantities || percentStepsLookLikeHeaders(filled)) return "";
  // The corner is neither a label nor a name, so the list starts after it; blank cells are not listed. Each is shown as the chart shows it.
  const shown = filled
    .slice(0, 6)
    // A cell holds up to 32,767 characters and the note is read out whole: each shown value is cut as other people's text is.
    .map((c) => clipDeckText(cellText(c.v, c.format, c.text, { label: true, date1904: sel.date1904 })))
    .join(", ");
  const which = `${shown}${filled.length > 6 ? ", …" : ""}`;
  const hidden = byRow ? selected.firstRowHidden : selected.firstColHidden;
  const what = names ? (transpose ? "row" : "column") : transpose ? "column" : "row";
  if (names && alsoHeader)
    return ` The first ${what} (${which}) holds quantities too${hidden ? `, and the ${what} you selected first is hidden` : ""}: if it holds data, ${hidden ? "unhide" : "select"} the names ${what}${hidden ? "" : " too"}.`;
  if (names)
    return ` The selection has no names ${what}: its first ${what} (${which}) was used as the series names${hidden ? `, and the ${what} you selected first is hidden` : ""}. If that ${what} holds data, ${hidden ? "unhide" : "select"} the names ${what}${hidden ? "" : " too"}.`;
  const use = transpose
    ? `its first column (${which}) was used as the category labels and its first row as the series names`
    : `its first row (${which}) was used as the category labels and its first column as the series names`;
  return hidden
    ? ` The selection has no header ${what} that can be seen: the one you selected first is hidden, so ${use}. If that ${what} holds data, unhide the header ${what}.`
    : ` The selection has no header ${what}: ${use}. If that ${what} holds data, select the header ${what} too.`;
}

/** The no-header and no-names sentences; where both are said, the second does not repeat what the first says was used. */
function headerNote(sel: SelectedRange, transpose: boolean): string {
  const header = headerlessSentence(sel, transpose);
  return header + headerlessSentence(sel, transpose, true, header !== "");
}

/**
 * What the note says about data cells shown in thousands or millions (`#,##0,`): the chart gets the number the cell holds,
 * not the one it shows, so its labels read a thousand times larger than the sheet. The owner's decision (2026-12-24) is to
 * keep the full number and say so. Labels are not counted: they come through as shown.
 */
function scaledCellsSentence(selected: SelectedRange): string {
  const sel = withoutLeadingBlanks(selected);
  const scales = sel.values.flatMap((row, r) =>
    r === 0 ? [] : row.map((v, c) => (c === 0 ? 0 : thousandsHidden(v, sel.numberFormat?.[r]?.[c]))).filter(Boolean),
  );
  if (!scales.length) return "";
  const same = scales.every((s) => s === scales[0]) ? scales[0] : 0;
  const unit = same === 1 ? "in thousands" : same === 2 ? "in millions" : "in thousands, millions or larger units";
  return scales.length === 1
    ? ` 1 data cell is shown ${unit} in Excel; the chart uses its full number.`
    : ` ${scales.length} data cells are shown ${unit} in Excel; the chart uses their full numbers.`;
}

function rangeToConfig(
  selected: SelectedRange,
  kind: ChartKind,
  title: string,
  transpose: boolean,
  report?: SheetReadReport,
): ChartConfig {
  const sel = withoutLeadingBlanks(selected);
  // Each cell's text is decided in `cellText` (dates, percents, labels); what
  // is left to settle here is the shape. A selection larger than its data
  // leaves blank edges that would become empty categories, so they are trimmed.
  const labelAt = (r: number, c: number) => ({
    value: sel.values[r]?.[c],
    format: sel.numberFormat?.[r]?.[c],
    shown: sel.text?.[r]?.[c],
  });
  const headRow = misreadDateFormats(
    (sel.values[0] ?? []).slice(1).map((_, c) => labelAt(0, c + 1)),
    sel.date1904,
  );
  const headColumn = misreadDateFormats(
    sel.values.slice(1).map((_, r) => labelAt(r + 1, 0)),
    sel.date1904,
  );
  const cells = trimBlankEdges(
    readEuropeanText(
      sel.values,
      sel.values.map((row, r) =>
        row.map((v, c) => {
          const label = r === 0 || c === 0;
          const misread = r === 0 ? headRow : headColumn;
          const text = cellText(v, sel.numberFormat?.[r]?.[c], sel.text?.[r]?.[c], {
            label,
            date1904: sel.date1904,
            misread,
          });
          // A label is held to what the engine keeps of one: =REPT("x",32767) is a legal cell, and 500
          // of them are 16 MB of JSON the pane would hand over only to have the engine cut them.
          return label ? capText(text) : text;
        }),
      ),
    ),
  );
  // The datasheet convention is row 1 = categories, column A = series. A user
  // whose sheet is laid out the other way (series across the top) would silently
  // get a transposed chart — the transpose toggle swaps axes before parsing.
  const sheet = transpose ? transposeSheet({ cells }) : { cells };
  const totals = new Set<number>();
  const data = sheetToData(sheet, kind === "waterfall" ? totals : undefined, report);
  // A single cell, a blank range, a header row on its own: a config with no categories or no
  // series is not a chart, and "Generated" over it sent an empty one to the clipboard.
  if (!data.categories.length || !data.series.length) {
    // The used range holds cells past the window that was read, and the part read held no chart: that is
    // not "nothing to chart", it is a window that ended before the data did (a stray cell far above a
    // table makes the window start there and stop a chart's size below it).
    //
    // Only where reading more could have produced a chart. A chart needs a header row of categories AND a
    // series below it, so a selection one column wide (one row wide, transposed) has no series however far it
    // reads: the answer for that one is the plain "nothing to chart" below. Both axes, in either orientation: a
    // selection one ROW wide has no series below its header either, transposed or not (transposing swaps which
    // axis holds them, and a chart needs two of each).
    const chartable = !sel.span || (sel.span.rows >= 2 && sel.span.cols >= 2);
    if (sel.past && chartable) {
      throw new Error(
        `Stopped reading early: what was read of ${sel.address} holds nothing to chart, and there are more cells past it than were read in one go. Select just the cells that hold the data.`,
      );
    }
    throw new Error(
      `There is nothing to chart in ${sel.address} — select a header row (the categories) with at least one row of numbers under it.`,
    );
  }
  // Name a row whose column-A cell was blank. `sheetToData` used to do this and
  // no longer does — an invented name is wrong where its answer is written back
  // into a chart the user already authored (see the note at that call) and right
  // here, where the input is an arbitrary spreadsheet selection and a nameless
  // row is a gap in the user's sheet rather than a decision they made.
  data.series.forEach((s, i) => {
    if (!s.name) s.name = `Series ${i + 1}`;
  });
  return {
    kind,
    data,
    ...DEFAULT_SIZE,
    title: title ? capText(title) : undefined,
    waterfall: kind === "waterfall" ? { totalIndices: [...totals] } : undefined,
  };
}

/**
 * READ THE SELECTION, and everything the host can say about how to read it.
 *
 * `numberFormat` is what separates a date from a quantity and a percent from a
 * fraction, which Excel's `values` cannot; `text` is what the cell shows.
 *
 * WHAT NEEDS EXCELAPI 1.2 IS ASKED ABOUT, NOT REQUIRED: whether a row or column
 * is hidden, the workbook's date system, and the values-only argument of
 * `getUsedRange`. Each makes a result right without being what the pane is
 * for, and the manifest's floor stays at 1.1 (see `manifest-excel.xml` on why
 * that number cannot be hedged). A host that lacks them gets the older reading
 * and, where that can show, says so in the note rather than in silence.
 */
async function readSelection(context: Excel.RequestContext, transpose: boolean): Promise<SelectedRange> {
  const modern = !!Office.context.requirements?.isSetSupported("ExcelApi", "1.2");
  let range = context.workbook.getSelectedRange();
  // The size and address first, and only those: the cells of a selection are not asked for until
  // the selection has been cut to what a chart can hold (see `cutWindow`).
  range.load("address,rowCount,columnCount,columnIndex,rowIndex");
  // DATE(2000,1,1) is the one thing that comes out differently on the 1904 date
  // system, and it rides the sync that was already happening.
  const jan2000 = modern ? context.workbook.functions.date(2000, 1, 1) : undefined;
  jan2000?.load("value");
  await context.sync();

  let address = range.address;
  let size = sizeOf(range, address);
  let usedRange = false;
  // Set when the used range of a whole-column selection starts right of the selection's own first column (see `leadColumn`).
  let leadColumn = false;
  const selected = range;
  /**
   * A WHOLE COLUMN OR ROW HAS NO CELL DATA TO READ, AND ITS TOP-LEFT IS NOT WHERE THE DATA IS.
   * Microsoft's unbounded-range rule: `values`, `numberFormat` and `text` come back null, so
   * selecting A:D by its column headers — the natural way to say "all of this" — died on `null.map`.
   * The used range inside it is bounded and holds the data, so it is asked for FIRST and everything
   * below (the window, the note's sizes) is that range's. Cutting the 1,048,576 rows to the first
   * 257 before looking sent a table starting at row 300 away empty.
   */
  if (size && (size.rows >= SHEET_ROWS || size.cols >= SHEET_COLS)) {
    range = await usedWithin(context, range, modern, address);
    address = range.address;
    size = sizeOf(range, address);
    usedRange = true;
    leadColumn = await leadColumnOf(context, selected, range, modern);
  }
  const rowNeed = (transpose ? MAX_CATEGORIES : MAX_SERIES) + 1;
  const colNeed = (transpose ? MAX_SERIES : MAX_CATEGORIES) + 1;
  let reading: Reading | null;
  while (
    !(reading = size
      ? await readSized(context, range, size, modern, rowNeed, colNeed)
      : await readUnsized(context, range, modern))
  ) {
    // A host that reports no size cannot say a selection is unbounded: null values say it.
    if (usedRange) throw new Error(`The cells of ${address} could not be read.`);
    range = await usedWithin(context, range, modern, address);
    address = range.address;
    size = sizeOf(range, address);
    usedRange = true;
    leadColumn = await leadColumnOf(context, selected, range, modern);
  }
  const grids = reading.grids;
  let cut = size ? cutWindow(grids, rowNeed, colNeed) : grids;
  // The blank column `withLead` puts in front counts toward what a chart holds only where `leadingBlank` keeps it (the series-name
  // column of an unnamed table); where it is dropped as padding, the block keeps its whole budget.
  if (size && leadColumn) {
    const shown = withLead(shownGrid(cut, cut.values as unknown[][], BLANK.values), true, BLANK.values) ?? [];
    if (leadingBlank(shown).cols === 0) cut = cutWindow(grids, rowNeed, colNeed - 1);
  }
  const readRows = cut.keepRow.length;
  const readCols = cut.keepCol.length;
  let clip =
    size && (readRows < size.rows || readCols < size.cols)
      ? { rows: size.rows, cols: size.cols, readRows, readCols, used: usedRange }
      : undefined;
  // "Read only the first 257 of 900 rows" is for data that was left out. The rest of a selection can be blank, and then it was all read.
  if (clip && !usedRange && !reading.past && !reading.stopped && !(await dataBeyond(context, selected, clip, modern)))
    clip = undefined;

  // What is visible of the window, less the blank rows before the data and with one blank column
  // standing for the blank columns before it (see `leadEdge`): the cells before them were not built.
  const [rows, cols] = [cut.keepRow.filter(Boolean).length, cut.keepCol.filter(Boolean).length];
  if ((!rows || !cols) && reading.stopped) {
    // The scan gave up before it reached a visible cell: that says nothing about the cells it never looked at.
    throw new Error(
      `Stopped reading early: no visible cell was found in the first rows and columns of ${address}, and the hidden ones that follow were too many to read in one go. Select just the cells that hold the data.`,
    );
  }
  if (!rows || !cols) {
    throw new Error(`Every row or column in ${address} is hidden or filtered out, so there is nothing to chart.`);
  }
  const kept = shownGrid(cut, cut.values as unknown[][], BLANK.values) as unknown[][];
  if (reading.stopped && leadingBlank(kept).rows === kept.length) {
    throw new Error(
      `Stopped reading early: the ${counted(rows, "row", "rows")} by ${counted(cols, "column", "columns")} read from ${address} ${rows * cols === 1 ? "is" : "are"} blank and the hidden or blank cells that follow were too many to read in one go. Select just the cells that hold the data.`,
    );
  }
  return {
    values: withLead(kept, leadColumn, BLANK.values) as unknown[][],
    numberFormat: withLead(shownGrid(cut, cut.numberFormat, BLANK.numberFormat), leadColumn, BLANK.numberFormat),
    text: withLead(shownGrid(cut, cut.text, BLANK.text), leadColumn, BLANK.text),
    address,
    date1904: isDate1904(jan2000?.value),
    hiddenRows: cut.keepRow.filter((k) => !k).length,
    hiddenCols: cut.keepCol.filter((k) => !k).length,
    hiddenKnown: modern,
    firstRowHidden: cut.keepRow[0] === false,
    firstColHidden: cut.keepCol[0] === false,
    clip,
    stopped: reading.stopped,
    past: reading.past,
    span: size ? { rows: size.rows, cols: size.cols } : { rows: readRows, cols: readCols },
  };
}

/**
 * WHOLE COLUMNS READ AS THE RECTANGLE OVER THE SAME CELLS. A used range starts at its first value, so A:D over a table in B:D lost
 * the blank column A that A1:D4 keeps (the series-name column of a table whose rows are unnamed), and the first data column became
 * the names without a word. One visible column before the used range stands for however many there are, as in `leadEdge`.
 */
async function leadColumnOf(
  context: Excel.RequestContext,
  selected: Excel.Range,
  used: Excel.Range,
  modern: boolean,
): Promise<boolean> {
  const skipped = used.columnIndex - selected.columnIndex;
  return (
    Number.isSafeInteger(skipped) && skipped > 0 && (await anyColumnVisibleBefore(context, selected, skipped, modern))
  );
}

/** Whether the selection holds a value past the rows and columns that were read (its used range reaches further). */
async function dataBeyond(
  context: Excel.RequestContext,
  selected: Excel.Range,
  read: { readRows: number; readCols: number },
  modern: boolean,
): Promise<boolean> {
  // A question the sentence can do without: whatever goes wrong, the sentence stays, as it always did.
  try {
    const used = modern ? selected.getUsedRange(true) : selected.getUsedRange();
    used.load("rowIndex,rowCount,columnIndex,columnCount");
    await context.sync();
    return pastWindow(used, selected, read);
  } catch (err) {
    return (err as { code?: string } | null)?.code !== "ItemNotFound";
  }
}

function pastWindow(used: Excel.Range, selected: Excel.Range, read: { readRows: number; readCols: number }): boolean {
  const endRow = used.rowIndex + used.rowCount - selected.rowIndex;
  const endCol = used.columnIndex + used.columnCount - selected.columnIndex;
  // A host that does not say where the used range lies cannot clear the sentence: it stays.
  return !(Number.isFinite(endRow) && Number.isFinite(endCol)) || endRow > read.readRows || endCol > read.readCols;
}

/** `grid` with one blank column in front when `lead`. */
function withLead<T>(grid: T[][] | undefined, lead: boolean, blank: T): T[][] | undefined {
  return lead && grid ? grid.map((row) => [blank, ...row]) : grid;
}

/** The visible cells of the held grid, with a blank column in front when visible columns lie before it. */
function shownGrid(g: Grids, grid: unknown[][] | undefined, blank: unknown): unknown[][] | undefined {
  const held = grid && keepVisible(grid, g.keepRow.slice(g.ro), g.keepCol.slice(g.co));
  return held && g.keepCol.slice(0, g.co).some(Boolean) ? held.map((row) => [blank, ...row]) : held;
}

/** A sheet's rows and columns: a selection of whole columns or whole rows reaches them. */
const SHEET_ROWS = 1048576;
const SHEET_COLS = 16384;
/**
 * The loaded size of a range, or nothing from a host that does not report it.
 *
 * A size that IS reported must be a count of rows and columns: a whole number a script can hold exactly. `typeof NaN` is "number", and
 * the window scan (`reachBoth`, `scanSpans`) ends when it has looked at `size` rows, which is never true of NaN, so a host that
 * answered `rowCount: NaN` kept the pane asking for ever. Anything else is refused with a note that says what Excel said.
 */
function sizeOf(range: Excel.Range, address: string): { rows: number; cols: number } | undefined {
  const rows = range.rowCount;
  const cols = range.columnCount;
  if (typeof rows !== "number" || typeof cols !== "number") return undefined;
  if (!Number.isSafeInteger(rows) || !Number.isSafeInteger(cols) || rows < 0 || cols < 0)
    throw new Error(
      `Excel reported a size for ${address} that is not a number of rows and columns (${rows} rows by ${cols} columns), so it cannot be read — select the cells again.`,
    );
  return { rows, cols };
}

/**
 * The used range inside `range`, size and address loaded. `getUsedRange` throws ItemNotFound when
 * nothing in the selection has a value.
 */
async function usedWithin(
  context: Excel.RequestContext,
  range: Excel.Range,
  modern: boolean,
  asked: string,
): Promise<Excel.Range> {
  const used = modern ? range.getUsedRange(true) : range.getUsedRange();
  used.load("address,rowCount,columnCount,columnIndex");
  let empty = false;
  try {
    await context.sync();
  } catch (err) {
    if ((err as { code?: string } | null)?.code !== "ItemNotFound") throw err;
    empty = true;
  }
  if (empty) throw new Error(`There is nothing in ${asked} to chart — select the cells that hold the data.`);
  return used;
}

/** How many leading entries of `keep` cover `n` visible ones (all of them when there are fewer). */
function span(keep: boolean[], n: number): number {
  let seen = 0;
  for (let i = 0; i < keep.length; i++) if (keep[i] && ++seen === n) return i + 1;
  return keep.length;
}

/**
 * CUT A WINDOW TO WHAT A CHART HOLDS, counted in visible cells after the blank leading edge. The
 * widening in `readSelection` can overshoot, and the rest must not reach the engine or the note.
 */
function cutWindow(g: Grids, rowNeed: number, colNeed: number): Grids {
  const edge = leadEdge(g.values ?? [], g.keepRow, g.keepCol, g.ro, g.co);
  const rows = span(g.keepRow, rowNeed + edge.rows);
  const cols = span(g.keepCol, colNeed + edge.cols);
  const cutGrid = (grid?: unknown[][]) =>
    grid?.slice(0, Math.max(0, rows - g.ro)).map((row) => row.slice(0, Math.max(0, cols - g.co)));
  return {
    values: cutGrid(g.values ?? []) ?? [],
    numberFormat: cutGrid(g.numberFormat),
    text: cutGrid(g.text),
    ro: g.ro,
    co: g.co,
    keepRow: g.keepRow.slice(0, rows),
    keepCol: g.keepCol.slice(0, cols),
  };
}

/** "1 row", "5 rows": a count with its noun, singular for exactly 1. */
function counted(n: number, one: string, many: string): string {
  return `${n} ${n === 1 ? one : many}`;
}

/**
 * What the note says about data cells that hold no number (text such as "n/a" or "tbd", an error such as #N/A, TRUE/FALSE): they are gaps in the chart, as the manual
 * says, and a sheet with a few of them looked complete. Said only when there are some.
 */
function textCellsSentence(n: number): string {
  if (!n) return "";
  return ` ${n === 1 ? TEXT_CELLS_ONE : TEXT_CELLS_MANY.replace("{n}", String(n))}`;
}

/** What the note says about the rows and columns the selection did not bring in. */
function leftOut(sel: SelectedRange): string {
  if (!sel.hiddenKnown)
    return " (this Excel cannot report hidden rows or columns, so any in the selection are included)";
  const count = (n: number, what: string) => (n ? `${n} ${what}${n === 1 ? "" : "s"}` : "");
  const parts = [count(sel.hiddenRows, "hidden or filtered-out row"), count(sel.hiddenCols, "hidden column")];
  const named = parts.filter(Boolean).join(" and ");
  return named ? ` (left out: ${named})` : "";
}

/**
 * What the note says when the table is bigger than a chart holds. The config carries all of it and the
 * pane keeps the first 256 series and 4096 categories, as it always did, but the rest went without a word.
 */
function overLimits(data: ChartConfig["data"], clip?: SelectedRange["clip"], stopped?: boolean): string {
  // Not the chart's limits: the window ran out first, so say what it did read and why it stopped.
  if (stopped) {
    return ` Stopped reading early: there are too many hidden, filtered-out or blank cells ahead of the data to read in one go, so only ${data.series.length} series and ${counted(data.categories.length, "category", "categories")} were read. Select just the cells that hold the data.`;
  }
  // Only the top-left corner was read (see `cutWindow`), so `data` is already within the limits and its
  // own size would say nothing about the selection: report the selection's.
  if (clip) {
    // Only the axis that was cut: "the first 5 of 5 columns" says nothing was left out of them.
    const cut = [
      clip.readRows < clip.rows && `${clip.readRows} of ${counted(clip.rows, "row", "rows")}`,
      clip.readCols < clip.cols && `${clip.readCols} of ${counted(clip.cols, "column", "columns")}`,
    ].filter(Boolean);
    return ` Read only the first ${cut.join(" and the first ")} ${clip.used ? "of the data in the selection" : "of the selection"}; a chart holds at most ${MAX_SERIES} series and ${MAX_CATEGORIES} categories (the first row and column are the labels).`;
  }
  const S = data.series.length;
  const C = data.categories.length;
  if (S <= MAX_SERIES && C <= MAX_CATEGORIES) return "";
  return ` Used the first ${Math.min(S, MAX_SERIES)} series and ${counted(Math.min(C, MAX_CATEGORIES), "category", "categories")} of ${S} × ${C}; a chart holds at most ${MAX_SERIES} series and ${MAX_CATEGORIES} categories.`;
}

/**
 * The note for a Generate that threw.
 *
 * Excel's own message, after "Failed: ", except for one error it documents: `InvalidSelection`, the code
 * `getSelectedRange()` answers with when several separate ranges are selected (Ctrl-click). Its message, "The current
 * selection is invalid for this operation", says nothing a person can act on, so the note says what Generate needs and
 * how to get there, and keeps Excel's words after it. The code, not the message: the message is translated with Excel.
 */
function failedNote(err: unknown): string {
  const message = err instanceof Error ? err.message : String(err);
  if ((err as { code?: unknown } | null)?.code !== "InvalidSelection") return `Failed: ${message}`;
  return (
    "Failed: Generate needs one block of cells, and the selection is several separate ranges. " +
    "Hide the columns or rows between them, or copy the ranges side by side into one block, " +
    `then select that block and press Generate again.${message ? ` (Excel says: ${message})` : ""}`
  );
}

/** The number of the latest Generate: two presses overlap, and only the newer one may write the output, the note or a failure. */
let latestRun = 0;
let generating = false;

async function generate() {
  const note = $("note");
  const run = ++latestRun;
  generating = true;
  // Cleared first, so a failure below cannot leave the previous chart's JSON under a "Failed"
  // note for Copy to hand on.
  ($("output") as HTMLTextAreaElement).value = "";
  note.textContent = "Reading the selection…";
  try {
    await Excel.run(async (context) => {
      const transpose = ($("transpose") as HTMLInputElement | null)?.checked ?? false;
      const sel = await readSelection(context, transpose);
      if (run !== latestRun) return;
      const report: SheetReadReport = { textCells: 0 };
      const cfg = rangeToConfig(
        sel,
        ($("kind") as HTMLSelectElement).value as ChartKind,
        ($("title") as HTMLInputElement).value,
        transpose,
        report,
      );
      ($("output") as HTMLTextAreaElement).value = JSON.stringify(cfg, null, 2);
      note.textContent = `Generated from ${sel.address}${leftOut(sel)}.${textCellsSentence(report.textCells)}${scaledCellsSentence(sel)}${overLimits(cfg.data, sel.clip, sel.stopped)}${headerNote(sel, transpose)} Paste into SSF Charts → Automation → Import.`;
    });
  } catch (err) {
    if (run === latestRun) note.textContent = failedNote(err);
  } finally {
    if (run === latestRun) generating = false;
  }
}

/**
 * The kinds this page offers, in the order it offers them. The ids are what Generate writes into the config;
 * the words on screen are the pane's own labels from `CHART_KINDS` ("100%", not "stacked100"). Offering more
 * kinds is a product decision, so the list stays explicit instead of being all of `CHART_KINDS`.
 */
const EXCEL_KINDS: readonly ChartKind[] = [
  "stacked",
  "clustered",
  "stacked100",
  "waterfall",
  "mekko",
  "line",
  "area",
  "combo",
  "pie",
  "gantt",
];

/** Fills an empty chart-type select; one that already has options is left as it is. */
function fillKinds(select: HTMLSelectElement | null) {
  if (!select || select.options.length) return;
  for (const id of EXCEL_KINDS) {
    const option = document.createElement("option");
    option.value = id;
    option.textContent = CHART_KINDS.find((k) => k.kind === id)?.label ?? id;
    select.append(option);
  }
}

function wire() {
  guardHeldKeys();
  fillKinds(document.getElementById("kind") as HTMLSelectElement | null);
  const inExcel = typeof Excel !== "undefined" && !!Office.context?.host;
  ($("generate") as HTMLButtonElement).disabled = !inExcel;
  if (!inExcel) {
    $("note").textContent = "Not running inside Excel — sideload manifest-excel.xml to use the data bridge.";
  }
  $("generate").addEventListener("click", () => void generate());
  // The text was made with the earlier settings: left in, Copy handed over a chart of the type that is no longer chosen.
  for (const id of ["kind", "title", "transpose"])
    document.getElementById(id)?.addEventListener("change", () => {
      const out = $("output") as HTMLTextAreaElement;
      if (!out.value && !generating) return;
      latestRun++; // a Generate still reading was started with the earlier settings
      generating = false;
      out.value = "";
      $("note").textContent = "The settings changed. Press Generate again.";
    });
  $("copy").addEventListener("click", () => {
    const out = ($("output") as HTMLTextAreaElement).value;
    // The note says the selection is being read, which is why there is nothing to copy yet.
    if (generating) return;
    if (!out) {
      // Said, not skipped: a press that does nothing reads as a broken button.
      $("note").textContent = inExcel
        ? "Nothing to copy — press Generate first."
        : "Nothing to copy — Generate works inside Excel only.";
      return;
    }
    /**
     * SAY WHETHER IT COPIED, and this used to say nothing either way.
     *
     * It read `void navigator.clipboard?.writeText(out).catch(() => {})`. Two
     * silences in one line. The clipboard API rejects routinely — a document
     * that is not focused, a permission the browser withholds, an add-in frame
     * without clipboard-write — and the user, who pressed Copy and has a
     * textarea full of JSON they now believe is on their clipboard, is told
     * nothing and pastes whatever was there before.
     *
     * The `?.` hid a second one: where `navigator.clipboard` does not exist at
     * all, optional chaining short-circuits the whole expression, so the catch
     * never ran and a browser with no clipboard support also failed quietly.
     *
     * This file already had the right pattern six lines up — `generate()` puts
     * both of its outcomes in `#note`. The copy button now does the same, and
     * the failure names the way out, because selecting the textarea by hand is
     * something the user can actually do.
     */
    const note = $("note");
    const clipboard = navigator.clipboard;
    if (!clipboard) {
      note.textContent = "This browser will not let an add-in write the clipboard — select the JSON above and copy it.";
      return;
    }
    // A Generate pressed since has cleared the box and owns the note: what this copy says is about JSON that is gone.
    const current = () => ($("output") as HTMLTextAreaElement).value === out;
    void clipboard.writeText(out).then(
      () => {
        if (current()) note.textContent = "Copied. Paste into SSF Charts → Automation → Import.";
      },
      (err: unknown) => {
        if (!current()) return;
        note.textContent =
          "Could not copy — select the JSON above and copy it by hand. " +
          `(${err instanceof Error ? err.message : String(err)})`;
      },
    );
  });
}

if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(() => wire());
} else {
  wire();
}
