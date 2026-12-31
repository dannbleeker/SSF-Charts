/**
 * Excel companion pane: turns the selected range into an SSF chart JSON config (row 1 = categories, column A = series)
 * to paste into SSF Charts' Automation box in PowerPoint.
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
import { capText, nameText } from "../core/authored-text";
import { DEFAULT_SIZE, MAX_CATEGORIES, MAX_SERIES } from "../core/chart";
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
 * The selected range as the bridge reads it: what the cells hold, what they show, and what the workbook says about how
 * to read them. Hidden and filtered rows and columns are already gone from every grid.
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
  /** Set when only the top-left corner of a larger selection was read: the size of what was there (for whole columns and rows, the used range), and what was read. */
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

/** The leading blank rows and columns go first, so the header is row 1 and the series names column A when `cellText` decides what is a label. */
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
 * A row of plain numbers shown as percent (10%, 20%, 30%) is more often a header (sensitivity steps, a discount rate)
 * than data. It is data when the percents are shares of one whole (they add up to 100%), so that row still gets the
 * sentence. Not every cell percent-formatted: not this rule's business.
 */
function percentStepsLookLikeHeaders(filled: { v: unknown; format: unknown }[]): boolean {
  if (!filled.every((c) => typeof c.v === "number" && isPercentFormat(c.format))) return false;
  const sum = filled.reduce((s, c) => s + (c.v as number), 0);
  return filled.length < 2 || Math.abs(sum - 1) > 0.01;
}

/**
 * Says so when the selection has no header row. The first row becomes the category labels and the first column the
 * series names whatever they hold, so a selection of data rows charts with its first row eaten as labels. Said when
 * every cell of the label row past its corner is a number a header would not hold (years and dates are headers), and
 * names the row that was used. Empty for every ordinary selection.
 */
function headerlessSentence(selected: SelectedRange, transpose: boolean, names = false, alsoHeader = false): string {
  const sel = withoutLeadingBlanks(selected);
  // The labels are the first row and the series names the first column; transposed, they swap.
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
  // The corner is neither label nor name, so the list starts after it; blank cells are not listed. Each is shown as the chart shows it.
  const shown = filled
    .slice(0, 6)
    // A cell holds up to 32,767 characters and the note is read out whole, so each value is clipped.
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
 * What the note says about data cells shown in thousands or millions (`#,##0,`). Deliberate: the chart gets the number
 * the cell holds, not the one it shows, and the note says so. Labels are not counted: they come through as shown.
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
  // Each cell's text is decided in `cellText`; what is left here is the shape. Blank edges would become empty categories, so they are trimmed.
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
          // A name is held to what the engine keeps of one: a legal cell can hold 32,767 characters.
          return label ? nameText(text) : text;
        }),
      ),
    ),
  );
  // The transpose toggle swaps axes before parsing, for a sheet laid out with series across the top.
  const sheet = transpose ? transposeSheet({ cells }) : { cells };
  const totals = new Set<number>();
  const data = sheetToData(sheet, kind === "waterfall" ? totals : undefined, report);
  // A config with no categories, or no series with a number in it, is not a chart.
  if (!data.categories.length || !data.series.some((s) => s.values.some((v) => v != null))) {
    // Cells lie past the window that was read and the part read held no chart: that is a window that ended before the
    // data did (a stray cell far above a table), not "nothing to chart". Only where reading more could produce a
    // chart: it needs a header row AND a series below it, so a selection one row or one column wide never will.
    const chartable = !sel.span || (sel.span.rows >= 2 && sel.span.cols >= 2);
    if (sel.past && chartable) {
      throw new Error(
        `Stopped reading early: what was read of ${sel.address} holds nothing to chart${sel.hiddenKnown ? leftOut(sel) : ""}, and there are more cells past it than were read in one go. Select just the cells that hold the data.`,
      );
    }
    throw new Error(
      `There is nothing to chart in ${sel.address} — select a header row (the categories) with at least one row of numbers under it${sel.hiddenKnown ? leftOut(sel) : ""}.${textCellsSentence(report?.textCells ?? 0)}`,
    );
  }
  // Name a row whose column-A cell was blank. `sheetToData` leaves it blank because an invented name is wrong where
  // the answer is written back into an authored chart; here a nameless row is a gap in the user's sheet.
  data.series.forEach((s, i) => {
    if (!s.name) s.name = `Series ${i + 1}`;
  });
  return {
    kind,
    data,
    ...DEFAULT_SIZE,
    title: title?.trim() ? capText(title) : undefined,
    waterfall: kind === "waterfall" ? { totalIndices: [...totals] } : undefined,
  };
}

/**
 * Reads the selection, and everything the host can say about how to read it: `numberFormat` separates a date from a
 * quantity and a percent from a fraction, and `text` is what the cell shows.
 *
 * What needs ExcelApi 1.2 is asked about, not required: whether a row or column is hidden, the workbook's date system,
 * and the values-only argument of `getUsedRange`. A host that lacks them gets the older reading and, where that can
 * show, says so in the note.
 */
async function readSelection(context: Excel.RequestContext, transpose: boolean): Promise<SelectedRange> {
  const modern = !!Office.context.requirements?.isSetSupported("ExcelApi", "1.2");
  let range = context.workbook.getSelectedRange();
  // The size and address first, and only those: the cells are not asked for until the selection has been cut to what a chart can hold.
  range.load("address,rowCount,columnCount,columnIndex,rowIndex");
  // DATE(2000,1,1) differs on the 1904 date system, and rides the sync that was already happening.
  const jan2000 = modern ? context.workbook.functions.date(2000, 1, 1) : undefined;
  jan2000?.load("value");
  await context.sync();

  let address = range.address;
  let size = sizeOf(range, address);
  let usedRange = false;
  // Set when the used range of a whole-column selection starts right of the selection's first column (see `leadColumnOf`).
  let leadColumn = false;
  const selected = range;
  // A whole column or row has no cell data: `values`, `numberFormat` and `text` come back null (unbounded ranges). Its
  // used range holds the data, so it is asked for first and everything below is that range's; cutting to the first
  // rows before looking would miss a table that starts further down.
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
  // The blank column `withLead` puts in front counts toward what a chart holds only where `leadingBlank` keeps it.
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
  // "Read only the first 257 of 900 rows" is for data that was left out; the rest of a selection can be blank, or
  // hold nothing but hidden cells.
  const unread = !!clip && !reading.stopped ? await onlyHiddenPast(context, range, cut, clip, modern) : null;
  const hiddenOnly = !!unread;
  const past = reading.past && !hiddenOnly;
  if (
    clip &&
    (hiddenOnly || (!usedRange && !past && !reading.stopped && !(await dataBeyond(context, selected, clip, modern))))
  )
    clip = undefined;

  // What is visible of the window, less the blank rows before the data and with one blank column standing for the blank columns before it (see `leadEdge`).
  const [rows, cols] = [cut.keepRow.filter(Boolean).length, cut.keepCol.filter(Boolean).length];
  if ((!rows || !cols) && reading.stopped) {
    // The scan gave up before it reached a visible cell, which says nothing about the cells it never looked at.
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
    hiddenRows: cut.keepRow.filter((k) => !k).length + (unread?.rows ?? 0),
    hiddenCols: cut.keepCol.filter((k) => !k).length + (unread?.cols ?? 0),
    hiddenKnown: modern,
    firstRowHidden: cut.keepRow[0] === false,
    firstColHidden: cut.keepCol[0] === false,
    clip,
    stopped: reading.stopped,
    past,
    span: size ? { rows: size.rows, cols: size.cols } : { rows: readRows, cols: readCols },
  };
}

/**
 * Whole columns read as the rectangle over the same cells. A used range starts at its first value, so A:D over a table
 * in B:D loses the blank column A that A1:D4 keeps (the series-name column of a table with unnamed rows). One visible
 * column before the used range stands for however many there are, as in `leadEdge`.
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
  // Only a sentence depends on this, so whatever goes wrong, the sentence stays.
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
  // A host that does not say where the used range lies cannot clear the sentence.
  return !(Number.isFinite(endRow) && Number.isFinite(endCol)) || endRow > read.readRows || endCol > read.readCols;
}

/** The most cells asked about past the window; a longer stretch keeps the sentence. */
const MAX_PAST_CELLS = 100_000;

/**
 * Whether all that lies past the window, down or to the right, is in hidden columns or rows: a hidden helper column
 * reaching further down than the table, or filtered rows below it, is nothing the reader could see was left out.
 */
async function onlyHiddenPast(
  context: Excel.RequestContext,
  selected: Excel.Range,
  cut: { keepRow: boolean[]; keepCol: boolean[] },
  read: { readRows: number; readCols: number },
  modern: boolean,
): Promise<{ rows: number; cols: number } | null> {
  try {
    const used = modern ? selected.getUsedRange(true) : selected.getUsedRange();
    used.load("rowIndex,rowCount,columnIndex,columnCount");
    await context.sync();
    const endRow = used.rowIndex + used.rowCount - selected.rowIndex;
    const endCol = used.columnIndex + used.columnCount - selected.columnIndex;
    const down = endRow > read.readRows;
    // Past both edges, or neither, there is nothing to settle here.
    if (down === endCol > read.readCols) return null;
    const kept = down ? cut.keepCol : cut.keepRow;
    const [r0, c0] = down ? [read.readRows, 0] : [0, read.readCols];
    const rows = down ? endRow - read.readRows : read.readRows;
    const cols = down ? read.readCols : endCol - read.readCols;
    const rest = selected.getCell(r0, c0).getBoundingRect(selected.getCell(r0 + rows - 1, c0 + cols - 1));
    if (modern) {
      // All of it hidden: filtered or hidden rows below the table, asked without reading a cell.
      rest.load(down ? "rowHidden" : "columnHidden");
      await context.sync();
      if ((down ? rest.rowHidden : rest.columnHidden) === true) return down ? { rows, cols: 0 } : { rows: 0, cols };
    }
    if (!kept.includes(false) || !(rows * cols <= MAX_PAST_CELLS)) return null;
    rest.load("values");
    await context.sync();
    const hidden = (rest.values as unknown[][]).every((row, r) =>
      row.every((v, c) => v === "" || v == null || !kept[down ? c : r]),
    );
    // Their lines are counted in the window already, or are not rows or columns past it at all.
    return hidden ? { rows: 0, cols: 0 } : null;
  } catch {
    // Only a sentence depends on this, so whatever goes wrong, the sentence stays.
    return null;
  }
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
 * The loaded size of a range, or nothing from a host that does not report it. A reported size must be a whole count:
 * `typeof NaN` is "number" and the window scan ends only when it has looked at `size` rows, so NaN would never end it.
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

/** The used range inside `range`, size and address loaded; throws a note when nothing in the selection has a value (`getUsedRange` throws ItemNotFound). */
async function usedWithin(
  context: Excel.RequestContext,
  range: Excel.Range,
  modern: boolean,
  asked: string,
): Promise<Excel.Range> {
  const used = modern ? range.getUsedRange(true) : range.getUsedRange();
  used.load("address,rowIndex,rowCount,columnCount,columnIndex");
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

/** Cuts a window to what a chart holds, counted in visible cells after the blank leading edge: the widening in `readSelection` can overshoot. */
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
 * What the note says about data cells that hold no number (text such as "n/a", an error such as #N/A, TRUE/FALSE):
 * they are gaps in the chart. Said only when there are some.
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

/** What the note says when the table is bigger than a chart holds: the config carries all of it but the pane keeps only the limit. */
function overLimits(data: ChartConfig["data"], clip?: SelectedRange["clip"], stopped?: boolean): string {
  // The window ran out before the chart's limits: say what it did read and why it stopped.
  if (stopped) {
    return ` Stopped reading early: there are too many hidden, filtered-out or blank cells ahead of the data to read in one go, so only ${data.series.length} series and ${counted(data.categories.length, "category", "categories")} were read. Select just the cells that hold the data.`;
  }
  // Only the top-left corner was read, so `data` is within the limits and its size would say nothing about the selection: report the selection's.
  if (clip) {
    // Only the axis that was cut.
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
 * The note for a Generate that threw: Excel's own message after "Failed: ", except `InvalidSelection`, which
 * `getSelectedRange()` answers with when several separate ranges are selected (Ctrl-click), or a chart or a shape, and
 * whose message gives nothing to act on. Matched on the code, not the message, which is translated with Excel.
 */
function failedNote(err: unknown, noCells: boolean): string {
  const message = err instanceof Error ? err.message : String(err);
  if (!isInvalidSelection(err)) return `Failed: ${message}`;
  const says = message ? ` (Excel says: ${message})` : "";
  if (noCells)
    return `Failed: no cells are selected. Click a cell, or drag across the data, and press Generate again.${says}`;
  return (
    "Failed: Generate needs one block of cells, and the selection is several separate ranges. " +
    "Hide the columns or rows between them, or copy the ranges side by side into one block, " +
    `then select that block and press Generate again.${says}`
  );
}

const isInvalidSelection = (err: unknown) => (err as { code?: unknown } | null)?.code === "InvalidSelection";

/**
 * Whether the selection holds no cells at all (a chart or a shape): Excel refuses `getSelectedRanges()` for that and
 * answers it for several ranges. Unknown, on a host without it (ExcelApi 1.9), is taken for several ranges.
 */
async function selectsNoCells(): Promise<boolean> {
  if (!Office.context?.requirements?.isSetSupported("ExcelApi", "1.9")) return false;
  try {
    await Excel.run(async (context) => {
      context.workbook.getSelectedRanges().load("areaCount");
      await context.sync();
    });
    return false;
  } catch (err) {
    return isInvalidSelection(err);
  }
}

/** The number of the latest Generate: only the newest of overlapping presses may write the output, the note or a failure. */
let latestRun = 0;
let generating = false;

async function generate() {
  const note = $("note");
  const run = ++latestRun;
  generating = true;
  // Cleared first, so a failure cannot leave the previous chart's JSON under a "Failed" note.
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
    const noCells = isInvalidSelection(err) && (await selectsNoCells());
    if (run === latestRun) note.textContent = failedNote(err, noCells);
  } finally {
    if (run === latestRun) generating = false;
  }
}

/**
 * The kinds this page offers, in order. The ids go into the config; the labels come from `CHART_KINDS`. Offering more
 * kinds is a product decision, so the list is explicit rather than all of `CHART_KINDS`.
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
    $("note").textContent = "Not running inside Excel — sideload the Excel manifest to use the data bridge.";
  }
  $("generate").addEventListener("click", () => void generate());
  // The text was made with the earlier settings, so Copy would hand over a chart of the type no longer chosen.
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
    // Say whether it copied. The clipboard API rejects routinely (unfocused document, withheld permission, add-in
    // frame without clipboard-write), and `?.` on a missing `navigator.clipboard` would skip the catch too.
    const note = $("note");
    const clipboard = navigator.clipboard;
    if (!clipboard) {
      note.textContent = "This browser will not let an add-in write the clipboard — select the JSON above and copy it.";
      return;
    }
    // A Generate pressed since has cleared the box and owns the note.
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
