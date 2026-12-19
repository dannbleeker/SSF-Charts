/**
 * Excel companion pane: turns the selected range into an SSF chart JSON
 * config (same datasheet convention: row 1 = categories, column A = series).
 * Users paste it into SSF Charts' Automation box in PowerPoint and re-run
 * whenever the data changes — the feasible substitute for live data links.
 */
import type { ChartConfig, ChartKind } from "../core/types";
import { sheetToData, transposeSheet } from "../taskpane/datasheet";
import { DEFAULT_SIZE, MAX_CATEGORIES, MAX_SERIES } from "../core/chart";
import { cellText, dropLeading, keepVisible, leadingBlank, readEuropeanText, trimBlankEdges } from "./cell-text";
import { isDate1904 } from "./serial-dates";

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
}

function rangeToConfig(selected: SelectedRange, kind: ChartKind, title: string, transpose: boolean): ChartConfig {
  // The leading blank rows and columns go first, so the header is row 1 and the series names are
  // column A by the time `cellText` decides what is a label.
  const edge = leadingBlank(selected.values);
  const sel: SelectedRange = {
    ...selected,
    values: dropLeading(selected.values, edge) ?? [],
    numberFormat: dropLeading(selected.numberFormat, edge),
    text: dropLeading(selected.text, edge),
  };
  // Each cell's text is decided in `cellText` (dates, percents, labels); what
  // is left to settle here is the shape. A selection larger than its data
  // leaves blank edges that would become empty categories, so they are trimmed.
  const cells = trimBlankEdges(
    readEuropeanText(
      sel.values,
      sel.values.map((row, r) =>
        row.map((v, c) =>
          cellText(v, sel.numberFormat?.[r]?.[c], sel.text?.[r]?.[c], {
            label: r === 0 || c === 0,
            date1904: sel.date1904,
          }),
        ),
      ),
    ),
  );
  // The datasheet convention is row 1 = categories, column A = series. A user
  // whose sheet is laid out the other way (series across the top) would silently
  // get a transposed chart — the transpose toggle swaps axes before parsing.
  const sheet = transpose ? transposeSheet({ cells }) : { cells };
  const totals = new Set<number>();
  const data = sheetToData(sheet, kind === "waterfall" ? totals : undefined);
  // A single cell, a blank range, a header row on its own: a config with no categories or no
  // series is not a chart, and "Generated" over it sent an empty one to the clipboard.
  if (!data.categories.length || !data.series.length) {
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
    title: title || undefined,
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
  range.load("address,rowCount,columnCount");
  // DATE(2000,1,1) is the one thing that comes out differently on the 1904 date
  // system, and it rides the sync that was already happening.
  const jan2000 = modern ? context.workbook.functions.date(2000, 1, 1) : undefined;
  jan2000?.load("value");
  await context.sync();

  let address = range.address;
  let size = sizeOf(range);
  let usedRange = false;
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
    size = sizeOf(range);
    usedRange = true;
  }
  const rowNeed = (transpose ? MAX_CATEGORIES : MAX_SERIES) + 1;
  const colNeed = (transpose ? MAX_SERIES : MAX_CATEGORIES) + 1;
  let wr = size ? Math.min(size.rows, rowNeed) : 0;
  let wc = size ? Math.min(size.cols, colNeed) : 0;
  let grids: Grids;
  for (let widened = 0; ;) {
    grids = await readWindow(context, size ? windowRange(range, wr, wc, size) : range, modern);
    if (grids.values == null) {
      // A host that reports no size cannot say a selection is unbounded: null values say it.
      if (usedRange) throw new Error(`The cells of ${address} could not be read.`);
      range = await usedWithin(context, range, modern, address);
      address = range.address;
      size = sizeOf(range);
      usedRange = true;
      wr = size ? Math.min(size.rows, rowNeed) : 0;
      wc = size ? Math.min(size.cols, colNeed) : 0;
      continue;
    }
    if (!size || widened >= WIDEN_PASSES) break;
    // Hidden rows and columns and the blank edge are cut from the window afterwards, so a window
    // of exactly the chart's size can come up short while the sheet holds more: widen by the gap.
    const gap = shortfall(grids, rowNeed, colNeed);
    const nr = Math.min(size.rows, wr + gap.rows);
    const nc = Math.min(size.cols, wc + gap.cols);
    if (nr === wr && nc === wc) break;
    [wr, wc, widened] = [nr, nc, widened + 1];
  }
  const cut = size ? cutWindow(grids, rowNeed, colNeed) : grids;
  const readRows = cut.keepRow.length;
  const readCols = cut.keepCol.length;
  const clip =
    size && (readRows < size.rows || readCols < size.cols)
      ? { rows: size.rows, cols: size.cols, readRows, readCols, used: usedRange }
      : undefined;

  const values = cut.values as unknown[][];
  const kept = keepVisible(values, cut.keepRow, cut.keepCol);
  if (!kept.length || !kept[0]?.length) {
    throw new Error(`Every row or column in ${address} is hidden or filtered out, so there is nothing to chart.`);
  }
  return {
    values: kept,
    numberFormat: cut.numberFormat && keepVisible(cut.numberFormat, cut.keepRow, cut.keepCol),
    text: cut.text && keepVisible(cut.text, cut.keepRow, cut.keepCol),
    address,
    date1904: isDate1904(jan2000?.value),
    hiddenRows: cut.keepRow.filter((k) => !k).length,
    hiddenCols: cut.keepCol.filter((k) => !k).length,
    hiddenKnown: modern,
    clip,
  };
}

/** A sheet's rows and columns: a selection of whole columns or whole rows reaches them. */
const SHEET_ROWS = 1048576;
const SHEET_COLS = 16384;
/** How often the window is widened for hidden rows and a blank edge before it is taken as it is. */
const WIDEN_PASSES = 4;

/** One window of cells as the host handed it over, with which of its rows and columns are visible. */
interface Grids {
  values: unknown[][] | null;
  numberFormat?: unknown[][];
  text?: unknown[][];
  keepRow: boolean[];
  keepCol: boolean[];
}

/** The loaded size of a range, or nothing from a host that does not report it. */
function sizeOf(range: Excel.Range): { rows: number; cols: number } | undefined {
  const rows = range.rowCount;
  const cols = range.columnCount;
  return typeof rows === "number" && typeof cols === "number" ? { rows, cols } : undefined;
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
  used.load("address,rowCount,columnCount");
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

/** The top-left `rows` x `cols` cells of a range of `size`; the range itself when it is all of it. */
function windowRange(range: Excel.Range, rows: number, cols: number, size: { rows: number; cols: number }) {
  if (rows >= size.rows && cols >= size.cols) return range;
  return range.getCell(0, 0).getBoundingRect(range.getCell(rows - 1, cols - 1));
}

/** Read a window's cells and say which of its rows and columns are visible. */
async function readWindow(context: Excel.RequestContext, range: Excel.Range, modern: boolean): Promise<Grids> {
  range.load("values,numberFormat,text");
  await context.sync();
  const values = range.values as unknown[][] | null;
  if (values == null) return { values, keepRow: [], keepCol: [] };
  let keepRow = values.map(() => true);
  let keepCol = Array.from({ length: values[0]?.length ?? 0 }, () => true);
  if (modern) {
    // Hidden is asked of the range first: `rowHidden` is true for all, false for
    // none and null for some, so a selection with nothing hidden — nearly all
    // of them — never pays for a request per row.
    range.load("rowHidden,columnHidden");
    await context.sync();
    const someRows = range.rowHidden !== false;
    const someCols = range.columnHidden !== false;
    if (someRows || someCols) {
      const rows = someRows ? values.map((_, i) => range.getRow(i)) : [];
      const cols = someCols ? keepCol.map((_, j) => range.getColumn(j)) : [];
      rows.forEach((row) => row.load("rowHidden"));
      cols.forEach((col) => col.load("columnHidden"));
      await context.sync();
      if (someRows) keepRow = rows.map((row) => !row.rowHidden);
      if (someCols) keepCol = cols.map((col) => !col.columnHidden);
    }
  }
  return {
    values,
    numberFormat: range.numberFormat as unknown[][] | undefined,
    text: range.text as unknown[][] | undefined,
    keepRow,
    keepCol,
  };
}

/**
 * HOW MANY MORE ROWS AND COLUMNS THE WINDOW NEEDS FOR THE CHART TO BE FULL.
 *
 * The chart holds `rowNeed` x `colNeed` visible cells AFTER the blank leading edge, but the window
 * was cut before either was known: 50 hidden rows or 10 blank ones in a 257-row window left 50 or
 * 10 series out that fit. A window that is nothing but blank or hidden says nothing about where
 * the data starts, so it asks for as much again.
 */
function shortfall(g: Grids, rowNeed: number, colNeed: number): { rows: number; cols: number } {
  const kept = keepVisible(g.values ?? [], g.keepRow, g.keepCol);
  const edge = leadingBlank(kept);
  const keptCols = kept[0]?.length ?? 0;
  const blank = !kept.length || edge.rows === kept.length;
  const rows = rowNeed + edge.rows - kept.length;
  const cols = colNeed + edge.cols - keptCols;
  return {
    rows: Math.max(0, blank ? Math.max(rows, g.keepRow.length) : rows),
    cols: Math.max(0, blank ? Math.max(cols, g.keepCol.length) : cols),
  };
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
  const edge = leadingBlank(keepVisible(g.values ?? [], g.keepRow, g.keepCol));
  const rows = span(g.keepRow, rowNeed + edge.rows);
  const cols = span(g.keepCol, colNeed + edge.cols);
  const cutGrid = (grid?: unknown[][]) => grid?.slice(0, rows).map((row) => row.slice(0, cols));
  return {
    values: cutGrid(g.values ?? []) ?? [],
    numberFormat: cutGrid(g.numberFormat),
    text: cutGrid(g.text),
    keepRow: g.keepRow.slice(0, rows),
    keepCol: g.keepCol.slice(0, cols),
  };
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
function overLimits(data: ChartConfig["data"], clip?: SelectedRange["clip"]): string {
  // Only the top-left corner was read (see `cutWindow`), so `data` is already within the limits and its
  // own size would say nothing about the selection: report the selection's.
  if (clip) {
    return ` Read only the first ${clip.readRows} of ${clip.rows} rows and the first ${clip.readCols} of ${clip.cols} columns ${clip.used ? "of the data in the selection" : "of the selection"}; a chart holds at most ${MAX_SERIES} series and ${MAX_CATEGORIES} categories (the first row and column are the labels).`;
  }
  const S = data.series.length;
  const C = data.categories.length;
  if (S <= MAX_SERIES && C <= MAX_CATEGORIES) return "";
  return ` Used the first ${Math.min(S, MAX_SERIES)} series and ${Math.min(C, MAX_CATEGORIES)} categories of ${S} × ${C}; a chart holds at most ${MAX_SERIES} series and ${MAX_CATEGORIES} categories.`;
}

async function generate() {
  const note = $("note");
  // Cleared first, so a failure below cannot leave the previous chart's JSON under a "Failed"
  // note for Copy to hand on.
  ($("output") as HTMLTextAreaElement).value = "";
  try {
    await Excel.run(async (context) => {
      const transpose = ($("transpose") as HTMLInputElement | null)?.checked ?? false;
      const sel = await readSelection(context, transpose);
      const cfg = rangeToConfig(
        sel,
        ($("kind") as HTMLSelectElement).value as ChartKind,
        ($("title") as HTMLInputElement).value,
        transpose,
      );
      ($("output") as HTMLTextAreaElement).value = JSON.stringify(cfg, null, 2);
      note.textContent = `Generated from ${sel.address}${leftOut(sel)}.${overLimits(cfg.data, sel.clip)} Paste into SSF Charts → Automation → Import.`;
    });
  } catch (err) {
    note.textContent = `Failed: ${err instanceof Error ? err.message : String(err)}`;
  }
}

function wire() {
  const inExcel = typeof Excel !== "undefined" && !!Office.context?.host;
  ($("generate") as HTMLButtonElement).disabled = !inExcel;
  if (!inExcel) {
    $("note").textContent = "Not running inside Excel — sideload manifest-excel.xml to use the data bridge.";
  }
  $("generate").addEventListener("click", () => void generate());
  $("copy").addEventListener("click", () => {
    const out = ($("output") as HTMLTextAreaElement).value;
    if (!out) return;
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
    void clipboard.writeText(out).then(
      () => {
        note.textContent = "Copied. Paste into SSF Charts → Automation → Import.";
      },
      (err: unknown) => {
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
