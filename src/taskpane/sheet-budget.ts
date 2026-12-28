import { valuesPastCategories } from "../core/config-parts";
import { clipDeckText } from "../core/deck-text";
import type { ChartData } from "../core/types";
import { MAX_CATEGORIES, MAX_SERIES } from "../core/chart";
import { tn } from "./i18n";

/**
 * HOW MANY CELLS THE DATASHEET MOUNTS, AND WHY THAT IS NOT HOW MUCH DATA A CHART HOLDS.
 *
 * The grid is one <input> with listeners per cell, so the engine's own limits (MAX_SERIES by MAX_CATEGORIES) allow more inputs than any
 * pane can mount, and a config, a share link, a deck's tag or a pasted block is under no obligation to stay small.
 *
 * So MAX_SHEET_CELLS bounds what the GRID MOUNTS: a window onto the top-left of the sheet (its first series and categories). It is NOT
 * a limit on the chart: the pane keeps the whole sheet up to the engine's limits (a config past those is cut, and said), and the
 * preview, Update, the JSON export, undo and every edit to the title, the options or the colours work on all of it. A cell edit in
 * the window lands on the same row and column of the whole sheet.
 *
 * 20,000 renders in under two seconds and still holds 3 series of the full 4096 categories, or 48 series of 400 (the header row and the name column are cells too).
 * An edit that would reshape what the window cannot show is refused, never done to part of the data: + Row,
 * + Column and Transpose say so (`windowRefusal`); a paste goes in as far as the sheet already extends;
 * - Row and - Column act on the whole sheet, which is how a sheet is reduced until it fits.
 */
export const MAX_SHEET_CELLS = 20_000;

let budget = MAX_SHEET_CELLS;

/** The cells the grid mounts right now: MAX_SHEET_CELLS, unless a test lowered it. */
export function cellBudget(): number {
  return budget;
}

/** TEST ONLY: lower (or, with no argument, restore) the budget, so a test can show the window with a few hundred inputs. */
export function setCellBudgetForTest(cells: number = MAX_SHEET_CELLS): void {
  budget = cells;
}

/** A note: an EN catalogue key with its {placeholders}, and their values. */
export type SheetNote = [string, Record<string, string | number>];

/** "1 row" / "5 rows" and "1 column" / "5 columns", as the `{rows}` and `{cols}` of a paste note: a count of 1 is never "1 rows". */
export function countedRowsAndColumns(rows: number, cols: number): { rows: string; cols: string } {
  return {
    rows: tn(rows, "1 row", "{n} rows", { n: rows }),
    cols: tn(cols, "1 column", "{n} columns", { n: cols }),
  };
}

/** "1 category" / "5 categories", as the `{categories}` of a note: a count of 1 is never "1 categories" (series reads the same either way). */
export function countedCategories(n: number): string {
  return tn(n, "1 category", "{n} categories", { n });
}

/** Rows and columns trimmed to the cell budget. The SHORTER side gives way, so the longer one (the categories, usually) is kept whole. */
function fitCellCount(rows: number, cols: number): { rows: number; cols: number } {
  if (rows * cols <= cellBudget()) return { rows, cols };
  return rows >= cols
    ? { rows, cols: Math.max(2, Math.floor(cellBudget() / rows)) }
    : { rows: Math.max(2, Math.floor(cellBudget() / cols)), cols };
}

/** The part of a sheet the grid mounts (`rows` x `cols`, from the top-left cell) and the whole it is a part of. */
export interface SheetWindow {
  rows: number;
  cols: number;
  allRows: number;
  allCols: number;
}

/** The window onto a sheet of `allRows` x `allCols` cells, or null when the grid can mount all of it. */
export function windowOf(allRows: number, allCols: number): SheetWindow | null {
  const fit = fitCellCount(allRows, allCols);
  const rows = Math.min(fit.rows, allRows);
  const cols = Math.min(fit.cols, allCols);
  return rows >= allRows && cols >= allCols ? null : { rows, cols, allRows, allCols };
}

/** The window onto `cells`, or null when the grid mounts all of them. */
export function sheetWindow(cells: string[][]): SheetWindow | null {
  return windowOf(
    cells.length,
    cells.reduce((w, r) => Math.max(w, r.length), 0),
  );
}

/** What the person is told about a window: its extent in series and categories (the sheet's rows and columns below the header). */
function windowParams(w: SheetWindow): Record<string, number | string> {
  return {
    shownSeries: Math.max(0, w.rows - 1),
    shownCategories: countedCategories(Math.max(0, w.cols - 1)),
    series: Math.max(0, w.allRows - 1),
    categories: Math.max(0, w.allCols - 1),
  };
}

/** The note for a sheet the grid shows only a window of: the chart still holds, draws and writes all of it. */
export function windowNote(w: SheetWindow): SheetNote {
  return [
    "The sheet shows the first {shownSeries} series and {shownCategories} of {series} × {categories}; the chart keeps all of its data, and Update writes all of it.",
    windowParams(w),
  ];
}

/** The note for + Row, + Column or Transpose on a windowed sheet, or null when the sheet is shown whole. Nothing is changed. */
export function windowRefusal(cells: string[][]): SheetNote | null {
  const w = sheetWindow(cells);
  if (!w) return null;
  const p = windowParams(w);
  return [
    "This chart has more data than the sheet can show ({series} series × {categories}); edit its structure in Excel or reduce it first. Nothing was changed.",
    { series: p.series, categories: countedCategories(Number(p.categories)) },
  ];
}

interface Extent {
  series: number;
  categories: number;
}

/** The note for a config cut to the engine's limits: what was kept, of what there was, and what the limits are. */
function clipNote(was: Extent, kept: Extent): SheetNote {
  return [
    "Opened the first {series} series and {categories} of {wasSeries} × {wasCategories}; a chart holds at most {maxSeries} series and {maxCategories} categories, so the rest was left out.",
    {
      series: kept.series,
      categories: countedCategories(kept.categories),
      wasSeries: was.series,
      wasCategories: was.categories,
      maxSeries: MAX_SERIES,
      maxCategories: MAX_CATEGORIES,
    },
  ];
}

/** Both at once: a config past the engine's limits, whose first part is itself more than the grid mounts. */
function clipWindowNote(was: Extent, kept: Extent, w: SheetWindow): SheetNote {
  const [, clip] = clipNote(was, kept);
  const { shownSeries, shownCategories } = windowParams(w);
  return [
    "Opened the first {series} series and {categories} of {wasSeries} × {wasCategories}; a chart holds at most {maxSeries} series and {maxCategories} categories, so the rest was left out. The sheet shows the first {shownSeries} series and {shownCategories} of those; the chart keeps all of them, and Update writes all of them.",
    { ...clip, shownSeries, shownCategories },
  ];
}

/** What of `data` the engine holds (never more than MAX_SERIES x MAX_CATEGORIES), and the sheet rows beyond the series. */
function dataExtent(data: ChartData): { was: Extent; kept: Extent; extra: number } | null {
  if (!Array.isArray(data.series) || !Array.isArray(data.categories)) return null;
  const was = { series: data.series.length, categories: data.categories.length };
  const kept = { series: Math.min(was.series, MAX_SERIES), categories: Math.min(was.categories, MAX_CATEGORIES) };
  return { was, kept, extra: (data.hundredPercent ? 1 : 0) + (data.xExtent ? 1 : 0) };
}

/**
 * `data` cut to what a chart holds: at most MAX_SERIES series and MAX_CATEGORIES categories. NOT to what the grid
 * mounts: a chart of 12 x 2000 is whole in the pane, and the grid shows a window of it. Returns `data` itself when
 * nothing is cut.
 */
export function clipChartData(data: ChartData): ChartData {
  const e = dataExtent(data);
  if (!e || (e.kept.series >= e.was.series && e.kept.categories >= e.was.categories)) return data;
  const n = e.kept.categories;
  const head = <T>(list: T[] | undefined): T[] | undefined =>
    Array.isArray(list) && list.length > n ? list.slice(0, n) : list;
  const out: ChartData = {
    ...data,
    categories: data.categories.slice(0, n),
    series: data.series
      .slice(0, e.kept.series)
      .map((s) => (Array.isArray(s?.values) ? { ...s, values: head(s.values)! } : s)),
  };
  if (data.hundredPercent) out.hundredPercent = head(data.hundredPercent);
  if (data.xExtent) out.xExtent = head(data.xExtent);
  return out;
}

/**
 * What there is to say of the size of a config the pane opens: it was cut to the engine's limits (the rest is gone, and the note says
 * so) or the grid shows only a window of it (nothing is gone, and the note says that), and series had more values than there are
 * categories. Any two of them can hold of one chart, so each is a note of its own.
 */
export function chartClipNotes(data: ChartData): SheetNote[] {
  const e = dataExtent(data);
  if (!e) return [];
  const notes: SheetNote[] = [];
  const cut = e.kept.series < e.was.series || e.kept.categories < e.was.categories;
  const w = windowOf(e.kept.series + 1 + e.extra, e.kept.categories + 1);
  if (cut) notes.push(w ? clipWindowNote(e.was, e.kept, w) : clipNote(e.was, e.kept));
  else if (w) notes.push(windowNote(w));
  const [long, ...more] = valuesPastCategories(data);
  if (long)
    notes.push([
      more.length
        ? "{name} had {values} for {categories}, and {more} more series had too many as well: those past the last category belong to none and were left out."
        : "{name} had {values} for {categories}: those past the last category belong to none and were left out.",
      {
        name: `"${clipDeckText(long.name, 40)}"`,
        values: tn(long.given, "1 value", "{n} values", { n: long.given }),
        categories: countedCategories(e.was.categories),
        ...(more.length ? { more: more.length } : {}),
      },
    ]);
  return notes;
}

/**
 * A pasted block cut so the sheet it leaves holds at most cellBudget(): rows first, then columns. The cells
 * already there are never cut, and a block that lands inside them adds none (a windowed sheet is already past the
 * budget, so a block is cut at its own extent and never grows it).
 */
export function fitBlockToBudget(grid: string[][], ri: number, ci: number, cells: string[][]): string[][] {
  const curH = cells.length;
  const curW = cells.reduce((w, r) => Math.max(w, r.length), 0);
  const size = (rows: number, cols: number) => Math.max(curH, ri + rows) * Math.max(curW, ci + cols);
  let rows = grid.length;
  let cols = grid.reduce((w, r) => Math.max(w, r.length), 0);
  if (size(rows, cols) <= cellBudget()) return grid;
  rows = Math.min(rows, Math.max(0, Math.max(curH, Math.floor(cellBudget() / Math.max(curW, ci + cols))) - ri));
  if (size(rows, cols) > cellBudget())
    cols = Math.max(0, Math.max(curW, Math.floor(cellBudget() / Math.max(curH, ri + rows))) - ci);
  return grid.slice(0, rows).map((r) => (r.length > cols ? r.slice(0, cols) : r));
}

/**
 * The note for a block the budget cut: how much of it went in. On a windowed sheet the budget is not what stopped
 * it (the sheet is already past it): the block was cut at the sheet's own extent, because it cannot grow while
 * only part of the chart is shown.
 */
export function blockNote(grid: string[][], windowed = false): SheetNote {
  const cols = grid.reduce((w, r) => Math.max(w, r.length), 0);
  if (windowed)
    return [
      "Pasted the first {rows} and {cols}; the sheet can't grow while only part of the chart is shown, so the rest of the block was left out.",
      countedRowsAndColumns(grid.length, cols),
    ];
  return [
    "Pasted the first {rows} and {cols}; the datasheet holds at most {maxCells} cells, so the rest of the block was left out.",
    { ...countedRowsAndColumns(grid.length, cols), maxCells: cellBudget() },
  ];
}

/** The note for + Row / + Column refused: the sheet is only a window of the chart (`windowRefusal`), or one more cell passes the budget. Null while one more fits. */
export function growNote(cells: string[][], axis: "row" | "col"): SheetNote | null {
  const windowed = windowRefusal(cells);
  if (windowed) return windowed;
  const rows = cells.length;
  const cols = cells.reduce((w, r) => Math.max(w, r.length), 0);
  // The header row and the name column are cells too: a sheet of 257 rows holds the 256 series a chart does.
  if (axis === "row" && rows - 1 >= MAX_SERIES)
    return ["A chart holds at most {maxSeries} series; nothing was added.", { maxSeries: MAX_SERIES }];
  if (axis === "col" && cols - 1 >= MAX_CATEGORIES)
    return ["A chart holds at most {maxCategories} categories; nothing was added.", { maxCategories: MAX_CATEGORIES }];
  const after = axis === "row" ? (rows + 1) * cols : rows * (cols + 1);
  if (after <= cellBudget()) return null;
  return [
    "The datasheet holds at most {maxCells} cells and this one has {rows} × {cols}; nothing was added.",
    { maxCells: cellBudget(), rows, cols },
  ];
}
