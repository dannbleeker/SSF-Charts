import type { ChartData } from "../core/types";
import { MAX_CATEGORIES, MAX_SERIES } from "../core/chart";

/**
 * HOW MANY CELLS THE DATASHEET MOUNTS.
 *
 * The grid is one <input> with five listeners per cell. The engine's own limits (256 series by 4096 categories)
 * allow a million of them, which no pane can mount, and a config, a share link, a deck's tag or a pasted block is
 * under no obligation to stay small: a 0.6 MB config of 50,000 categories mounted 150,003 inputs in 12 s, a
 * 128 x 1024 paste 131,072 in 10 s, and 256 x 4096 ran out of memory. Measured in jsdom the grid costs about 75 ms
 * per thousand cells.
 *
 * 20,000 renders in under two seconds and still holds 4 series of the full 4096 categories, or 50 series of 400:
 * a sheet somebody types, as against a table somebody generated. What a config or a paste carries beyond it is
 * cut and SAID (see the notes below); the chart draws only what the sheet holds, so nothing drawn goes missing.
 */
export const MAX_SHEET_CELLS = 20_000;

/** A note: an EN catalogue key with its {placeholders}, and their values. */
export type SheetNote = [string, Record<string, number>];

/** Rows and columns trimmed to MAX_SHEET_CELLS. The SHORTER side gives way, so the longer one (the categories, usually) is kept whole. */
export function fitCellCount(rows: number, cols: number): { rows: number; cols: number } {
  if (rows * cols <= MAX_SHEET_CELLS) return { rows, cols };
  return rows >= cols
    ? { rows, cols: Math.max(2, Math.floor(MAX_SHEET_CELLS / rows)) }
    : { rows: Math.max(2, Math.floor(MAX_SHEET_CELLS / cols)), cols };
}

interface Extent {
  series: number;
  categories: number;
}

/** The note for a sheet cut to what the grid mounts: what was kept, of what there was, and what the limits are. */
function clipNote(was: Extent, kept: Extent): SheetNote {
  return [
    "Opened the first {series} series and {categories} categories of {wasSeries} × {wasCategories}; the datasheet holds at most {maxSeries} series, {maxCategories} categories and {maxCells} cells, so the rest was left out.",
    {
      series: kept.series,
      categories: kept.categories,
      wasSeries: was.series,
      wasCategories: was.categories,
      maxSeries: MAX_SERIES,
      maxCategories: MAX_CATEGORIES,
      maxCells: MAX_SHEET_CELLS,
    },
  ];
}

/** How many series and categories of `data` the sheet can hold, or null when all of it fits. */
function dataClip(data: ChartData): { was: Extent; kept: Extent } | null {
  if (!Array.isArray(data.series) || !Array.isArray(data.categories)) return null;
  const was = { series: data.series.length, categories: data.categories.length };
  const extra = (data.hundredPercent ? 1 : 0) + (data.xExtent ? 1 : 0);
  const fit = fitCellCount(Math.min(was.series, MAX_SERIES) + 1 + extra, Math.min(was.categories, MAX_CATEGORIES) + 1);
  const kept = { series: Math.max(0, fit.rows - 1 - extra), categories: fit.cols - 1 };
  return kept.series >= was.series && kept.categories >= was.categories ? null : { was, kept };
}

/**
 * `data` cut to what a datasheet mounts: at most MAX_SERIES series, MAX_CATEGORIES categories and MAX_SHEET_CELLS
 * cells. Only those are ever drawn. Returns `data` itself when nothing is cut.
 */
export function clipChartData(data: ChartData): ChartData {
  const clip = dataClip(data);
  if (!clip) return data;
  const n = clip.kept.categories;
  const head = <T>(list: T[] | undefined): T[] | undefined =>
    Array.isArray(list) && list.length > n ? list.slice(0, n) : list;
  const out: ChartData = {
    ...data,
    categories: data.categories.slice(0, n),
    series: data.series
      .slice(0, clip.kept.series)
      .map((s) => (Array.isArray(s?.values) ? { ...s, values: head(s.values)! } : s)),
  };
  if (data.hundredPercent) out.hundredPercent = head(data.hundredPercent);
  if (data.xExtent) out.xExtent = head(data.xExtent);
  return out;
}

/** The note for a config `clipChartData` cuts, or null when all of it fits: what `applyConfig` tells the person. */
export function chartClipNote(data: ChartData): SheetNote | null {
  const clip = dataClip(data);
  return clip && clipNote(clip.was, clip.kept);
}

/**
 * Cut `cells` in place to MAX_SHEET_CELLS and return the note for what went, or null. The grid's own last line:
 * whatever handed it a sheet (an undo, a template, a path nobody thought of), it mounts a bounded one.
 */
export function clipCellsInPlace(cells: string[][]): SheetNote | null {
  const width = cells.reduce((w, r) => Math.max(w, r.length), 0);
  const fit = fitCellCount(cells.length, width);
  if (fit.rows >= cells.length && fit.cols >= width) return null;
  const was = { series: Math.max(0, cells.length - 1), categories: Math.max(0, width - 1) };
  cells.length = Math.min(cells.length, fit.rows);
  for (const r of cells) if (r.length > fit.cols) r.length = fit.cols;
  return clipNote(was, { series: cells.length - 1, categories: fit.cols - 1 });
}

/**
 * A pasted block cut so the sheet it leaves holds at most MAX_SHEET_CELLS: rows first, then columns. The cells
 * already there are never cut, and a block that lands inside them adds none.
 */
export function fitBlockToBudget(grid: string[][], ri: number, ci: number, cells: string[][]): string[][] {
  const curH = cells.length;
  const curW = cells.reduce((w, r) => Math.max(w, r.length), 0);
  const size = (rows: number, cols: number) => Math.max(curH, ri + rows) * Math.max(curW, ci + cols);
  let rows = grid.length;
  let cols = grid.reduce((w, r) => Math.max(w, r.length), 0);
  if (size(rows, cols) <= MAX_SHEET_CELLS) return grid;
  rows = Math.min(rows, Math.max(0, Math.max(curH, Math.floor(MAX_SHEET_CELLS / Math.max(curW, ci + cols))) - ri));
  if (size(rows, cols) > MAX_SHEET_CELLS)
    cols = Math.max(0, Math.max(curW, Math.floor(MAX_SHEET_CELLS / Math.max(curH, ri + rows))) - ci);
  return grid.slice(0, rows).map((r) => (r.length > cols ? r.slice(0, cols) : r));
}

/** The note for a block the budget cut: how much of it went in. */
export function blockNote(grid: string[][]): SheetNote {
  return [
    "Pasted the first {rows} rows and {cols} columns; the datasheet holds at most {maxCells} cells, so the rest of the block was left out.",
    { rows: grid.length, cols: grid.reduce((w, r) => Math.max(w, r.length), 0), maxCells: MAX_SHEET_CELLS },
  ];
}

/** The note for + Row / + Column refused at the budget, or null while one more fits. */
export function growNote(cells: string[][], axis: "row" | "col"): SheetNote | null {
  const rows = cells.length;
  const cols = cells.reduce((w, r) => Math.max(w, r.length), 0);
  const after = axis === "row" ? (rows + 1) * cols : rows * (cols + 1);
  if (after <= MAX_SHEET_CELLS) return null;
  return [
    "The datasheet holds at most {maxCells} cells and this one has {rows} × {cols}; nothing was added.",
    { maxCells: MAX_SHEET_CELLS, rows, cols },
  ];
}
