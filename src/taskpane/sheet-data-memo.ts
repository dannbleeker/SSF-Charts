import type { ChartData } from "../core/types";
import { sheetToData, type SheetModel } from "./sheet-model";

/**
 * The datasheet read as chart data, once per sheet rather than once per caller.
 *
 * `currentConfig` is asked for by every action that needs the chart (the preview, the undo
 * snapshot, the Explode fingerprint, Insert, export), and each ask re-read the whole sheet:
 * about 1.5-4 s for 256 series x 4096 categories. Opening such a chart from a slide asks
 * three times in one call (`applyConfig` holds the new chart for undo, then draws it, then
 * `doLoadSelection` fingerprints it), which held the pane for 8-22 s.
 *
 * The memo is keyed on the CONTENT of the cells, not on a revision counter somebody has to
 * remember to bump. The sheet is a plain `string[][]` that a hundred call sites edit in place
 * (a typed cell, a paste, a transpose, an undo, a sort), so a counter is only as right as the
 * last writer who thought of it, and a stale hit would draw one chart and insert another. A
 * comparison of every cell against the copy held cannot be stale: it is a million `===`s
 * (milliseconds) against a million parses (seconds), and it is the sheet the caller handed
 * over that is compared, whoever wrote it. Everything else `currentConfig` reads is a handful
 * of scalar fields it still reads fresh on every call.
 *
 * Each call gets its own copy of the data, because `currentConfig` and its callers write
 * into it (series colours, fractional days) and a shared object would carry one caller's
 * edits to the next.
 */

/**
 * Cells past which an edit no longer redraws the preview by itself: drawing re-derives the whole chart from the sheet
 * (`sheetToData`), and that ran after every keystroke. Update still writes the whole, exact chart: it reads the sheet itself.
 */
export const PREVIEW_PAUSE_CELLS = 100_000;

/** The sheet's size in cells: the header row's width times the rows, as rows are rectangular. */
export function cellCount(sheet: SheetModel): number {
  return sheet.cells.length * (sheet.cells[0]?.length ?? 0);
}

interface Held {
  /** The cells as they were when read; compared, never exposed. */
  cells: string[][];
  waterfall: boolean;
  data: ChartData;
  totals: number[];
}

let held: Held | null = null;

function sameCells(a: readonly (readonly string[])[], b: readonly (readonly string[])[]): boolean {
  if (!Array.isArray(b) || a.length !== b.length) return false;
  for (let r = 0; r < a.length; r++) {
    const x = a[r];
    const y = b[r];
    // A row that is not an array is a sheet `sheetToData` answers for itself, in its own words.
    if (!Array.isArray(x) || !Array.isArray(y) || x.length !== y.length) return false;
    for (let c = 0; c < x.length; c++) if (x[c] !== y[c]) return false;
  }
  return true;
}

function copyData(d: ChartData): ChartData {
  return {
    ...d,
    categories: d.categories.slice(),
    series: d.series.map((s) => ({ ...s, values: s.values.slice() })),
    hundredPercent: d.hundredPercent?.slice(),
    xExtent: d.xExtent?.slice(),
  };
}

/**
 * `sheetToData(sheet, totals)`, reusing the last read when the cells are the same and the
 * kind still asks for (or still does not ask for) the waterfall's total columns.
 */
export function sheetData(sheet: SheetModel, waterfall: boolean): { data: ChartData; totals: Set<number> } {
  if (held && held.waterfall === waterfall && sameCells(held.cells, sheet.cells)) {
    return { data: copyData(held.data), totals: new Set(held.totals) };
  }
  held = null;
  const totals = new Set<number>();
  const data = sheetToData(sheet, waterfall ? totals : undefined);
  held = {
    cells: sheet.cells.map((row) => row.slice()),
    waterfall,
    data: copyData(data),
    totals: [...totals],
  };
  return { data, totals };
}
