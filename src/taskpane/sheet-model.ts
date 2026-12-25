/**
 * The datasheet's model: `SheetModel` (raw cell text), its two-way translation to and from `ChartData`, and the
 * edits that change its shape (rows and columns inserted and removed, transpose) with the `SheetStructureChange`
 * events the owner uses to carry its per-series and per-category state along. No DOM.
 *
 * Moved out of datasheet.ts unchanged.
 */

import type { ChartData } from "../core/types";
import { MAX_DATA_CELL_CHARS, carriedRowRoles } from "../core/chart";
import { maxOf } from "../core/agg";
import { isTotalToken } from "../core/layout/waterfall";
import { GANTT_DATE_ROW } from "../core/format";
import { clipChartData } from "./sheet-budget";
import { rawCellValue } from "./cell-number";
import { formulaReader, isFormulaText } from "./sheet-formula";
import { shiftFormulas, transposeFormula } from "./sheet-formula-shift";

export interface SheetModel {
  /** Raw cell text; row 0 = category names, column 0 = series names. */
  cells: string[][];
}

/** "− Row" at `row`: false when the sheet is down to its minimum or `row` is the header. */
export function removeRow(
  cells: string[][],
  row: number,
  onStructure: (change: SheetStructureChange) => void,
): boolean {
  if (cells.length <= 2 || row <= 0) return false;
  const at = Math.min(row, cells.length - 1);
  const si = isSeriesRow(cells, at) ? seriesIndexOfRow(cells, at) : null;
  const names = seriesNamesOf({ cells });
  cells.splice(at, 1);
  shiftFormulas(cells, { axis: "row", op: "remove", at });
  if (si != null) onStructure({ kind: "series-remove", index: si, names });
  return true;
}

/** − Column at `col`: false when there is nothing to remove (the header column, or the last category). */
export function removeColumn(
  cells: string[][],
  col: number,
  onStructure: (change: SheetStructureChange) => void,
): boolean {
  if (cells[0].length <= 2 || col <= 0) return false;
  const at = Math.min(col, cells[0].length - 1);
  // A row whose only content was in this column is blank afterwards, and
  // a blank row is a stack separator: that series is gone, and the owner
  // has to hear it or the next series takes its colour and type.
  const was = seriesRows(cells);
  const namesBefore = seriesNamesOf({ cells });
  const points = pointColumns(cells);
  cells.forEach((r) => r.splice(at, 1));
  shiftFormulas(cells, { axis: "col", op: "remove", at });
  onStructure({ kind: "category-remove", index: at - 1, points });
  reportRowFlips(was, cells, onStructure, namesBefore);
  return true;
}

/** ⇄ Transpose, saying BEFORE the swap what it replaces: the owner carries its per-series and per-category lists by these counts. */
export function transposeAndReport(model: SheetModel, onStructure: (change: SheetStructureChange) => void): SheetModel {
  const was = {
    series: seriesNamesOf(model).length,
    categories: Math.max(0, model.cells[0].length - 1),
    from: seriesRows(model.cells),
  };
  const next = transposeSheet(model);
  onStructure({ kind: "reset", ...was, to: seriesRows(next.cells) });
  return next;
}

/**
 * How the name cell of an unnamed series that has no values is written, and read
 * as no name. A fully blank row is the stack separator (typed by hand, documented
 * in the manual), so a series that is blank all the way across needs a mark to be
 * told from one; the empty-string literal of a CSV or a formula is the least
 * surprising one, and it is shown only on that row. A series literally named
 * `""` therefore reads back unnamed, which no one asked for.
 */
const EMPTY_NAME = `""`;
const seriesNameOfCell = (cell: string | undefined): string => {
  const name = (cell ?? "").trim();
  return name === EMPTY_NAME ? "" : name;
};

/** think-cell's special datasheet rows, matched by row name. */
// The "=" is REQUIRED, as "extent" is for XEXTENT_ROW below: a series called
// "100%" or "100 %" is a series (decided 2026-12-18). With it optional, a pane round
// trip took that series for the denominator row, dropped it and shifted every
// later colour. dataToSheet always writes "100%=".
const HUNDRED_ROW = /^100\s*%\s*=$/i;
// "extent" is REQUIRED: scatter/bubble use a series literally named "X"
// (layout/scatter.ts matches /^x$/i), and a lenient pattern here silently ate it
// into the Mekko-only xExtent field on every pane round-trip. dataToSheet only
// ever writes the full "X extent", so nothing legitimate depends on the short form.
const XEXTENT_ROW = /^x\s*extent$/i;

// Every Gantt row whose values are calendar positions — the same set layoutGantt
// feeds through its time scale (core/layout/gantt.ts). With only start/end/
// milestone here, re-opening your own calendar Gantt showed the raw epoch day
// ("20494") where you had typed "2026-02-10", so the row could only be edited in
// epoch days. "% complete" and "After" are NOT dates and stay out.
// Declared in `core/format.ts` beside `parseDateToken`, because the engine now
// needs the same answer: a config authored anywhere but this grid — the skill, a
// hand-written JSON, a POWERCHART_CONFIG tag — was losing its dates in silence.

/**
 * An epoch-day value as "YYYY-MM-DD", or null when it is not a calendar day.
 *
 * `new Date(v * 86400000).toISOString()` THROWS RangeError past the Date range,
 * and a Gantt row can hold anything a cell can: an epoch-second or -millisecond
 * timestamp pasted from an export, or a typo. The exception escaped through
 * applyConfig into the template/selection change listeners, so the chart never
 * loaded and nothing was reported. Values that survive Date but leave its
 * four-digit-year window ("20260105" → "+057440-04-…") are equally unusable, so
 * the check is on the rendered string, not on the number.
 */
function isoDay(v: number): string | null {
  if (!Number.isFinite(v) || Math.abs(v) > 1e8) return null;
  const d = new Date(v * 86400000);
  if (Number.isNaN(d.getTime())) return null;
  const s = d.toISOString().slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : null;
}

/**
 * Reorder series so every stack group is contiguous, keeping the chart the same.
 *
 * The grid can only say which series stack together by putting them NEXT TO each
 * other and separating groups with a blank row — so a group interrupted in the
 * series list, `stack: [0, 1, 0]`, cannot be written down at all. `dataToSheet`
 * emitted a separator whenever the stack changed from the previous series and
 * `sheetToData` then renumbered by separator count, so [0,1,0] came back as
 * [0,1,2]: two columns became three, and merely loading such a chart into the
 * pane restructured it on the next update.
 *
 * Grouping by first appearance draws the identical chart — within a group the
 * paint order is unchanged, and groups keep the column order they already had —
 * so this loses nothing except an ordering the sheet was never able to express.
 * `undefined` counts as group 0, which is what `sheetToData` assigns it anyway.
 *
 * Idempotent, and returns the SAME object when nothing needs moving, so a caller
 * can lean on identity.
 */
export function contiguousStacks(data: ChartData): ChartData {
  if (!data.series.some((s) => s.stack != null)) return data;
  const groups = new Map<number, ChartData["series"]>();
  for (const s of data.series) {
    const key = s.stack ?? 0;
    const bucket = groups.get(key);
    if (bucket) bucket.push(s);
    else groups.set(key, [s]);
  }
  const series = [...groups.values()].flat();
  return series.every((s, i) => s === data.series[i]) ? data : { ...data, series };
}

/**
 * A label cell, ALWAYS as a string — the same coercion `normalizeConfig` runs.
 *
 * `SheetModel.cells` is declared `string[][]` and every reader leans on it:
 * `sheetToData` calls `.trim()` on the name cell, `transposeSheet` calls
 * `.startsWith("=")`, and `mountDatasheet` writes the cell into an input's
 * `value`. `dataToSheet` is the only place a ChartData becomes a SheetModel and
 * it TRUSTED `Series.name: string` — which a config arriving as JSON is under no
 * obligation to honour.
 *
 * A series written as `{ "values": [1, 2, 3] }` is the case that matters, and it
 * is not exotic. `src/core/chart.ts` calls it "the obvious way to write a
 * single-series chart" and repairs it; `valueExtent` carries its own note about
 * the skill writing exactly that into a POWERCHART_CONFIG tag and was repaired
 * too. THE PANE WAS THE CALL SITE MISSED: `s.name` arrived as `undefined`, the
 * grid showed the literal word "undefined" under the series, and
 * `currentConfig()` then died on `undefined.trim()` inside `sheetToData` — so
 * the preview read "Could not render", and Insert, Update chart, Save template,
 * Copy link and JSON export every one failed, on a chart the engine, the SVG
 * preview and the skill's own .pptx all render correctly. Opening such a chart
 * from its shape tag ("Edit selected chart") is the primary way in.
 *
 * Categories are coerced for the same reason — `["2022"]` written as `[2022]` is
 * the other obvious thing an author does — so the SheetModel this returns really
 * does hold strings. A no-op on any label that already is one, so a well-formed
 * config produces a byte-identical grid.
 */
// A name or category is text. A hand-edited config can hold anything there, and String({}) is
// "[object Object]" in the grid, the swatch captions and the drawn axis; only text-like values are shown.
const cellText = (v: unknown): string =>
  typeof v === "string" ? v : typeof v === "number" || typeof v === "boolean" ? String(v) : "";

export function dataToSheet(input: ChartData): SheetModel {
  // Cut to what a chart holds (sheet-budget.ts), not to what the grid mounts: the grid shows a window of the sheet.
  const data = contiguousStacks(clipChartData(input));
  const cells: string[][] = [["", ...data.categories.map(cellText)]];
  const numRow = (name: string, values: (number | null)[]) => [
    name,
    ...data.categories.map((_, i) => (values[i] == null ? "" : String(values[i]))),
  ];
  if (data.hundredPercent) cells.push(numRow("100%=", data.hundredPercent));
  if (data.xExtent) cells.push(numRow("X extent", data.xExtent));
  let prevStack: number | undefined;
  for (const s of data.series) {
    // Blank separator row between stack groups (clustered-stacked round trip).
    //
    // Normalised with `?? 0`, which is what `contiguousStacks` above and
    // `sheetToData` below both do. Comparing the RAW values instead meant a
    // boundary next to a series with no `stack` was never written: a config of
    // `[{name:"Plan"}, {name:"Actual", stack:1}]` — the ordinary way to write a
    // two-group clustered-stacked chart, since the first group needs no marker
    // — came back out of the grid with both stacks gone, and drew ONE stacked
    // column where the author had two side by side.
    const stack = s.stack ?? 0;
    if (prevStack != null && stack !== prevStack) {
      cells.push(Array.from({ length: data.categories.length + 1 }, () => ""));
    }
    prevStack = stack;
    // Calendar Gantt round trip: show epoch-day values as ISO dates again.
    const name = cellText(s.name);
    const asDate = data.dates && GANTT_DATE_ROW.test(name.trim());
    const values = data.categories.map((_, i) => {
      const v = s.values[i];
      return v == null ? "" : ((asDate ? isoDay(v) : null) ?? String(v));
    });
    // An UNNAMED series with nothing in range would be a fully blank row, which
    // is the stack separator: it read back as a split between its neighbours
    // and the series was gone. Its name cell says so instead (EMPTY_NAME).
    const nameCell = name.trim() === "" && values.every((v) => v === "") ? EMPTY_NAME : name;
    cells.push([
      nameCell,
      // One cell per CATEGORY, as `numRow` above already does. Walking the
      // values instead produced a row shorter than the header whenever a series
      // carried fewer values than there are categories — and `mountDatasheet`
      // renders one input per cell, so those categories had no cell at all:
      // nothing to type in, and `handleNav`'s ArrowRight with nowhere to go.
      // The data a user could not reach was the data they most likely opened
      // the sheet to fill in.
      //
      // A date row cell that is not a representable day falls back to its raw
      // number, which round-trips as a number rather than taking the load down.
      ...values,
    ]);
  }
  return { cells };
}

/**
 * The fractional epoch days of a calendar Gantt, per series, for the pane to keep.
 *
 * The grid shows a Gantt date cell as its ISO day and `sheetToData` reads that
 * day back whole, so `19723.5` came out of a pane round trip as `19723`: opening
 * a chart and applying it moved every bar that did not start at midnight.
 *
 * THE FRACTION CANNOT STAY IN THE CELL. Written as the bare number it reads back
 * exactly, but a bare number is not a date to `sheetToData`, so a plan whose
 * dates are all fractional came back with `dates` unset and a calendar timeline
 * turned into a plain numeric one — one defect swapped for a worse. Written as a
 * date-time the cell would have to be read for its time of day, which
 * `parseDateToken` refuses on purpose (a cell names a whole day, the same on
 * every machine) and which cannot hold an arbitrary fraction exactly anyway. So
 * the cell keeps its ISO day, `dates` is still found the way it always was, and
 * the fraction waits in `seriesMeta[i].days`, indexed by category, beside the
 * other things the sheet cannot carry.
 *
 * `undefined` for a series with nothing to keep, so a whole-day Gantt allocates
 * nothing and its pane state is byte-identical to before.
 */
export function fractionalDays(data: ChartData): ((number | null)[] | undefined)[] {
  return data.series.map((s) => {
    if (!data.dates || !GANTT_DATE_ROW.test(cellText(s.name).trim())) return undefined;
    const days = data.categories.map((_, i) => {
      const v = s.values[i];
      return v != null && !Number.isInteger(v) && isoDay(v) != null ? v : null;
    });
    return days.some((d) => d != null) ? days : undefined;
  });
}

/**
 * Give back the fractions `fractionalDays` set aside, in place, to every cell that
 * still shows the day it was written as.
 *
 * Both halves are checked against the SHEET, not trusted: the value read must be
 * the kept day's floor, and the cell text must still be that day's ISO text. So a
 * cell the user retyped to another day is read as typed (the same day typed
 * again cannot be told from an untouched cell), a raw number typed over it is not mistaken
 * for it, and a kept fraction that has drifted out of step with its column can
 * only fail to apply — never apply to a cell that is not its own.
 */
export function restoreFractionalDays(
  data: ChartData,
  sheet: SheetModel,
  metas: ({ days?: (number | null)[] } | undefined)[],
): void {
  if (!metas.some((m) => m?.days)) return;
  const rows = sheet.cells.map((_, r) => r).filter((r) => isSeriesRow(sheet.cells, r));
  data.series.forEach((s, i) => {
    const days = metas[i]?.days;
    const row = sheet.cells[rows[i]];
    if (!days || !row || !GANTT_DATE_ROW.test(s.name.trim())) return;
    days.forEach((d, c) => {
      if (d != null && s.values[c] === Math.floor(d) && (row[c + 1] ?? "").trim() === isoDay(d)) s.values[c] = d;
    });
  });
}

/**
 * The category names `sheetToData` gives its chart, read from the header row alone. The colour pickers of a
 * violin or a box plot are one per category (4096 of them at the cap) and are brought level after every draw,
 * and they read the names through `sheetToData`, which parsed every cell of the sheet to hand back a header.
 */
export function categoriesOf(sheet: SheetModel): string[] {
  const head = sheet.cells[0] ?? [];
  // `""` is how a series with no name and no values keeps its row (see `EMPTY_NAME`), and
  // transposing carries that cell into the header row, where it would otherwise be a
  // category literally called two quote marks.
  return Array.from({ length: Math.max(0, head.length - 1) }, (_, i) => {
    const c = head[i + 1] ?? `Cat ${i + 1}`;
    return c.trim() === EMPTY_NAME ? "" : c;
  });
}

/**
 * `sheetToData`, and what it can say about the cells it read as gaps. `textCells` counts the DATA cells of the series rows that
 * hold no number (text such as "n/a", an error such as #N/A, TRUE/FALSE): a gap in the chart, as documented, and the Excel page's note says how many. Not
 * counted: a blank cell, a label (row 1, column A), a formula (`=...`, its own answer), the words the data accepts (a waterfall's
 * "total", a percent, a date, a thousands-grouped number), or a cell past the length a data cell may have.
 */
export interface SheetReadReport {
  textCells: number;
}

/**
 * A cell the number reader refused is a text cell the user may not know about, unless it is the documented "text, not a formula" gap:
 * a text cell that starts with "=" reaches the sheet with the apostrophe the Excel bridge puts in front of it (`cellText`).
 */
const countsAsTextCell = (raw: string): boolean => !raw.startsWith("'=");

/** The note's two sentences, said by the Excel page after a read and by the pane after a paste. Said only when there are some. */
export const TEXT_CELLS_ONE =
  "1 data cell holds no number (text, an error such as #N/A, or TRUE/FALSE) and was read as empty.";
export const TEXT_CELLS_MANY =
  "{n} data cells hold no number (text, errors such as #N/A, or TRUE/FALSE) and were read as empty.";

/**
 * How many of the value cells a paste WROTE hold no number: the rule of `SheetReadReport.textCells`, asked of the cells of `grid` landed at
 * (`row`, `col`) in `cells`, and of those alone (a ragged block leaves the cells of its corner as they were). Not counted: a blank, a label,
 * a formula, a cell too long, a cell of the "100%=" or "X extent" row (`sheetToData` reads those rows without a tally), and, on a waterfall,
 * a total token (`e`, `=`, `σ`: the only kind that takes them as totals).
 */
export function countTextCells(
  cells: string[][],
  grid: string[][],
  row: number,
  col: number,
  waterfall: boolean,
): number {
  let n = 0;
  grid.forEach((line, dr) => {
    const r = row + dr;
    const name = (cells[r]?.[0] ?? "").trim();
    if (r < 1 || HUNDRED_ROW.test(name) || XEXTENT_ROW.test(name)) return;
    for (let dc = 0; dc < line.length; dc++) {
      const c = col + dc;
      const raw = c < 1 ? "" : (cells[r]?.[c] ?? "").trim();
      if (raw === "" || raw.length > MAX_DATA_CELL_CHARS || (waterfall && isTotalToken(raw))) continue;
      if (raw.startsWith("=") && raw.length > 1) continue;
      if (!Number.isFinite(rawCellValue(raw).n) && countsAsTextCell(raw)) n++;
    }
  });
  return n;
}

/**
 * How many of the formulas typed or pasted into the cells `[row, row + rows) x [col, col + cols)` give no number (the chart reads
 * them as gaps). A formula over blank cells is 0, as in Excel, so it is not counted; the average of nothing is.
 */
export function countNoNumberFormulas(cells: string[][], row: number, col: number, rows: number, cols: number): number {
  const formula = formulaReader(cells);
  let n = 0;
  for (let r = Math.max(1, row); r < row + rows && r < cells.length; r++)
    for (let c = Math.max(1, col); c < col + cols && c < (cells[r]?.length ?? 0); c++) {
      const raw = (cells[r][c] ?? "").trim();
      if (raw.startsWith("=") && raw.length > 1 && raw.length <= MAX_DATA_CELL_CHARS && formula(raw.slice(1)) === null)
        n++;
    }
  return n;
}

/** How many formulas name a cell that is gone, without those in row or column `at`. */
export function countLostReferences(cells: string[][], axis?: "row" | "col", at?: number): number {
  const counts = (t: string, r: number, c: number) => at !== (axis === "row" ? r : c) && /^\s*=.*#REF!/.test(t ?? "");
  return cells.reduce((n, row, r) => n + row.filter((t, c) => counts(t, r, c)).length, 0);
}

export function sheetToData(sheet: SheetModel, waterfallTotals?: Set<number>, report?: SheetReadReport): ChartData {
  const [head = [], ...rows] = sheet.cells;
  const nCats = Math.max(0, head.length - 1);
  const categories = categoriesOf(sheet);
  let sawDate = false;
  const formula = formulaReader(sheet.cells);
  const parseRow = (r: string[], catIdxTotals?: Set<number>, tally?: SheetReadReport) =>
    Array.from({ length: nCats }, (_, i) => {
      const raw = (r[i + 1] ?? "").trim();
      if (raw === "") return null;
      // A data cell this long is no number, date or formula (formulas are read to `MAX_FORMULA_LENGTH`, below it): a gap.
      if (raw.length > MAX_DATA_CELL_CHARS) return null;
      if (catIdxTotals && isTotalToken(raw)) {
        catIdxTotals.add(i);
        return 0;
      }
      if (raw.startsWith("=") && raw.length > 1) {
        return formula(raw.slice(1));
      }
      // A trailing percent sign is stripped the same way the thousands separator
      // is: Excel copies a percent-formatted cell as its DISPLAYED text ("35%"),
      // so a pasted share table — the canonical source for a 100%/stacked chart
      // — arrives percent-suffixed. Calendar dates (Gantt timelines) become days
      // since the epoch. Both live in rawCellValue, which formulas read too.
      const { n, date } = rawCellValue(raw);
      if (!Number.isFinite(n)) {
        // A text cell of the sheet that starts with "=" reaches here with the apostrophe the Excel bridge puts in front of it (`cellText`):
        // the documented "text, not a formula" gap, which is not counted as a cell the user may not know about.
        if (tally && countsAsTextCell(raw)) tally.textCells++;
        return null;
      }
      if (date) sawDate = true;
      return n;
    });

  let hundredPercent: (number | null)[] | undefined;
  let xExtent: (number | null)[] | undefined;
  const series: ChartData["series"] = [];
  // Blank rows split stacks (think-cell's clustered-stacked convention).
  let stack = 0;
  let usedStacks = false;
  rows.forEach((r) => {
    // `?? ""`, matching every other cell read in this function (`r[0] ?? ""`,
    // `r[i + 1] ?? ""`, `head[i + 1] ?? …`). This one read raw and was the line
    // the non-string series name above died on; a SheetModel crosses a module
    // boundary, so the reader defends itself as its siblings already do.
    const blank = r.every((c) => (c ?? "").trim() === "");
    if (blank) {
      if (series.length) {
        stack++;
        usedStacks = true;
      }
      return;
    }
    const name = (r[0] ?? "").trim();
    if (HUNDRED_ROW.test(name)) {
      hundredPercent = parseRow(r);
    } else if (XEXTENT_ROW.test(name)) {
      xExtent = parseRow(r);
    } else {
      // AN EMPTY NAME CELL STAYS EMPTY, and this used to invent
      // `Series ${n}` here. That is the right answer for a LABEL and the wrong
      // one for DATA: this value is written back into the config, into the
      // POWERCHART_CONFIG shape tag and into a saved template.
      //
      // A series authored as `{ "values": [1, 2] }` has no name, the engine
      // normalises it to `""`, and `buildChart` draws no series label for it —
      // so a chart opened in the pane and re-inserted came back carrying
      // "Series 1" / "Series 2" printed beside the bars that had never had a
      // name. A round trip may not add ink.
      //
      // Both callers that wanted the placeholder keep it at their own door,
      // where it stays a display string: `seriesCaptions` (the colour
      // swatch captions) and `src/excel/excel.ts` (a spreadsheet range whose
      // column A is blank). The two grid buttons that add a row never relied on
      // it — "+ Row" and the paste-grown row both SEED the name cell, for the
      // separate reason that a fully blank row is the stack separator.
      series.push({ name: seriesNameOfCell(name), values: parseRow(r, waterfallTotals, report), stack });
    }
  });
  if (!usedStacks) for (const s of series) delete s.stack;
  return { categories, series, hundredPercent, xExtent, dates: sawDate || undefined };
}

/**
 * The names `sheetToData` gives its series, read without a single value. The
 * colour swatch captions want only these, synchronously on every keystroke, and
 * reading them through `sheetToData` parsed every cell to do it: 19ms a keystroke
 * on a 20-series sheet of 1000 categories, before the debounced render parses it
 * all again. The rows are skipped exactly as `sheetToData` skips them, which
 * fix-p3-datasheet.test.ts checks against it.
 */
export function seriesNamesOf(sheet: SheetModel): string[] {
  const [, ...rows] = sheet.cells;
  const names: string[] = [];
  rows.forEach((r) => {
    if (r.every((c) => (c ?? "").trim() === "")) return;
    const name = (r[0] ?? "").trim();
    if (HUNDRED_ROW.test(name) || XEXTENT_ROW.test(name)) return;
    names.push(seriesNameOfCell(name));
  });
  return names;
}

/** Swap rows and columns (think-cell's Transpose): series become categories. */
export function transposeSheet(sheet: SheetModel): SheetModel {
  const rows = sheet.cells.length;
  const cols = Math.max(0, maxOf(sheet.cells.map((r) => r.length)));
  const cells = Array.from({ length: cols }, (_, c) =>
    Array.from({ length: rows }, (_, r) => {
      const v = sheet.cells[r][c] ?? "";
      // A label (row 0, column 0) is text, never evaluated; its place is a label's place after the swap too.
      return r > 0 && c > 0 && isFormulaText(v) ? transposeFormula(v) : v;
    }),
  );
  return { cells };
}

/**
 * A row/column edit that MOVES data, reported so the caller can carry its own
 * per-series and per-category state along.
 *
 * `state.seriesColors` / `state.seriesMeta` in the pane are positional, and the
 * grid buttons spliced rows in and out without telling anyone: every series
 * below the edit picked up its neighbour's colour and combo type, so a routine
 * datasheet edit silently changed what the chart drew. "reset" is a transpose,
 * after which no positional mapping survives.
 */
export type SheetStructureChange =
  | {
      kind: "series-insert" | "series-remove" | "category-insert" | "category-remove";
      index: number;
      /** A column edit: `pointColumns` of the sheet BEFORE the splice (the grid reports after it). */
      points?: boolean[];
      /** A series edit: the sheet's series names with the row in them, `index` its place. The engine numbers nodes by what it draws (`carriedRowRoles`). */
      names?: string[];
    }
  /** A transpose: the counts and the series rows of the sheet before (`from`) and after (`to`), by sheet row. */
  | { kind: "reset"; series?: number; categories?: number; from?: boolean[]; to?: boolean[] }
  /** No row came or went, but a name changed: which rows the engine draws may have (`was` the names before, `names` after). */
  | { kind: "series-roles"; names: string[]; was: string[] }
  /** A paste that brought another first category and its numbers: a new sheet, though no row or column moved. */
  | { kind: "replace" }
  /** A typed cell or a paste changed which columns are scatter points (`pointColumns` before and after). */
  | { kind: "points"; from: boolean[]; to: boolean[] };

/**
 * Which categories are a scatter or bubble point (have both an X and a Y), by category, or undefined when the sheet has no X or no Y
 * row. Read off the cells as they are NOW: a column edit says it BEFORE it splices, because the label numbers count these.
 */
export function pointColumns(cells: string[][]): boolean[] | undefined {
  const names = seriesNamesOf({ cells });
  if (!names.some((n) => /^x$/i.test(n)) || !names.some((n) => /^y$/i.test(n))) return undefined;
  const data = sheetToData({ cells });
  const row = (re: RegExp) => data.series.find((r) => re.test(r.name.trim()))?.values ?? [];
  const xs = row(/^x$/i);
  const ys = row(/^y$/i);
  return data.categories.map((_, c) => xs[c] != null && ys[c] != null);
}

/**
 * How many SERIES rows precede sheet row `row` — i.e. the series index a row
 * edit at that row lands on. Blank separator rows and the "100%=" / "X extent"
 * rows are not series, so a raw row number is not a series number.
 */
export function seriesIndexOfRow(cells: string[][], row: number): number {
  let n = 0;
  for (let r = 1; r < Math.min(row, cells.length); r++) {
    const cs = cells[r] ?? [];
    if (cs.every((c) => (c ?? "").trim() === "")) continue;
    const name = (cs[0] ?? "").trim();
    if (HUNDRED_ROW.test(name) || XEXTENT_ROW.test(name)) continue;
    n++;
  }
  return n;
}

/** Whether sheet row `row` is itself a series row (see seriesIndexOfRow). */
function isSeriesRow(cells: string[][], row: number): boolean {
  const cs = cells[row];
  if (!cs || row < 1) return false;
  if (cs.every((c) => (c ?? "").trim() === "")) return false;
  const name = (cs[0] ?? "").trim();
  return !HUNDRED_ROW.test(name) && !XEXTENT_ROW.test(name);
}

/** Which sheet rows are series rows right now, by sheet row. */
export const seriesRows = (cells: string[][]): boolean[] => cells.map((_, r) => isSeriesRow(cells, r));

/**
 * TELL THE OWNER ABOUT EVERY ROW AN EDIT TURNED INTO A SERIES, OR OUT OF ONE.
 *
 * `onStructure` was fired by the +/- Row, +/- Column and Transpose buttons and by
 * nothing else — but a plain keystroke and a paste can change how many series the
 * sheet has just as well. A fully blank row is `sheetToData`'s stack separator,
 * so typing one character into the separator `dataToSheet` writes between two
 * stacks makes it a series, and clearing a series row's last cell makes it a
 * separator. The pane's `seriesColors` / `seriesMeta` are indexed by SERIES, and
 * nobody had told them: every series below the edit took its neighbour's colour,
 * combo type, pattern and scenario (a line overlay drew as a column). Pasting a
 * block whose blank row lands on a series row did the same.
 *
 * The same event the buttons raise, for the same reason — and raised in sheet
 * order, because each splice shifts the series index of every row below it. The
 * `index` is therefore counted in the sheet AS IT NOW STANDS above the row, which
 * is where the owner's arrays are by the time it applies this one.
 *
 * A row the edit appended is a row that "was" not a series. Rows never go away
 * under an edit (only the row buttons delete them, and they report for
 * themselves). "− Column" deletes none but can blank one, so it asks here too.
 *
 * `namesBefore` (`seriesNamesOf` before the edit) gives a row that stopped being a series its real name, so the
 * engine knows whether it drew it, and lets a rename that flips what the engine draws (Error, Target, Band) be told.
 */
export function reportRowFlips(
  was: boolean[],
  cells: string[][],
  onStructure: (change: SheetStructureChange) => void,
  namesBefore?: string[],
): void {
  let index = 0;
  let before = 0;
  let flipped = false;
  const names = seriesNamesOf({ cells });
  for (let r = 1; r < cells.length; r++) {
    const is = isSeriesRow(cells, r);
    if (was[r] && !is) {
      flipped = true;
      const gone = namesBefore?.[before] ?? "";
      onStructure({ kind: "series-remove", index, names: [...names.slice(0, index), gone, ...names.slice(index)] });
    } else if (!was[r] && is) {
      flipped = true;
      onStructure({ kind: "series-insert", index, names });
    }
    if (is) index++;
    if (was[r]) before++;
  }
  if (!flipped && namesBefore && rolesMayDiffer(namesBefore, names))
    onStructure({ kind: "series-roles", names, was: namesBefore });
}

/** Whether a rename changes which rows ANY kind takes out: clustered (Error, Target), waterfall (Target only), line (and Band). */
function rolesMayDiffer(was: string[], names: string[]): boolean {
  if (was.length !== names.length || was.every((n, i) => n === names[i])) return false;
  return (["clustered", "waterfall", "line"] as const).some((kind) => {
    const before = carriedRowRoles(kind, was);
    return carriedRowRoles(kind, names).some((r, i) => r !== before[i]);
  });
}

/**
 * Splice a new, empty series row into the grid at `at`; returns the series index it lands on.
 *
 * Seeds the name cell: a FULLY blank row is sheetToData's stack separator, so "+ Row" used to
 * split a stacked chart into two stacks before the user had typed anything. A placeholder name
 * (unique, so it cannot collide with an existing series) reads as a new empty series instead.
 */
export function insertSeriesRow(cells: string[][], at: number): number {
  const used = new Set(cells.map((r) => (r[0] ?? "").trim()));
  let n = at;
  while (used.has(`Series ${n}`)) n++;
  const si = seriesIndexOfRow(cells, at);
  cells.splice(
    at,
    0,
    cells[0].map((_, i) => (i === 0 ? `Series ${n}` : "")),
  );
  return si;
}

/**
 * Say which columns an edit made a scatter point or took out of the points, so a label nudge (numbered among the points) follows its
 * point. `was` is `pointColumns` before the edit; a sheet with no X or no Y row, before or after, has no numbering to follow.
 */
export function reportPointFlips(
  was: boolean[] | undefined,
  cells: string[][],
  onStructure: (change: SheetStructureChange) => void,
): void {
  const now = was && pointColumns(cells);
  if (!was || !now) return;
  // A paste may add columns, which were no points before.
  const differs = Array.from({ length: Math.max(was.length, now.length) }, (_, c) => !!was[c] !== !!now[c]);
  if (differs.includes(true)) onStructure({ kind: "points", from: was, to: now });
}

/** `edit`, run over `cells`, with the points it made or unmade reported (`reportPointFlips`) unless `wanted` is false. */
export function reportingPointFlips<T>(
  cells: string[][],
  onStructure: (change: SheetStructureChange) => void,
  edit: () => T,
  wanted = true,
): T {
  // `pointColumns` reads the whole sheet: skipped when nothing is listening for the points (`followsPoints`).
  const was = wanted ? pointColumns(cells) : undefined;
  const out = edit();
  reportPointFlips(was, cells, onStructure);
  return out;
}

/** One cell edited by hand, reporting any row it turned into (or out of) a series, and any column it made a point or not. */
export function editCell(
  cells: string[][],
  ri: number,
  ci: number,
  text: string,
  onStructure: (change: SheetStructureChange) => void,
  tracksPoints = true,
): void {
  const was = seriesRows(cells);
  const namesBefore = seriesNamesOf({ cells });
  reportingPointFlips(
    cells,
    onStructure,
    () => {
      cells[ri][ci] = text;
      reportRowFlips(was, cells, onStructure, namesBefore);
    },
    tracksPoints,
  );
}

/** A blank column at `at`: the cells, the formulas that point past it, and the owner's per-category lists. */
export function insertColumn(cells: string[][], at: number, onStructure: (change: SheetStructureChange) => void): void {
  const points = pointColumns(cells);
  cells.forEach((r) => r.splice(at, 0, ""));
  shiftFormulas(cells, { axis: "col", op: "insert", at });
  onStructure({ kind: "category-insert", index: at - 1, points });
}
