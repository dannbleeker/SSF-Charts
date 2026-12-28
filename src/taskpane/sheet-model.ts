/**
 * The datasheet's model: `SheetModel` (raw cell text), its two-way translation to and from `ChartData`, and the
 * edits that change its shape (rows and columns inserted and removed, transpose) with the `SheetStructureChange`
 * events the owner uses to carry its per-series and per-category state along. No DOM.
 */

import type { ChartData } from "../core/types";
import { carriedRowRoles } from "../core/chart";
import { MAX_DATA_CELL_CHARS, GANTT_DATE_ROW } from "../core/format";
import { maxOf } from "../core/agg";
import { isTotalToken } from "../core/layout/waterfall";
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
  // A row whose only content was in this column turns blank, i.e. a stack separator: the owner must hear that series is gone.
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
 * The name cell of an unnamed series with no values: a fully blank row is the stack separator, so such a series needs a
 * mark. A series literally named `""` therefore reads back unnamed.
 */
const EMPTY_NAME = `""`;
const seriesNameOfCell = (cell: string | undefined): string => {
  const name = (cell ?? "").trim();
  return name === EMPTY_NAME ? "" : name;
};

/** think-cell's special datasheet rows, matched by row name. */
// The "=" is REQUIRED: a series called "100%" is a series, not the denominator row. dataToSheet always writes "100%=".
const HUNDRED_ROW = /^100\s*%\s*=$/i;
// "extent" is REQUIRED: scatter/bubble use a series literally named "X", which must not become the Mekko-only xExtent
// field. dataToSheet only ever writes "X extent".
const XEXTENT_ROW = /^x\s*extent$/i;

/**
 * An epoch-day value as "YYYY-MM-DD", or null when it is not a calendar day.
 *
 * `toISOString()` throws RangeError past the Date range, and a Gantt row can hold any number (an epoch-second
 * timestamp, a typo). A value inside the range can still leave the four-digit-year window, so the check is on the
 * rendered string.
 */
function isoDay(v: number): string | null {
  if (!Number.isFinite(v) || Math.abs(v) > 1e8) return null;
  const d = new Date(v * 86400000);
  if (Number.isNaN(d.getTime())) return null;
  const s = d.toISOString().slice(0, 10);
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : null;
}

/**
 * The order the sheet can hold series of these stacks in, as places in the list, or null when they stand in it. The sheet says which
 * series stack together only by putting them next to each other, split by a blank row, and numbers the stacks from the top, so
 * `[0, 1, 0]` and `[1, 0]` cannot be written. `undefined` counts as stack 0, as in `sheetToData`.
 */
export function stackOrder(stacks: (number | undefined)[]): number[] | null {
  const at = (i: number) => stacks[i] ?? 0;
  if (stacks.every((_, i) => i === 0 || at(i - 1) <= at(i))) return null;
  return stacks.map((_, i) => i).sort((a, b) => at(a) - at(b) || a - b);
}

/** The data in that order. A chart is opened through `withStacksInOrder`, which moves what names a series by its place as well. */
function contiguousStacks(data: ChartData): ChartData {
  const order = stackOrder(data.series.map((s) => s.stack));
  return order ? { ...data, series: order.map((i) => data.series[i]) } : data;
}

/**
 * A label cell, ALWAYS as a string. A config arriving as JSON may omit a series name (`{ "values": [1, 2, 3] }`) or
 * write a category as a number, and every reader of `SheetModel.cells` calls string methods on it. Only text-like
 * values are shown: String({}) would print "[object Object]".
 */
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
    // Blank separator row between stack groups. Compared as `?? 0`, not raw: a series with no `stack` is group 0, so
    // `[{name:"Plan"}, {name:"Actual", stack:1}]` needs a separator.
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
    // An unnamed series with nothing in range would be a blank row, i.e. a separator: mark it with EMPTY_NAME.
    const nameCell = name.trim() === "" && values.every((v) => v === "") ? EMPTY_NAME : name;
    cells.push([
      nameCell,
      // One cell per CATEGORY, so a series with fewer values than categories still has a cell to type in. A date cell
      // that is not a representable day keeps its raw number.
      ...values,
    ]);
  }
  return { cells };
}

/**
 * The fractional epoch days of a calendar Gantt, per series, for the pane to keep.
 *
 * The cell shows the ISO day, which reads back whole, so `19723.5` would lose its fraction. The fraction cannot stay
 * in the cell: a bare number is not a date, so `dates` would be lost and the timeline turn numeric. It waits in
 * `seriesMeta[i].days`, indexed by category.
 *
 * `undefined` for a series with nothing to keep.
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
 * Give back the fractions `fractionalDays` set aside, in place, to every cell that still shows the day it was written
 * as. Both the value read (the kept day's floor) and the cell text (that day's ISO text) are checked against the
 * sheet, so a retyped cell is read as typed, and a stale fraction can only fail to apply. The same day typed again
 * cannot be told from an untouched cell.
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

/** The category names `sheetToData` gives its chart, read from the header row alone (no cell is parsed). */
export function categoriesOf(sheet: SheetModel): string[] {
  const head = sheet.cells[0] ?? [];
  // A transpose carries an `EMPTY_NAME` cell into the header row, where it must not become a category called `""`.
  return Array.from({ length: Math.max(0, head.length - 1) }, (_, i) => {
    const c = head[i + 1] ?? `Cat ${i + 1}`;
    return c.trim() === EMPTY_NAME ? "" : c;
  });
}

/**
 * What `sheetToData` can say about the cells it read as gaps. `textCells` counts the data cells of the series rows that
 * hold no number (text such as "n/a", an error such as #N/A, TRUE/FALSE). Not counted: a blank, a label, a formula, the
 * words the data accepts (a waterfall total, a percent, a date, a thousands-grouped number), or a cell past
 * `MAX_DATA_CELL_CHARS`.
 */
export interface SheetReadReport {
  textCells: number;
}

/** A refused cell counts, unless it is the "text, not a formula" gap: the Excel bridge puts an apostrophe before a text cell that starts with "=". */
const countsAsTextCell = (raw: string): boolean => !raw.startsWith("'=");

/** The note's two sentences (`{n}` is the count), said only when there are some. */
export const TEXT_CELLS_ONE =
  "1 data cell holds no number (text, an error such as #N/A, or TRUE/FALSE) and was read as empty.";
export const TEXT_CELLS_MANY =
  "{n} data cells hold no number (text, errors such as #N/A, or TRUE/FALSE) and were read as empty.";

/**
 * How many of the value cells a paste WROTE hold no number: the rule of `SheetReadReport.textCells`, asked only of the
 * cells of `grid` landed at (`row`, `col`) in `cells`. Also not counted: the "100%=" and "X extent" rows (`sheetToData`
 * reads them without a tally), and, on a waterfall, a total token.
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
      // A data cell this long is no number, date or formula: a gap.
      if (raw.length > MAX_DATA_CELL_CHARS) return null;
      if (catIdxTotals && isTotalToken(raw)) {
        catIdxTotals.add(i);
        return 0;
      }
      if (raw.startsWith("=") && raw.length > 1) {
        return formula(raw.slice(1));
      }
      // rawCellValue strips a trailing percent sign (Excel copies a percent cell as its displayed text, "35%") and turns
      // calendar dates into epoch days.
      const { n, date } = rawCellValue(raw);
      if (!Number.isFinite(n)) {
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
    // `?? ""`: a SheetModel crosses a module boundary, so a missing cell is read as empty.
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
      // An empty name stays empty: this value is written back into the config and templates, and a "Series n"
      // placeholder would print a label the chart never had. A caller that wants one adds it for display.
      series.push({ name: seriesNameOfCell(name), values: parseRow(r, waterfallTotals, report), stack });
    }
  });
  if (!usedStacks) for (const s of series) delete s.stack;
  return { categories, series, hundredPercent, xExtent, dates: sawDate || undefined };
}

/**
 * The names `sheetToData` gives its series, read without parsing a value (cheap enough for every keystroke). The rows
 * are skipped exactly as `sheetToData` skips them; fix-p3-datasheet.test.ts checks it.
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
 * A row/column edit that MOVES data, reported so the caller can carry its positional per-series and per-category state
 * (colours, combo types) along. "reset" is a transpose, after which no positional mapping survives.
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

/** How many SERIES rows precede sheet row `row`, i.e. the series index a row edit there lands on (blank separators and the "100%=" / "X extent" rows are not series). */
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
 * Tell the owner about every row an edit turned into a series, or out of one.
 *
 * A keystroke or a paste can do it: a fully blank row is the stack separator, so typing into one makes it a series and
 * clearing a series row's last cell makes it a separator. The owner's arrays are indexed by series.
 *
 * Raised in sheet order, because each splice shifts the series index of every row below it: `index` is counted in the
 * sheet AS IT NOW STANDS above the row. A row the edit appended "was" not a series.
 *
 * `namesBefore` (`seriesNamesOf` before the edit) gives a row that stopped being a series its real name, so the engine
 * knows whether it drew it, and lets a rename that flips what the engine draws (Error, Target, Band) be told.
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
 * Seeds the name cell: a FULLY blank row is sheetToData's stack separator and would split a stacked chart. The
 * placeholder name is unique among the sheet's names.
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
function reportPointFlips(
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
