/**
 * What a row of the datasheet is: a series, one of think-cell's special rows, or a blank row, which parts two stacks. The sheet's
 * reader and its notes ask here, so that a note counts the series the chart gets.
 */

// The "=" is REQUIRED: a series called "100%" is a series, not the denominator row. dataToSheet always writes "100%=".
export const HUNDRED_ROW = /^100\s*%\s*=$/i;
// "extent" is REQUIRED: scatter/bubble use a series literally named "X", which must not become the Mekko-only xExtent
// field. dataToSheet only ever writes "X extent".
export const XEXTENT_ROW = /^x\s*extent$/i;

/** Whether a row named so is one of the special rows, which hold no series. */
export const isSpecialRow = (name: string): boolean => HUNDRED_ROW.test(name) || XEXTENT_ROW.test(name);

/** `?? ""`: a SheetModel crosses a module boundary, so a missing cell is read as empty. */
export const isBlankRow = (row: string[]): boolean => row.every((c) => (c ?? "").trim() === "");

/** Whether sheet row `row` is a series row: neither the header, nor blank, nor special. */
export function isSeriesRow(cells: string[][], row: number): boolean {
  const cs = cells[row];
  return !!cs && row >= 1 && !isBlankRow(cs) && !isSpecialRow((cs[0] ?? "").trim());
}

/** How many SERIES rows precede sheet row `row`, i.e. the series index a row edit there lands on. */
export function seriesIndexOfRow(cells: string[][], row: number): number {
  let n = 0;
  for (let r = 1; r < Math.min(row, cells.length); r++) if (isSeriesRow(cells, r)) n++;
  return n;
}

/** The series the sheet holds or has rows ready for: a blank row counts, unless it parts two stacks. */
export function seriesRoomOf(cells: string[][]): number {
  let n = 0;
  let blanks = 0;
  for (let r = 1; r < cells.length; r++) {
    if (isBlankRow(cells[r])) blanks++;
    else if (isSeriesRow(cells, r)) {
      if (!n) n = blanks;
      n++;
      blanks = 0;
    }
  }
  return n + blanks;
}
