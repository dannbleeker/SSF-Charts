/**
 * Rewriting a formula's references when the sheet changes shape: a row or column inserted or removed, or the whole
 * sheet transposed. The reference grammar itself (`refCell`, `colLetters`) is in `sheet-formula.ts`.
 *
 * Moved out of datasheet.ts unchanged.
 */

import { colLetters, isFormulaText, refCell } from "./sheet-formula";

/**
 * Swap the row and column of every A1 reference in a formula. A cell at (r,c)
 * lands at (c,r) after a transpose, so each of its references has to make the
 * same move — carrying "=SUM(B2:B3)" over verbatim left it summing a different
 * set of cells, silently changing the very numbers the transpose preserves.
 */
export function transposeFormula(text: string): string {
  // The `$` markers belong to the ROW or COLUMN they were written on, and those swap,
  // so `$B2` (column fixed) becomes `B$2` (row fixed): the marker that stood in
  // front of the letters now stands in front of the digits, and back.
  // What stands before the reference is the first group, kept in the answer (`BEFORE_REF`).
  const absolute = new RegExp(`${BEFORE_REF}(\\$?)([A-Za-z]{1,3})(\\$?)([0-9]{1,4})(?![0-9])`, "g");
  return text.replace(
    absolute,
    (m, before: string, colAbs: string, letters: string, rowAbs: string, digits: string) => {
      // Left verbatim when the reference is outside the shared address space (see
      // LAST_INDEX): the parser does not accept it either, so moving it would turn
      // one unreadable reference into a different unreadable reference. Inside the
      // space the swap is total — a transposed reference always parses, and
      // transposing twice gives the text back.
      const at = refCell(letters, digits);
      return at ? `${before}${rowAbs}${colLetters(at.row)}${colAbs}${at.col + 1}` : m;
    },
  );
}

/**
 * What a reference reads as once the row or column it named was removed. The evaluator
 * does not know the token, so a formula holding it evaluates to nothing: a visible gap
 * rather than a number from some other cell.
 */
const REF_ERROR = "#REF!";

/**
 * What may stand before a reference, as the first group (none at the start): not a letter, digit, `$` or point. A lookbehind is not
 * parsed by Safari 16.3 and older, and this is the same test. The point is the number `1.E3`, whose `E3` is its exponent, not a cell.
 */
const BEFORE_REF = "(^|[^A-Za-z0-9$.])";

/** One row or column edit as the formulas see it: `at` is the 0-based row or column that moved. */
interface ShiftEdit {
  axis: "row" | "col";
  op: "insert" | "remove";
  at: number;
}

/** `n` after the edit, or null when the edit removed it. A range end keeps `lo`/`hi` (see shiftRange). */
function shiftIndex(n: number, edit: ShiftEdit): number | null {
  if (edit.op === "insert") return n >= edit.at ? n + 1 : n;
  if (n === edit.at) return null;
  return n > edit.at ? n - 1 : n;
}

/** One reference as text, rebuilt with the `$` markers it was written with. */
function refText(colAbs: string, col: number, rowAbs: string, row: number): string {
  return `${colAbs}${colLetters(col)}${rowAbs}${row + 1}`;
}

/**
 * The reference(s) at one match of `A1` or `A1:B2`, moved the way a spreadsheet moves them. A cell
 * named by a removed row or column becomes `#REF!`; a range loses only the part that was
 * removed and becomes `#REF!` when nothing of it is left. An insert inside a range widens it.
 * `$` anchors do NOT stop the move: they only govern copying, and this is not a copy.
 */
function shiftRange(m: RegExpExecArray, edit: ShiftEdit): string {
  const [, c1a0, l1, r1a0, d1, c2a0, l2, r2a0, d2] = m;
  let [c1a, r1a, c2a, r2a] = [c1a0, r1a0, c2a0, r2a0];
  let one = refCell(l1, d1);
  let two = l2 === undefined ? one : refCell(l2, d2);
  if (!one || !two) return m[0]; // outside the address space: left as the parser leaves it
  const along = edit.axis;
  // A range written end-first (`D2:B2`, `B4:B2`) means the same cells as `B2:D2`. The shift below reads the
  // first end as the start, so a reversed range lost its whole extent and became #REF!: its ends are put in
  // order first, and it is written back in that order.
  if (l2 !== undefined && one[along] > two[along]) {
    [c1a, r1a, c2a, r2a] = [c2a, r2a, c1a, r1a];
    [one, two] = [two, one];
  }
  const lo = shiftIndex(one[along], edit);
  let hi = shiftIndex(two[along], edit);
  let from = lo;
  if (edit.op === "remove") {
    // The ends of a range that is only PARTLY removed slide inwards: the start stays where the
    // next cell slid into it, the end steps back onto the last cell that is left.
    from = one[along] === edit.at ? edit.at : lo;
    if (two[along] === edit.at) hi = edit.at - 1;
    if (from === null || hi === null || hi < from) return REF_ERROR;
  }
  if (from === null || hi === null) return REF_ERROR;
  const a = edit.axis === "row" ? { row: from, col: one.col } : { row: one.row, col: from };
  const b = edit.axis === "row" ? { row: hi, col: two.col } : { row: two.row, col: hi };
  const first = refText(c1a, a.col, r1a, a.row);
  return l2 === undefined ? first : `${first}:${refText(c2a, b.col, r2a, b.row)}`;
}

/** A formula with every reference moved for one row or column edit (see `shiftRange`). */
function shiftFormula(text: string, edit: ShiftEdit): string {
  const ref = "(\\$?)([A-Za-z]{1,3})(\\$?)([0-9]{1,4})(?![0-9])";
  // `(?!\()` keeps a function name that ends in digits from being read as a cell.
  // The character before the reference (none at the start) is the first group and goes back as it was (`BEFORE_REF`).
  const re = new RegExp(`${BEFORE_REF}${ref}(?:\\:${ref})?(?!\\()`, "g");
  return text.replace(
    re,
    (whole: string, before: string, ...rest: unknown[]) =>
      before + shiftRange([whole.slice(before.length), ...rest] as unknown as RegExpExecArray, edit),
  );
}

/**
 * Move every reference in every formula of the grid for a row or column the grid just
 * inserted (`at` is where the new one stands) or removed (`at` is where it stood). Without
 * it the cells moved and their formulas did not: `=B2+C2` kept its text while B2 and C2
 * went elsewhere, and removing an unrelated column turned `=D2*2` into a self-reference.
 */
export function shiftFormulas(cells: string[][], edit: ShiftEdit): void {
  // Row 0 and column 0 are labels, which are never evaluated ("=C3 plan" is a name): they are not shifted either.
  for (let r = 1; r < cells.length; r++) {
    const row = cells[r];
    for (let c = 1; c < row.length; c++) {
      if (isFormulaText(row[c])) row[c] = shiftFormula(row[c], edit);
    }
  }
}
