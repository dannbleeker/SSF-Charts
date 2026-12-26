/**
 * The sheet's formulas: A1-style references and the evaluator that reads them.
 *
 * `evaluateFormula` / `formulaReader` and everything they lean on: the reference patterns, the nesting, length and
 * cell-read budgets, and the range cache. A formula is read, never run as code. Moving or transposing a formula's
 * references when the sheet changes shape is `sheet-formula-shift.ts`.
 *
 * Moved out of datasheet.ts unchanged. The range cache and the budgets are per evaluation pass, built in this module.
 */

import { maxOf, minOf } from "../core/agg";
import { rawCellValue } from "./cell-number";

// --- Formulas ----------------------------------------------------------------

/** Column letters → 0-based index (A=0, Z=25, AA=26 …). */
function colIndex(letters: string): number {
  let v = 0;
  for (const ch of letters.toUpperCase()) v = v * 26 + (ch.charCodeAt(0) - 64);
  return v - 1;
}

/** 0-based index → column letters (0=A, 25=Z, 26=AA …), colIndex's inverse. */
export function colLetters(index: number): string {
  let s = "";
  for (let i = index; i >= 0; i = Math.floor(i / 26) - 1) s = String.fromCharCode(65 + (i % 26)) + s;
  return s;
}

/**
 * The grid's rows and columns must address the SAME number of cells, or a
 * transpose cannot be total — a row with no column to become is a reference the
 * sheet is unable to write down.
 *
 * They did not. Rows went to 999 (`[0-9]{1,3}` in every reference pattern) and
 * columns stopped at ZZ (`[A-Za-z]{1,2}`, index 701), so `=SUM(B2:B999)` — the
 * whole-column sum an Excel user types without thinking, and one this engine
 * evaluates correctly — came back from Transpose as `=SUM(B2:ALK2)`, three
 * letters, which no pattern here matches. The formula silently evaluated to
 * nothing and the total column went BLANK. Exactly the failure transposeFormula
 * was written to prevent, arriving from the other side: it is not enough for the
 * reference to MOVE correctly, the destination has to be sayable.
 *
 * So columns read three letters, and are capped at the index a row can become.
 * Rows now read four digits, because the grid holds 4096 categories below its
 * header (row 4097) and `SUM(A1:A1000)` was no formula at all; both spaces are
 * therefore 0..4096 (three letters reach FNT and beyond), which makes the swap total: every
 * reference this parser accepts transposes to one it also accepts, and
 * transposing twice is the identity.
 */
const LAST_INDEX = 4096;
/**
 * One A1-style reference — two capture groups, shared by the evaluator's three
 * patterns and by `transposeFormula`, so the two cannot drift apart. That they
 * match the SAME set of references is what the totality above rests on.
 *
 * The trailing `(?![0-9])` makes it a whole token rather than a prefix of one.
 * `A1000` used to match its first four characters: the evaluator read "A100",
 * choked on the leftover "0" and answered null, while the transposer rewrote
 * that prefix and left the digit behind — so `=A1000` came back as `=CV10`, a
 * real cell holding a real number where there had been a blank. Wrong in the
 * worse direction than blank.
 *
 * An optional `$` before the letters and before the digits (`$B$2`, `B$2`, `$B2`) is
 * Excel's "absolute" marker. It changes nothing about WHICH cell is meant, only
 * how Excel moves the reference when it is copied, so the evaluator ignores it and
 * `transposeFormula` carries it along. The `$`s are not capture groups, so the
 * groups the evaluator reads stay the letters and the digits.
 */
const REF = "\\$?([A-Za-z]{1,3})\\$?([0-9]{1,4})(?![0-9])";
/** The patterns the evaluator reads a token with, built once: a sheet at the cap reads millions. */
const REF_AT = new RegExp(`^${REF}`);
const RANGE_AT = new RegExp(`^${REF}:${REF}`);
const ONE_REF_AT = new RegExp(`^${REF}\\s*(?=[,)])`);
/** A reference's cell, or null when it is outside the address space above, or in a row 0. */
export function refCell(letters: string, digits: string): { row: number; col: number } | null {
  const col = colIndex(letters);
  const row = Number(digits) - 1;
  return col > LAST_INDEX || row > LAST_INDEX || row < 0 ? null : { row, col };
}

/**
 * How many levels deep one evaluation may go: parentheses, unary minus, function
 * calls and the hop from a formula to the cell it names, all counted together.
 *
 * Excel itself stops a formula at 64 nested levels; this is eight times that,
 * because a chain of cells each naming the one before ("=B2+C2", a running total
 * across a year of daily categories) costs a level per cell and is ordinary. What
 * it is NOT is unbounded. The parser is recursive descent and every level is a
 * handful of stack frames, so 3,000 "(" — a string nobody types, and one a paste
 * can carry — threw "Maximum call stack size exceeded" out of `sheetToData`, and
 * from there out of `currentConfig`, `renderPreview` and every action that builds
 * the config: one cell took the pane's preview and Insert down until it was cleared.
 */
const MAX_NESTING = 500;

/** The levels one formula's text may open before each further one is charged to the pass: every ordinary formula is under it. */
const FREE_STEPS = 16;

/** The end of one operand, whitespace, the start of another: a formula with no operator between two tokens. */
const ADJACENT_OPERANDS = /[0-9A-Za-z_.$)%]\s+[0-9A-Za-z_.$(]/;

/** A run of signs or opening parentheses that cannot be parsed within `MAX_NESTING` levels. */
const TOO_DEEP_RUN = /[+-]{501,}|\({500,}/;

/** Thrown from deep inside the parser to unwind it, and caught at `evaluateFormula`'s door. */
class FormulaTooDeep extends Error {}

/**
 * The longest formula read, in characters. A cell past it reads as no value, the
 * way a formula that does not parse does. The formula's own length is the lever
 * for everything below: a 1.1 KB cell naming a large range a hundred times is
 * 1.6 million cell reads, and a thousand of them took 48 seconds, synchronously,
 * from a chart tag, a template, a JSON import or a link.
 */
const MAX_FORMULA_LENGTH = 1000;

/**
 * How much UNCACHED work one pass (one `formulaReader`, one `evaluateFormula`)
 * may do, in units: a plain cell evaluated for the first time is one (a formula
 * cell, which is also parsed, eight and more); walking a range's new cells is a
 * quarter of a unit per cell it covers (most are cache hits and a hit is cheap);
 * naming a range already walked is one unit, and folding it with a function it
 * has not been folded with is a thirty-second (an eighth when it is one of several arguments). Past the budget
 * every formula of the pass reads as no value.
 *
 * It used to charge a range by its size up front AND each non-blank cell again
 * inside `cellNumeric`, hits included, against 1,000,000. A sheet of shares
 * (`B2/SUM(B$2:B$301)` down 300 rows and across 10 series) spent it re-reading
 * one column, and 1,337 of its 3,000 formulas came back blank; two 900-row
 * running totals lost 387. Work that is memoised is not work, so it is not charged
 * like it, and the budget is sized so that a sheet at the engine's cap (4096
 * categories x 256 series) whose formulas are ordinary - totals, shares, running
 * totals - evaluates in full (`test/formula-read-budget.test.ts`). What it still
 * stops is the hostile sheet: every unit is a handful of microseconds of real
 * work at most, so a hostile pass is bounded to a few seconds (about twice what a
 * full sheet at the cap costs) whatever the formulas say; it was not bounded at
 * all while each deep cell's fallback walk was handed a fresh budget.
 */
const MAX_CELL_READS = 3_000_000;

/** A range covering at least this many cells is remembered by its bounds; smaller ones are cheaper to walk again. */
const RANGE_CACHE_MIN = 64;

/** Thrown when a pass has read `MAX_CELL_READS` cells. */
class FormulaOverBudget extends Error {}

/** What a pass has spent. One per `formulaReader` or `evaluateFormula` call. */
interface ReadBudget {
  reads: number;
}

/** A whole number with no separator, sign dressing or leading zero: `rawCellValue` reads it as itself. */
const PLAIN_INTEGER = /^(?:0|-?[1-9]\d{0,14})$/;

/** The index of the last column any row reaches, or -1 for an empty sheet. */
export function lastColumnOf(cells: string[][]): number {
  let n = -1;
  for (const row of cells) if (row.length - 1 > n) n = row.length - 1;
  return n;
}

/** A walked range: the cells' values and, like a cell, how deep the walk of them could go. */
interface RangeEntry {
  values: (number | null)[];
  height: number;
  /** What SUM, AVG, MIN and MAX of the whole range came to, once asked: a share names the same total on every row. */
  folded?: Map<string, number>;
  /** The last row it reaches: a longer range down the same columns starts from it. */
  rEnd: number;
}

/**
 * What a pass remembers of the ranges it has walked.
 *
 * `exact` answers the same range again (a share's `SUM(B$2:B$301)`, named by
 * every row). `frontier` holds the longest range walked down each set of
 * columns, which a longer one extends instead of walking again: a running total
 * (`SUM(B$2:B2)`, `SUM(B$2:B3)`, ...) is then linear in its length and not
 * quadratic. `cells` counts the values both maps hold, and both are cleared together
 * when it passes the bound.
 */
interface RangeCache {
  exact: Map<string, RangeEntry>;
  frontier: Map<string, RangeEntry>;
  cells: number;
}

/** The most values `RangeCache` keeps in `exact` and `frontier` together: a running total's every prefix is a different range. */
const RANGE_CACHE_CELLS = 4_000_000;

function newRangeCache(): RangeCache {
  return { exact: new Map(), frontier: new Map(), cells: 0 };
}

/** Charge `n` cell reads to the pass; unwinds it when the budget is gone. */
function charge(ctx: EvalContext, n: number): void {
  ctx.budget.reads += n;
  if (ctx.budget.reads > MAX_CELL_READS) throw new FormulaOverBudget();
}

/**
 * What parsing a top-level formula costs, in budget units: one per 32 characters, so a formula short
 * enough to be ordinary is free and the 3,000,000 units bound the text a pass parses. A formula that reads
 * no cell (`=+-+-...`, a run of commas, a run of junk) used to cost nothing here, however many were pasted.
 * A formula read as a CELL is charged in `cellNumeric`, with its read.
 */
function chargeParse(ctx: EvalContext, expr: string): void {
  charge(ctx, expr.length >> 5);
}

/** A cell's value, and what walking to it costs. */
interface MemoEntry {
  v: number;
  /**
   * At least as many levels as a walk from this cell could go below it, however
   * much of its graph that walk finds cached: every level its own walk reached,
   * and every cached cell it met charged at that cell's own height. An upper
   * bound, which is all `formulaReader` needs to know an answer is the one a
   * formula walked alone gives (see there).
   */
  height: number;
}

/**
 * Shared state for one formula evaluation pass: cycle guard, value cache, nesting
 * budget. One pass is one top-level formula; the cache may outlive it and serve
 * the formulas after it (`formulaReader`), the cycle guard and budget may not.
 */
interface EvalContext {
  visiting: Set<number>;
  memo: Map<number, MemoEntry>;
  /** The ranges this pass has walked, by their bounds: see `rangeValues`. */
  ranges: RangeCache;
  /** Levels in use right now — see `MAX_NESTING`. */
  depth: number;
  /** The deepest level this pass could reach, cached cells charged their height. */
  peak: number;
  /** The cell reads this pass may still make: see `MAX_CELL_READS`. */
  budget: ReadBudget;
  /** The last column any row of the sheet reaches, read once: a range clamps to it. */
  lastCol: number;
}

/** Whether a cell's text is a formula: the evaluator trims it, so a leading space (" =B2*2") is no reason to treat it as text. */
export const isFormulaText = (text: string): boolean => text.trim().startsWith("=");

/** Numeric value of a cell, following "=" formulas with cycle protection. */
function cellNumeric(cells: string[][], row: number, col: number, ctx: EvalContext, met?: Set<number>): number {
  // A number, not a string: this is the innermost call of every formula and a
  // 4096 x 256 sheet makes a million of them. Rows and columns are both below 2^16.
  const key = row * 65536 + col;
  // Memoised: the cycle guard is added before a descent and removed after, so a
  // formula naming the same cell twice re-walked its whole subtree twice, and a
  // chain of such cells cost 2^depth evaluations — a ~25-row sheet froze the
  // pane for minutes, on the UI thread, on every debounced keystroke.
  //
  // EVERY ANSWER IS CACHED, A NaN INCLUDED. This used to cache finite values
  // alone, "because a NaN can come from a cycle, and a cycle's answer depends on
  // the path that reached it". Which cell REPORTS the cycle does depend on the
  // path; the value does not. A cell that reaches a cell still waiting above it
  // sits on a cycle with it, and NaN runs through every operator and function
  // here (`minOf` and `maxOf` carry it, SUM and AVG add it, `*` and `/` keep it),
  // so that cell is NaN however it is entered. What the finite-only rule threw
  // away was every NaN that is NOT a cycle's: a text cell ("TBD", "n/a") or an
  // error token ("#DIV/0!") is NaN on every path. A chain where each cell names
  // the one before TWICE ("=B2+B2*0.05") with such a cell at its root was
  // re-walked 2^depth times again — 7 seconds at 20 columns and doubling, on the
  // UI thread, on every keystroke, including the ones that typed the text into
  // the first cell — and so was a chain that ends in a cycle.
  //
  // A HIT COSTS NOTHING TO WALK BUT IS CHARGED ITS HEIGHT, so `peak` stays an
  // upper bound on how deep this formula would go walked alone: see
  // `formulaReader`, which is what the bound is for.
  //
  // ONCE PER FORMULA (`met`, the cells this formula's text has already named).
  // Walked alone, a cell named a second time in the same formula is a cache hit
  // there too, so it reaches no deeper. Charged again, `=B2+(B2*0.05)` added
  // two levels a hop where a walk alone adds one: past column 250 every balance
  // fell back to a fresh walk, and the row cost n^2 again.
  const hit = ctx.memo.get(key);
  if (hit !== undefined) {
    if (!met?.has(key)) {
      const reach = ctx.depth + hit.height;
      if (reach > ctx.peak) ctx.peak = reach;
      met?.add(key);
    }
    return hit.v;
  }
  if (ctx.visiting.has(key)) return NaN; // circular reference
  const raw = (cells[row]?.[col] ?? "").trim();
  // Only a cell that is actually evaluated is work: a memo hit above is not. A
  // formula is parsed as well as read, which costs several times a number.
  charge(ctx, raw.startsWith("=") ? 8 + (raw.length >> 5) : 1);
  let v: number;
  let height = 0;
  if (raw === "") {
    v = 0;
  } else if (raw.startsWith("=")) {
    const entry = ctx.depth;
    const outerPeak = ctx.peak;
    ctx.peak = entry;
    ctx.visiting.add(key);
    v = evaluateWith(cells, raw.slice(1), ctx) ?? NaN;
    ctx.visiting.delete(key);
    height = ctx.peak - entry;
    ctx.peak = Math.max(outerPeak, ctx.peak);
  } else {
    // A non-numeric NON-blank cell (text, an error token) is not a value — NaN
    // propagates as an error, the same stance parseRow takes when it returns
    // null for the same cell in place. (A BLANK cell stays 0 above, so SUM still
    // treats gaps as zero — Excel's convention.) The old silent 0 meant a stray
    // "n/a" in a referenced cell vanished into a computed total.
    // A plain whole number is the same in every locale: skip the reading of dressings.
    v = PLAIN_INTEGER.test(raw) ? Number(raw) : rawCellValue(raw).n;
  }
  ctx.memo.set(key, { v, height });
  met?.add(key);
  return v;
}

/**
 * Evaluate a spreadsheet formula against the datasheet: A1-style refs
 * (row 1 = the category header row), + - * / ( ), and SUM/AVG (also AVERAGE)/MIN/MAX
 * over ranges like B2:E2. Returns null on parse errors, cycles, or a formula
 * nested deeper than `MAX_NESTING` — never throws on the shape of the text.
 */
export function evaluateFormula(cells: string[][], expr: string): number | null {
  return evaluateAlone(cells, expr, { reads: 0 });
}

/**
 * One formula walked alone (a fresh cache, so nothing another formula walked
 * shortens it) and charged to `budget`. `formulaReader` falls back to this for
 * a formula that goes deeper than `MAX_NESTING`, and passes ITS budget: with a
 * fresh one per fallback, three hundred deep cells each re-walked a heavy shared
 * subtree for free and took 36 seconds.
 */
function evaluateAlone(cells: string[][], expr: string, budget: ReadBudget): number | null {
  const ctx: EvalContext = {
    visiting: new Set(),
    memo: new Map(),
    ranges: newRangeCache(),
    depth: 0,
    peak: 0,
    budget,
    lastCol: lastColumnOf(cells),
  };
  try {
    chargeParse(ctx, expr);
    return evaluateWith(cells, expr, ctx);
  } catch (err) {
    if (err instanceof FormulaOverBudget) return null;
    // The whole evaluation is refused, not just the level that ran out: a cell
    // reached through a chain that is too deep would answer differently from a
    // shorter one, and unwinding at once also stops the re-walk that a partial
    // answer would invite. What it returns is what any formula it cannot read does.
    if (err instanceof FormulaTooDeep) return null;
    throw err;
  }
}

/**
 * `evaluateFormula` for many formulas over one unchanging sheet, answering
 * exactly what each answers alone, without walking again what an earlier one
 * walked. The reader must not outlive an edit to `cells`.
 *
 * ONE CACHE PER SHEET, because one per formula made a running total cost n^2:
 * every cell of a 365-day cumulative row re-walked the row before it, about
 * 200ms of every keystroke. What a shared cache cannot share is the REFUSAL: a
 * formula walked alone is refused once it goes `MAX_NESTING` levels deep, and
 * with the cell before it cached, the 600th cell of a 900-cell chain is two
 * levels deep. So each walk carries an upper bound on the depth it would reach
 * alone (`peak`, cached cells charged their `height`), and:
 *  - a finite answer whose bound is within the limit is the lone walk's answer:
 *    values do not depend on the path (see `cellNumeric`), and the lone walk
 *    cannot go deeper than the bound;
 *  - anything else, which is only ever a formula at or past the limit, is asked
 *    again the old way, alone.
 * The first version charged only cells another formula had cached, and took a
 * cell's height from a walk where its deep descendant was already a free hit:
 * hundreds of levels short, so it answered cells the lone walk refuses and
 * refused one it answers. fix-k4-pane-data-in.test.ts holds those sheets.
 */
export function formulaReader(cells: string[][]): ((expr: string) => number | null) & { held: () => number } {
  const memo = new Map<number, MemoEntry>();
  const ranges = newRangeCache();
  const budget: ReadBudget = { reads: 0 };
  const lastCol = lastColumnOf(cells);
  const read = (expr: string): number | null => {
    // A spent budget answers nothing, however cheap the formula: see `MAX_CELL_READS`.
    if (budget.reads > MAX_CELL_READS) return null;
    const ctx: EvalContext = { visiting: new Set(), memo, ranges, depth: 0, peak: 0, budget, lastCol };
    let v: number | null;
    try {
      chargeParse(ctx, expr);
      v = evaluateWith(cells, expr, ctx);
    } catch (err) {
      if (err instanceof FormulaOverBudget) return null;
      if (!(err instanceof FormulaTooDeep)) throw err;
      // Not walked again alone: the lone walk goes through every level this one did (a cached cell only
      // shortens a walk), so it is refused at the same place. Walking it again was a second full parse.
      return null;
    }
    return v === null || ctx.peak <= MAX_NESTING ? v : evaluateAlone(cells, expr, budget);
  };
  // How many values the range cache holds right now (a list both maps share counts once): what a test bounds.
  const held = () => {
    const lists = new Set<(number | null)[]>();
    for (const e of [...ranges.exact.values(), ...ranges.frontier.values()]) lists.add(e.values);
    let n = 0;
    for (const l of lists) n += l.length;
    return n;
  };
  return Object.assign(read, { held });
}

// A blank cell in a range is `null`, not 0: Excel's MIN/MAX/AVG ignore empty
// cells (only SUM treats them as 0, which it still does below). Distinguish a
// blank from a real 0 by looking at the raw cell before cellNumeric coerces it.
// Rows and columns the SHEET actually has. A reference past the end reads as
// blank, so clamping to the grid keeps the answer of MIN, MAX and AVG (which
// ignore blanks) and only stops the walk being as large as the reference someone
// typed; a range wholly outside the sheet holds no cell at all, and `foldParts`
// answers SUM of it with 0, as Excel does. `=SUM(A1:ZZ999)`
// is 702 x 999 cells, and it did not merely take a while: it threw
// "Maximum call stack size exceeded" out of `sheetToData`, through
// `currentConfig`, and into the pane's live preview. One typed cell.
function rangeValues(cells: string[][], ctx: EvalContext, met: Set<number>, m: RegExpExecArray): RangeEntry {
  const lastRow = cells.length - 1;
  const lastCol = ctx.lastCol;
  const c1 = colIndex(m[1]);
  const r1 = Number(m[2]) - 1;
  const c2 = colIndex(m[3]);
  const r2 = Number(m[4]) - 1;
  const rStart = Math.max(0, Math.min(r1, r2));
  const cStart = Math.max(0, Math.min(c1, c2));
  const rEnd = Math.min(Math.max(r1, r2), lastRow);
  const cEnd = Math.min(Math.max(c1, c2), lastCol);
  const size = Math.max(0, rEnd - rStart + 1) * Math.max(0, cEnd - cStart + 1);
  // A range walked before is answered from what it held (its cells do not change
  // inside a pass) for a sixty-fourth of a unit a cell; the depth it reached
  // when it was walked is carried over, so the nesting bound stays an upper one.
  const key = size >= RANGE_CACHE_MIN ? `${rStart},${cStart},${rEnd},${cEnd}` : undefined;
  const seen = key === undefined ? undefined : ctx.ranges.exact.get(key);
  if (seen) {
    charge(ctx, 1);
    if (ctx.depth + seen.height > ctx.peak) ctx.peak = ctx.depth + seen.height;
    return seen;
  }
  // A longer range down the same columns as one walked before starts from it.
  const down = key === undefined ? undefined : `${rStart},${cStart},${cEnd}`;
  const prior = down === undefined ? undefined : ctx.ranges.frontier.get(down);
  const cols = Math.max(0, cEnd - cStart + 1);
  // Longer than this one: its first rows ARE this range (the values run row by row).
  const from = prior && prior.rEnd < rEnd ? prior : undefined;
  const out: (number | null)[] = from ? from.values.slice() : prior ? prior.values.slice(0, size) : [];
  const first = from ? from.rEnd + 1 : prior ? rEnd + 1 : rStart;
  // What is carried over is a sixty-fourth of a unit a cell; the walk of new
  // cells an eighth, blank ones included; every cell in it that is not yet
  // known is charged again, once, by `cellNumeric`.
  charge(ctx, Math.ceil(out.length / 64) + Math.ceil((Math.max(0, rEnd - first + 1) * cols) / 4));
  const entry = ctx.depth;
  const outerPeak = ctx.peak;
  ctx.peak = entry;
  for (let r = first; r <= rEnd; r++)
    for (let c = cStart; c <= cEnd; c++)
      out.push((cells[r]?.[c] ?? "").trim() === "" ? null : cellNumeric(cells, r, c, ctx, met));
  const height = Math.max(ctx.peak - entry, prior?.height ?? 0);
  ctx.peak = Math.max(outerPeak, ctx.peak, entry + height);
  if (key !== undefined && down !== undefined) {
    const made: RangeEntry = { values: out, height, rEnd };
    // Full: start again rather than stop remembering. What is asked for NOW is
    // what is likely to be asked again (a running total's old prefixes are not).
    const front = !prior || prior.rEnd < rEnd;
    if (ctx.ranges.cells + out.length * 2 > RANGE_CACHE_CELLS) {
      ctx.ranges.exact.clear();
      ctx.ranges.frontier.clear();
      ctx.ranges.cells = 0;
    }
    ctx.ranges.exact.set(key, made);
    ctx.ranges.cells += out.length;
    if (front) {
      ctx.ranges.frontier.set(down, made);
      ctx.ranges.cells += out.length;
    }
    return made;
  }
  return { values: out, height, rEnd };
}

/**
 * An overflow or a division by zero is an error where it happens (NaN, as a text cell or a cycle already is): Infinity carried on
 * through MIN, MAX, a division or a comparison and came out as a number, where Excel says #DIV/0! or #NUM!.
 */
const finite = (v: number): number => (Number.isFinite(v) ? v : NaN);

/**
 * SUM, AVG, MIN or MAX of the values a function's arguments came to.
 */
function fold(name: string, args: (number | null)[]): number {
  if (!args.length) return NaN;
  // SUM counts a blank range cell as 0 (Excel convention); MIN/MAX/AVG ignore
  // it — an all-negative range with a gap must not report a max of 0.
  if (name === "SUM") return finite(args.reduce((a: number, b) => a + (b ?? 0), 0));
  const nums = args.filter((v): v is number => v != null);
  if (!nums.length) return NaN;
  if (name === "AVG") return finite(nums.reduce((a, b) => a + b, 0) / nums.length);
  // Folded, not spread, for the same reason as the append above: a big
  // enough range makes `Math.min(...nums)` an argument list. Folded with the
  // two-argument `Math.min`/`Math.max` (`minOf`/`maxOf`) and not a hand-written
  // comparison, because only those carry a NaN through. `b < a ? b : a` is
  // false whenever either side is NaN, so a text cell ("n/a" is NaN to
  // `cellNumeric`) survived only as the FIRST argument and was dropped in any
  // other position — and a cycle, which also arrives as NaN, came back as the
  // other argument: `MIN(5,B2)` in B2 was 5 while `MIN(B2,5)` was a cycle.
  // SUM and AVG have always failed on the same cells.
  return name === "MIN" ? minOf(nums) : maxOf(nums);
}

/**
 * A function over what its arguments came to: the one range it names, folded
 * once and remembered (a share names the same total on every row), or the
 * arguments laid end to end.
 */
function foldParts(name: string, parts: (RangeEntry | number | null)[], ctx: EvalContext): number {
  const only = parts.length === 1 && typeof parts[0] === "object" && parts[0] !== null ? parts[0] : undefined;
  if (only) {
    const known = only.folded?.get(name);
    if (known !== undefined) {
      charge(ctx, 1);
      return known;
    }
    charge(ctx, Math.ceil(only.values.length / 32));
    const v = name === "SUM" && !only.values.length ? 0 : fold(name, only.values);
    (only.folded ??= new Map()).set(name, v);
    return v;
  }
  const args: (number | null)[] = [];
  for (const part of parts) {
    if (part !== null && typeof part === "object") {
      charge(ctx, Math.ceil(part.values.length / 8));
      for (const v of part.values) args.push(v);
    } else args.push(part);
  }
  // SUM of ranges that hold no cell (all outside the sheet) is 0, as SUM of blanks is; SUM() itself is no formula.
  return name === "SUM" && parts.length && !args.length ? 0 : fold(name, args);
}

/** `evaluateFormula` on a context that a cell's own formula continues, so the nesting budget is shared. */
function evaluateWith(cells: string[][], expr: string, ctx: EvalContext): number | null {
  if (expr.length > MAX_FORMULA_LENGTH) return null;
  // Whitespace separates tokens: two operands with nothing but space between them (`1 2`, `B2 3`) are a
  // formula with a missing operator, not the one number or reference the space would otherwise glue together.
  if (ADJACENT_OPERANDS.test(expr)) return null;
  const s = expr.replace(/\s+/g, "");
  // A run of more signs or opening parentheses than the nesting cap is refused before it is parsed: each one
  // is a level (the first sign of a run may be a binary operator, and the operand after the run is one more).
  if (TOO_DEEP_RUN.test(s)) throw new FormulaTooDeep();
  let i = 0;
  /** The cells this formula has named so far: see `cellNumeric`. */
  const met = new Set<number>();
  /** The levels this formula's own text has opened: see `factor`. */
  let steps = 0;

  const ref = () => {
    const m = REF_AT.exec(s.slice(i));
    if (!m) return null;
    // Not advanced past a reference outside the address space: `factor` then
    // takes its unparseable-token branch, which is what such a token got when
    // the pattern was two letters wide and could not match it at all.
    const at = refCell(m[1], m[2]);
    if (!at) return null;
    i += m[0].length;
    return cellNumeric(cells, at.row, at.col, ctx, met);
  };
  function expr0(): number {
    let v = term();
    while (s[i] === "+" || s[i] === "-") {
      const op = s[i++];
      const r = term();
      v = finite(op === "+" ? v + r : v - r);
    }
    return v;
  }
  function term(): number {
    let v = factor();
    while (s[i] === "*" || s[i] === "/") {
      const op = s[i++];
      const r = factor();
      v = finite(op === "*" ? v * r : v / r);
    }
    return v;
  }
  // Every recursion in this parser — unary minus, a parenthesis, a function's
  // argument, the hop into another cell's formula — passes through `factor`, so
  // that is the one place the levels are counted.
  function factor(): number {
    if (++ctx.depth > MAX_NESTING) throw new FormulaTooDeep();
    // The parse work of a formula that reads nothing: a thousand characters of `(`, `1+`, `,` or `-(` is
    // hundreds of levels, each worth a microsecond or two (more the deeper it is) and each otherwise free.
    if (++steps > FREE_STEPS) charge(ctx, 1 + (ctx.depth >> 6));
    if (ctx.depth > ctx.peak) ctx.peak = ctx.depth;
    try {
      let v = factorAt();
      // A trailing percent sign is Excel's postfix operator: `10%` is 0.1, and so is
      // `(5+5)%` or `B2%`. It binds tighter than `*`, so `=B2*10%` is B2 times 0.1.
      while (s[i] === "%") {
        i++;
        v /= 100;
      }
      return v;
    } finally {
      ctx.depth--;
    }
  }
  function factorAt(): number {
    if (s[i] === "-") {
      i++;
      return -factor();
    }
    // Excel reads a unary plus (`=+B2`, `=B2*+C2`) as no sign at all.
    if (s[i] === "+") {
      i++;
      return factor();
    }
    if (s[i] === "(") {
      i++;
      const v = expr0();
      // An unclosed group is as unreadable as an unopened `)`: both leave the formula unbalanced.
      if (s[i] !== ")") return NaN;
      i++;
      return v;
    }
    const fn = /^(SUM|AVERAGE|AVG|MIN|MAX)\(/i.exec(s.slice(i));
    if (fn) {
      i += fn[0].length;
      // What the arguments came to: a range's entry (not copied), or one value.
      const parts: (RangeEntry | number | null)[] = [];
      while (i < s.length && s[i] !== ")") {
        const range = RANGE_AT.exec(s.slice(i));
        if (range) {
          i += range[0].length;
          // Appended, never spread. `push(...values)` passes one argument per
          // value, so a range wider than the engine's argument limit overflows
          // the stack — the crash above arrived here, not in the walk.
          parts.push(rangeValues(cells, ctx, met, range));
        } else {
          // A BARE cell reference must contribute the cell's EMPTINESS, not
          // expr0()'s 0 — otherwise MIN/MAX/AVG over comma-separated args counted a
          // blank as a real 0 while the range form correctly ignores it, so
          // =MIN(B2,C2,D2) returned 0 where =MIN(B2:D2) returned 10.
          const one = ONE_REF_AT.exec(s.slice(i));
          const at = one && refCell(one[1], one[2]);
          if (one && at) {
            i += one[0].length;
            const { row: rr, col: cc } = at;
            parts.push((cells[rr]?.[cc] ?? "").trim() === "" ? null : cellNumeric(cells, rr, cc, ctx, met));
          } else {
            parts.push(expr0());
          }
        }
        if (s[i] === ",") i++;
      }
      if (s[i] !== ")") return NaN; // the argument list ran off the end: an unclosed call
      i++;
      const name = fn[1].toUpperCase() === "AVERAGE" ? "AVG" : fn[1].toUpperCase();
      return foldParts(name, parts, ctx);
    }
    // An exponent (`1e1`, `1E-3`, `2.5e+2`) is part of the literal. The reference patterns already refuse an
    // `E5` that follows a digit, so `1E5` was never a cell; it was an unreadable token.
    // "5." is a number, as in Excel.
    const num = /^(?:[0-9]+\.?[0-9]*|\.[0-9]+)(?:[eE][+-]?[0-9]+)?/.exec(s.slice(i));
    if (num) {
      i += num[0].length;
      return finite(Number(num[0]));
    }
    const r = ref();
    if (r != null) return r;
    i++;
    return NaN;
  }

  const result = expr0();
  return i >= s.length && Number.isFinite(result) ? result : null;
}
