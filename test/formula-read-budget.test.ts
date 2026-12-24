/**
 * The formula reader's work budget: wide enough for every ordinary sheet, tight
 * enough for a hostile one.
 *
 * A pass is bounded by UNCACHED work. A range's cells were charged by size up
 * front AND each non-blank cell again in `cellNumeric`, memo hits included, so a
 * sheet of shares (`B2/SUM(B$2:B$301)`, 3,000 of them) spent the budget on
 * re-reading one column and blanked 1,337 formulas. A cell is now charged once,
 * when it is first evaluated; a range is charged for its walk once, and a
 * repeat of it costs a fraction of that.
 */
import { describe, expect, it } from "vitest";
import { evaluateFormula, formulaReader } from "../src/taskpane/sheet-formula";

const colName = (c: number) => {
  let s = "";
  c++;
  while (c > 0) {
    const m = (c - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
};

describe("ordinary sheets evaluate in full", () => {
  it("300 categories x 10 series, each cell a share of its column total", () => {
    const rows = 300;
    const letters = "BCDEFGHIJK".split("");
    const cells: string[][] = [["", ...letters.map((c) => "S" + c)]];
    for (let r = 0; r < rows; r++) cells.push(["c" + r, ...letters.map((_, j) => String(1 + ((r * 7 + j) % 11)))]);
    const rd = formulaReader(cells);
    let nulls = 0;
    for (let r = 1; r <= rows; r++)
      for (const L of letters) if (rd(`${L}${r + 1}/SUM(${L}$2:${L}$${rows + 1})`) == null) nulls++;
    expect(nulls).toBe(0);
  });

  it("two 900-row running totals", () => {
    const rows = 900;
    const cells: string[][] = [];
    for (let r = 0; r < rows; r++) cells.push(["c" + r, String(1 + (r % 5)), String(2 + (r % 3))]);
    const rd = formulaReader(cells);
    let nulls = 0;
    for (let r = 1; r <= rows; r++) {
      if (rd(`SUM(B$1:B${r})`) == null) nulls++;
      if (rd(`SUM(C$1:C${r})`) == null) nulls++;
    }
    expect(nulls).toBe(0);
  });

  it("reads a row number past 999", () => {
    const cells: string[][] = Array.from({ length: 1200 }, (_, r) => ["c" + r, "1"]);
    expect(evaluateFormula(cells, "SUM(B1:B1000)")).toBe(1000);
    expect(evaluateFormula(cells, "B1200")).toBe(1);
    expect(formulaReader(cells)("SUM(B1:B1200)")).toBe(1200);
  });

  it("evaluates every formula of a sheet at the engine's cap (4096 categories x 256 series)", () => {
    const ROWS = 4097;
    const COLS = 257;
    const cells: string[][] = Array.from({ length: ROWS }, (_, r) =>
      Array.from({ length: COLS }, (_, c) => (r === 0 || c === 0 ? "h" : String(1 + ((r * 3 + c) % 9)))),
    );
    const rd = formulaReader(cells);
    const t0 = Date.now();
    const bad: string[] = [];
    const want = (expr: string, v: number | null) => {
      const got = rd(expr);
      if (got == null || (v !== null && Math.abs(got - v) > 1e-6)) bad.push(`${expr} -> ${got}`);
    };
    // A column total for every series, and a row total for every category.
    for (let c = 1; c < COLS; c++) want(`SUM(${colName(c)}2:${colName(c)}${ROWS})`, null);
    for (let r = 2; r <= ROWS; r++) want(`SUM(B${r}:${colName(COLS - 1)}${r})`, null);
    for (let r = 2; r <= ROWS; r++) want(`AVG(B${r}:${colName(COLS - 1)}${r})`, null);
    // Shares of the column total, for eight series.
    for (let c = 1; c <= 8; c++)
      for (let r = 2; r <= ROWS; r++) want(`${colName(c)}${r}/SUM(${colName(c)}$2:${colName(c)}$${ROWS})`, null);
    // A running total down two series.
    for (let r = 2; r <= ROWS; r++) {
      want(`SUM(B$2:B${r})`, null);
      want(`SUM(C$2:C${r})`, null);
    }
    const ms = Date.now() - t0;
    expect(bad.slice(0, 5)).toEqual([]);
    expect(rd(`SUM(B2:B${ROWS})`)).toBe(cells.slice(1).reduce((n, row) => n + Number(row[1]), 0));
    expect(ms).toBeLessThan(15000);
  }, 120000);
});

/**
 * The limits below are in units of the SAME work on the same machine, not in milliseconds: a slow CI runner under
 * coverage missed a 2,500 ms limit by 37 ms with nothing wrong, and the failed run kept a merged version from being
 * published. The best of three, because a pause can only make the unit larger.
 */
const costOf = (work: () => unknown): number => {
  let best = Infinity;
  for (let i = 0; i < 3; i++) {
    const t0 = performance.now();
    work();
    best = Math.min(best, performance.now() - t0);
  }
  return best;
};

describe("hostile sheets stay bounded", () => {
  it("a fan-out of deep cells does not re-walk a heavy shared subtree with a fresh budget each", () => {
    const ROWS = 1500;
    const COLS = 40;
    const cells: string[][] = Array.from({ length: ROWS }, () => Array.from({ length: COLS }, () => "1"));
    for (let r = 1; r < 480; r++) cells[r][1] = `=B${r}+1`;
    for (let r = 0; r < 45; r++) cells[r][2] = `=SUM(E${r + 1}:AN${r + 160})`;
    const deep = "=SUM(C1:C45)+" + "(".repeat(40) + "B480" + ")".repeat(40);
    for (let r = 700; r < ROWS; r++) cells[r][3] = deep;
    // One such cell read on a fresh reader. 300 of them cost 11 to 19 times that, and 300 times it when each walks alone.
    const one = costOf(() => formulaReader(cells)(deep.slice(1)));
    const read = formulaReader(cells);
    const t0 = performance.now();
    read("B480");
    for (let r = 700; r < 1000; r++) read(deep.slice(1));
    expect((performance.now() - t0) / one).toBeLessThan(80);
  }, 120000);

  it("many distinct whole-sheet ranges cost a bounded time", () => {
    const cells: string[][] = Array.from({ length: 400 }, (_, r) =>
      Array.from({ length: 40 }, (_, c) => String(r + c)),
    );
    // One sum of the whole sheet. The 9,000 ranges asked here cost 310 to 490 of them, and thousands with no limit.
    const one = costOf(() => formulaReader(cells)("SUM(A1:AN400)"));
    const rd = formulaReader(cells);
    const t0 = performance.now();
    for (let i = 0; i < 3000; i++) {
      const f = `SUM(A1:AN${400 - (i % 300)})+SUM(B1:AN${400 - (i % 299)})+SUM(C${1 + (i % 200)}:AN400)`;
      rd(f);
    }
    expect((performance.now() - t0) / one).toBeLessThan(1500);
  }, 60000);
});
