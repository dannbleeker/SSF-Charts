import { describe, expect, it } from "vitest";
import { evaluateFormula, formulaReader } from "../src/taskpane/sheet-formula";

/** A 401-row x 41-column sheet of numbers (a header row and column, then 400 x 40 values): B2:AO401 is the whole of it. */
function bigSheet(): string[][] {
  return Array.from({ length: 401 }, (_, r) =>
    Array.from({ length: 41 }, (_, c) => (r === 0 ? `h${c}` : c === 0 ? `c${r}` : String((r + c) % 7))),
  );
}

describe("the formula evaluator's work budget", () => {
  it("reads a formula past 1,000 characters as no value", () => {
    const cells = bigSheet();
    const ok = "=SUM(B2:B5" + ",1".repeat(300) + ")";
    const long = "=SUM(B2:B5" + ",1".repeat(500) + ")";
    expect(ok.length).toBeLessThan(1000);
    expect(long.length).toBeGreaterThan(1000);
    expect(evaluateFormula(cells, ok.slice(1))).not.toBeNull();
    expect(evaluateFormula(cells, long.slice(1))).toBeNull();
  });

  it("stops answering formulas once one sheet pass has spent its read budget", () => {
    const cells = bigSheet();
    // 30 whole-sheet ranges = about 480,000 reads per formula: the first fits, the third does not.
    const bomb = "SUM(" + "B2:AO401,".repeat(30) + "1)";
    expect(bomb.length).toBeLessThan(1000);
    const read = formulaReader(cells);
    const answers = Array.from({ length: 200 }, () => read(bomb));
    // Counted, not timed (a slow runner failed a limit of seconds): the budget ends the pass after a few formulas, and
    // nothing after that is worked out.
    const first = answers.indexOf(null);
    expect(answers[0], "the first formula is within budget").not.toBeNull();
    expect(first).toBeGreaterThan(0);
    expect(first, "the budget did not stop the pass early").toBeLessThan(100);
    expect(answers.slice(first).every((a) => a === null)).toBe(true);
  });

  it("answers an ordinary sheet in full: a row total per category and a running total", () => {
    const cells = bigSheet();
    const read = formulaReader(cells);
    for (let r = 2; r <= 400; r++) expect(read(`SUM(B${r}:AO${r})`), `row ${r}`).not.toBeNull();
    expect(read("SUM(B2:B401)")).not.toBeNull();
  });

  it("charges evaluateFormula afresh each call", () => {
    const cells = bigSheet();
    const bomb = "SUM(" + "B2:AO401,".repeat(30) + "1)";
    for (let k = 0; k < 4; k++) expect(evaluateFormula(cells, bomb), `call ${k}`).not.toBeNull();
  });
});
