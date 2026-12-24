import { describe, expect, it } from "vitest";
import { evaluateFormula, formulaReader } from "../src/taskpane/sheet-formula";
import { sheetToData } from "../src/taskpane/sheet-model";

/** A sheet of `rows` x `cols` cells, each the same formula text. */
function uniform(rows: number, cols: number, cell: string) {
  const head = ["", ...Array.from({ length: cols }, (_, i) => "c" + i)];
  const body = Array.from({ length: rows }, (_, r) => ["s" + r, ...Array.from({ length: cols }, () => cell)]);
  return { cells: [head, ...body] };
}

const sheet = [
  ["", "a", "b"],
  ["s", "1", "2"],
];

describe("formula parse work is charged to the pass's budget", () => {
  it("formulas that read no cell still spend the budget, so a pass of them is cut off", () => {
    // A thousand characters of junk reads nothing and used to cost nothing, however many there were.
    const read = formulaReader(sheet);
    const junk = "#".repeat(1000);
    for (let n = 0; n < 120_000; n++) read(junk);
    // The budget is spent: even a formula that is free to read now answers nothing.
    expect(read("1")).toBeNull();
  });

  it.each([
    ["a run of commas in SUM(...)", "SUM(" + ",".repeat(990) + ")", 8000],
    ["499 nested parentheses", "(".repeat(499) + "1" + ")".repeat(499), 4000],
    ["a thousand characters of 1+1+1+...", "1+".repeat(499) + "1", 8000],
  ])("%s: the levels the text opens are charged, so a pass of them is cut off", (_name, formula, times) => {
    const read = formulaReader(sheet);
    for (let n = 0; n < times; n++) read(formula);
    expect(read("1")).toBeNull();
  });

  it("an ordinary short formula is free", () => {
    const read = formulaReader(sheet);
    for (let n = 0; n < 200_000; n++) read("B2+C2");
    expect(read("B2+C2")).toBe(3);
  });

  it("a long run of signs is refused, and a run the nesting cap allows is still read", () => {
    expect(evaluateFormula(sheet, "+-".repeat(499) + "B2")).toBeNull(); // 998 signs
    expect(evaluateFormula(sheet, "-".repeat(501) + "5")).toBeNull();
    expect(evaluateFormula(sheet, "(".repeat(500) + "5" + ")".repeat(500))).toBeNull();
    expect(evaluateFormula(sheet, "+".repeat(499) + "5")).toBe(5);
    expect(evaluateFormula(sheet, "-".repeat(498) + "5")).toBe(5);
    expect(evaluateFormula(sheet, "(".repeat(499) + "5" + ")".repeat(499))).toBe(5);
    expect(evaluateFormula(sheet, "B2*" + "-".repeat(500) + "C2")).toBeNull();
    expect(evaluateFormula(sheet, "B2*" + "-".repeat(499) + "C2")).toBe(-2);
  });

  it("a refused deep formula is not parsed twice: the reader answers it without a second walk", () => {
    // Deep without being one run of signs, so the cheap refusal does not apply and the walk itself throws.
    const deep = "-(".repeat(300) + "B2" + ")".repeat(300);
    const read = formulaReader(sheet);
    expect(read(deep)).toBeNull();
    expect(read(deep)).toBeNull();
    expect(read("B2+C2")).toBe(3);
  });

  it("10,000 refused unary chains cost about what 10,000 plain formulas do, not a hundred times as much", () => {
    const hostile = uniform(25, 400, "=" + "+-".repeat(499) + "B2");
    const plain = uniform(25, 400, "=B2+C2");
    const time = (s: typeof hostile) => {
      let best = Infinity;
      for (let k = 0; k < 3; k++) {
        const t0 = performance.now();
        sheetToData(s);
        best = Math.min(best, performance.now() - t0);
      }
      return best;
    };
    const plainMs = time(plain);
    const hostileMs = time(hostile);
    // Measured against a same-size sheet in the same run, so machine load cancels out. It was a ratio
    // of well over a hundred; the allowance leaves room for a loaded machine.
    expect(hostileMs).toBeLessThan(plainMs * 25 + 100);
  }, 600000);
});
