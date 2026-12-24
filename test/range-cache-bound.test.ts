import { describe, expect, it } from "vitest";
import { formulaReader } from "../src/taskpane/sheet-formula";

/** A column letter for 0 -> A ... 256 -> IW. */
const col = (i: number): string => (i >= 26 ? col(Math.floor(i / 26) - 1) : "") + String.fromCharCode(65 + (i % 26));

describe("the range cache keeps a bounded number of values", () => {
  it("holds no more than its bound after two thousand ranges over 257 x 1,000 cells", () => {
    const cells = Array.from({ length: 1001 }, (_, r) =>
      Array.from({ length: 257 }, (_, c) => (r === 0 ? `C${c}` : "1")),
    );
    const read = formulaReader(cells);
    let n = 0;
    // Each pair of columns is a different set of columns, so each one is its own `frontier` entry.
    for (let a = 0; a < 257 && n < 2000; a++)
      for (let w = 4; w < 12 && n < 2000; w++, n++) read(`SUM(${col(a)}2:${col(Math.min(a + w, 256))}1001)`);
    expect(n).toBe(2000);
    expect(read.held()).toBeLessThanOrEqual(4_000_000);
  });
});
