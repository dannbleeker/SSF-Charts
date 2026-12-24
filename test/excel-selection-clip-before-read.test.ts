// @vitest-environment jsdom
import { beforeAll, describe, expect, it, vi } from "vitest";

/**
 * A selection past what a chart holds (256 series + header row by 4096 categories + label column)
 * was loaded whole and run through cellText, sheetToData and JSON.stringify before the note said
 * the rest was ignored: 2000 x 1000 cost seconds and a 36 MB config. The host is now asked for the
 * size first and only for the top-left window of cells.
 */
let ROWS = 0;
let COLS = 0;
/** How many cells the host was asked to hand over (the sum of every `values` read). */
let cellsServed = 0;

class FakeRange {
  constructor(
    readonly r0 = 0,
    readonly c0 = 0,
    readonly rowCount = ROWS,
    readonly columnCount = COLS,
  ) {}
  address = "Sheet1!A1:ZZ9999";
  load() {}
  getCell(r: number, c: number) {
    return new FakeRange(this.r0 + r, this.c0 + c, 1, 1);
  }
  getBoundingRect(other: FakeRange) {
    return new FakeRange(this.r0, this.c0, other.r0 - this.r0 + 1, other.c0 - this.c0 + 1);
  }
  private cache?: unknown[][];
  get values(): unknown[][] {
    // The host hands the cells over once per load; reading the property again is free.
    if (this.cache) return this.cache;
    cellsServed += this.rowCount * this.columnCount;
    return (this.cache = Array.from({ length: this.rowCount }, (_, r) =>
      Array.from({ length: this.columnCount }, (_, c) => (r === 0 ? (c ? "C" + c : "") : c === 0 ? "S" + r : r * c)),
    ));
  }
}

beforeAll(async () => {
  document.body.innerHTML = `<select id="kind"><option value="column">c</option></select><input id="title"><input type="checkbox" id="transpose"><button id="generate"></button><button id="copy"></button><textarea id="output"></textarea><p id="note"></p>`;
  vi.stubGlobal("Office", { onReady: (cb: () => void) => cb(), context: { host: "Excel" } });
  vi.stubGlobal("Excel", {
    run: async (cb: (c: unknown) => Promise<void>) =>
      cb({ workbook: { getSelectedRange: () => new FakeRange() }, sync: async () => {} }),
  });
  await import("../src/excel/excel");
});

async function generate(rows: number, cols: number) {
  ROWS = rows;
  COLS = cols;
  cellsServed = 0;
  document.getElementById("generate")!.click();
  await new Promise((r) => setTimeout(r, 0));
  const out = (document.getElementById("output") as HTMLTextAreaElement).value;
  return { json: out, note: document.getElementById("note")!.textContent ?? "" };
}

describe("a selection past the chart limits is cut before any cell is read", () => {
  it("2000 x 1000: only the 257 x 1000 window is requested, and the note keeps the selection's size", async () => {
    const { json, note } = await generate(2000, 1000);
    expect(cellsServed, "cells the host was asked for").toBeLessThanOrEqual(257 * 1000);
    const data = JSON.parse(json).data;
    expect(data.series.length).toBe(256);
    expect(data.categories.length).toBe(999);
    expect(note).toContain("first 257 of 2000 rows");
    // Every column was read: only the axis that was cut is named.
    expect(note).not.toMatch(/of 1000 columns/);
    expect(note).toContain("a chart holds at most 256 series and 4096 categories");
  });

  it("1M rows x 3 columns (a whole column selection's size) asks for 257 rows", async () => {
    const { note } = await generate(1_000_000, 3);
    expect(cellsServed).toBeLessThanOrEqual(257 * 3);
    expect(note).toContain("first 257 of 1000000 rows");
  });

  it("a selection that fits is read whole and its note does not mention a clip", async () => {
    const { note } = await generate(5, 5);
    expect(cellsServed).toBe(25);
    expect(note).toContain("Generated from");
    expect(note).not.toContain("Read only");
  });
});
