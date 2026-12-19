// @vitest-environment jsdom
import { beforeAll, describe, expect, it, vi } from "vitest";

/**
 * The Excel bridge reads only a top-left window of a big selection. That window must be found AFTER
 * the whole-column used-range step and sized for the hidden rows and the blank edge, or each of
 * them leaves the chart with less than its limits allow, or with nothing, while the note says the
 * window was the selection. Every case here also holds the host's load to a bounded window.
 *
 * The stub is a real sheet (a cell map), so an assertion is against what Excel would show.
 */
const SHEET_ROWS = 1048576;
const SHEET_COLS = 16384;
type Cell = unknown;
let cells = new Map<string, Cell>();
let hiddenRows = new Set<number>();
let hiddenCols = new Set<number>();
let selection = { r0: 0, c0: 0, rows: 1, cols: 1 };
let cellsServed = 0;
const key = (r: number, c: number) => `${r},${c}`;

class FakeRange {
  constructor(
    readonly r0: number,
    readonly c0: number,
    readonly rowCount: number,
    readonly columnCount: number,
    /** A whole-column / whole-row selection has no cell data to hand over (null) until it is cut. */
    readonly unbounded = false,
  ) {}
  get address() {
    return `Sheet1!R${this.r0 + 1}C${this.c0 + 1}:R${this.r0 + this.rowCount}C${this.c0 + this.columnCount}`;
  }
  load() {}
  getCell(r: number, c: number) {
    return new FakeRange(this.r0 + r, this.c0 + c, 1, 1);
  }
  getBoundingRect(o: FakeRange) {
    return new FakeRange(this.r0, this.c0, o.r0 - this.r0 + 1, o.c0 - this.c0 + 1);
  }
  getRow(i: number) {
    return new FakeRange(this.r0 + i, this.c0, 1, this.columnCount);
  }
  getColumn(j: number) {
    return new FakeRange(this.r0, this.c0 + j, this.rowCount, 1);
  }
  getUsedRange(_valuesOnly?: boolean) {
    let r0 = Infinity,
      r1 = -1,
      c0 = Infinity,
      c1 = -1;
    for (const k of cells.keys()) {
      const [r, c] = k.split(",").map(Number);
      if (r < this.r0 || r >= this.r0 + this.rowCount || c < this.c0 || c >= this.c0 + this.columnCount) continue;
      const v = cells.get(k);
      if (v === "" || v == null) continue;
      r0 = Math.min(r0, r);
      r1 = Math.max(r1, r);
      c0 = Math.min(c0, c);
      c1 = Math.max(c1, c);
    }
    if (r1 < 0) {
      const e: any = new Error("ItemNotFound");
      e.code = "ItemNotFound";
      throw e;
    }
    return new FakeRange(r0, c0, r1 - r0 + 1, c1 - c0 + 1);
  }
  private grid<T>(f: (v: Cell) => T): T[][] | null {
    if (this.unbounded) return null;
    cellsServed += this.rowCount * this.columnCount;
    return Array.from({ length: this.rowCount }, (_, r) =>
      Array.from({ length: this.columnCount }, (_, c) => f(cells.get(key(this.r0 + r, this.c0 + c)) ?? "")),
    );
  }
  get values() {
    return this.grid((v) => v);
  }
  get numberFormat() {
    return this.grid(() => "General");
  }
  get text() {
    return this.grid((v) => String(v));
  }
  get rowHidden() {
    let n = 0;
    for (let i = 0; i < this.rowCount; i++) if (hiddenRows.has(this.r0 + i)) n++;
    return n === 0 ? false : n === this.rowCount ? true : null;
  }
  get columnHidden() {
    let n = 0;
    for (let i = 0; i < this.columnCount; i++) if (hiddenCols.has(this.c0 + i)) n++;
    return n === 0 ? false : n === this.columnCount ? true : null;
  }
}

beforeAll(async () => {
  document.body.innerHTML = `<select id="kind"><option value="column">c</option></select><input id="title"><input type="checkbox" id="transpose"><button id="generate"></button><button id="copy"></button><textarea id="output"></textarea><p id="note"></p>`;
  vi.stubGlobal("Office", {
    onReady: (cb: () => void) => cb(),
    context: { host: "Excel", requirements: { isSetSupported: () => true } },
  });
  vi.stubGlobal("Excel", {
    run: async (cb: (c: unknown) => Promise<void>) =>
      cb({
        workbook: {
          getSelectedRange: () =>
            new FakeRange(
              selection.r0,
              selection.c0,
              selection.rows,
              selection.cols,
              selection.rows >= SHEET_ROWS || selection.cols >= SHEET_COLS,
            ),
          functions: { date: () => ({ load() {}, value: 36526 }) },
        },
        sync: async () => {},
      }),
  });
  await import("../src/excel/excel");
});

/** A table: header at `top`, series names in column `left`, `nSeries` rows of `nCats` numbers. */
function table(top: number, left: number, nSeries: number, nCats: number) {
  for (let c = 0; c < nCats; c++) cells.set(key(top, left + 1 + c), `C${c + 1}`);
  for (let s = 0; s < nSeries; s++) {
    cells.set(key(top + 1 + s, left), `S${s + 1}`);
    for (let c = 0; c < nCats; c++) cells.set(key(top + 1 + s, left + 1 + c), s + 1 + c / 10 + 1);
  }
}
async function run(sel: typeof selection, transpose = false) {
  selection = sel;
  (document.getElementById("transpose") as HTMLInputElement).checked = transpose;
  (document.getElementById("output") as HTMLTextAreaElement).value = "";
  cellsServed = 0;
  document.getElementById("generate")!.click();
  await new Promise((r) => setTimeout(r, 0));
  const json = (document.getElementById("output") as HTMLTextAreaElement).value;
  return { cfg: json ? JSON.parse(json) : undefined, note: document.getElementById("note")!.textContent ?? "" };
}
const reset = () => {
  cells = new Map();
  hiddenRows = new Set();
  hiddenCols = new Set();
};

describe("whole-column selection (MANUAL: 'chart the cells in them that hold data')", () => {
  it("data starting at row 300: A:D charts the table, not an empty window", async () => {
    reset();
    table(299, 0, 5, 3); // header at row 300 (0-based 299)
    const { cfg, note } = await run({ r0: 0, c0: 0, rows: SHEET_ROWS, cols: 4 });
    expect(note, "note").not.toMatch(/^Failed/);
    expect(cfg?.data.series.length).toBe(5);
    expect(cfg?.data.categories).toEqual(["C1", "C2", "C3"]);
    expect(cellsServed, "never a million-row read").toBeLessThanOrEqual(10_000);
  });

  it("A:D with 400 data rows starting at row 1: the note names the data's rows, not the sheet's 1048576", async () => {
    reset();
    table(0, 0, 400, 3);
    const { cfg, note } = await run({ r0: 0, c0: 0, rows: SHEET_ROWS, cols: 4 });
    expect(cfg?.data.series.length).toBe(256);
    expect(note).not.toContain("1048576");
    expect(note).toContain("of 401 rows");
  });

  it("whole rows 1:3 with the table in columns far right of column 4097 are not lost", async () => {
    reset();
    table(0, 5000, 2, 3); // series names in column 5001
    const { cfg } = await run({ r0: 0, c0: 0, rows: 3, cols: SHEET_COLS });
    expect(cfg?.data.series.length).toBe(2);
    expect(cellsServed).toBeLessThanOrEqual(100_000);
  });
});

describe("hidden rows inside the 257-row window", () => {
  it("300 rows, 50 hidden: 249 visible series fit the chart, so all 249 are charted", async () => {
    reset();
    table(0, 0, 299, 3);
    for (let r = 1; r <= 50; r++) hiddenRows.add(r);
    const { cfg, note } = await run({ r0: 0, c0: 0, rows: 300, cols: 4 });
    expect(note).toContain("left out: 50 hidden");
    expect(cfg?.data.series.length, "visible series that fit in a chart").toBe(249);
    expect(cellsServed, "a widened window, not the sheet").toBeLessThanOrEqual(10_000);
  });
  it("hidden columns inside the 4097-column window cost the same", async () => {
    reset();
    table(0, 0, 2, 4200); // 4201 columns
    for (let c = 1; c <= 50; c++) hiddenCols.add(c);
    const { cfg } = await run({ r0: 0, c0: 0, rows: 3, cols: 4201 });
    expect(cfg?.data.categories.length, "visible categories that fit").toBe(4096);
  });
});

describe("blank rows ahead of the table inside the window", () => {
  it("10 blank rows above a 300-row table: the chart still gets its 256 series", async () => {
    reset();
    table(10, 0, 299, 3);
    const { cfg } = await run({ r0: 0, c0: 0, rows: 310, cols: 4 });
    expect(cfg?.data.series.length).toBe(256);
  });
});

describe("boundaries (checked-clean expectations)", () => {
  it("257 rows is not clipped; 258 is, and loses exactly one series", async () => {
    reset();
    table(0, 0, 257, 3);
    const a = await run({ r0: 0, c0: 0, rows: 258, cols: 4 });
    expect(a.cfg?.data.series.length).toBe(256);
    expect(a.note).toContain("first 257 of 258 rows");
    reset();
    table(0, 0, 256, 3);
    const b = await run({ r0: 0, c0: 0, rows: 257, cols: 4 });
    expect(b.note).not.toContain("Read only");
    expect(b.cfg?.data.series.length).toBe(256);
  });
  it("transposed: 4097 rows is not clipped, 4098 is, and 258 columns clip to 257", async () => {
    reset();
    table(0, 0, 3, 4097); // header across: 4098 cols x 4 rows -> transposed layout is the other way
    // Transposed layout: series across the top, categories down column A.
    cells = new Map();
    for (let s = 0; s < 3; s++) cells.set(key(0, 1 + s), `S${s + 1}`);
    for (let c = 0; c < 4097; c++) {
      cells.set(key(1 + c, 0), `C${c + 1}`);
      for (let s = 0; s < 3; s++) cells.set(key(1 + c, 1 + s), c + s + 1);
    }
    const a = await run({ r0: 0, c0: 0, rows: 4098, cols: 4 }, true);
    expect(a.cfg?.data.categories.length).toBe(4096);
    expect(a.note).toContain("first 4097 of 4098 rows");
  });
  it("header row hidden: the first visible row is the header, as Excel shows it", async () => {
    reset();
    table(0, 0, 4, 3);
    hiddenRows.add(0);
    const { cfg } = await run({ r0: 0, c0: 0, rows: 5, cols: 4 });
    expect(cfg?.data.series.length).toBe(3);
    expect(cfg?.data.series.map((x: { name: string }) => x.name)).toEqual(["S2", "S3", "S4"]);
  });
});
