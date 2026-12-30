import { vi } from "vitest";

/**
 * A fake Excel sheet for the selection-reading tests: a cell map with hidden rows and columns, and
 * ranges that behave as Excel's do (a whole-column selection has no cell data until it is cut, a
 * span reports hidden for all, none or some of its rows). It counts what the host is asked for.
 */
export const SHEET_ROWS = 1048576;
export const SHEET_COLS = 16384;
export const key = (r: number, c: number) => `${r},${c}`;

export const sheet = {
  cells: new Map<string, unknown>(),
  /** Number format codes by cell, for the cells that are not "General" (a date, say). */
  formats: new Map<string, string>(),
  /** What a cell shows, for the cells that do not show their bare value ("30.0%"). */
  texts: new Map<string, string>(),
  hiddenRows: new Set<number>(),
  hiddenCols: new Set<number>(),
  selection: { r0: 0, c0: 0, rows: 1, cols: 1 },
  /** Cells handed over by `values` (the number format and text reads are the same cells again). */
  served: 0,
  reset() {
    this.cells = new Map();
    this.formats = new Map();
    this.texts = new Map();
    this.hiddenRows = new Set();
    this.hiddenCols = new Set();
  },
};

class FakeRange {
  constructor(
    readonly r0: number,
    readonly c0: number,
    private readonly height: number,
    private readonly width: number,
    readonly unbounded = false,
  ) {}
  /** As in Office.js, a property is there only once `load` has named it. */
  private readonly loaded = new Set<string>();
  private need(name: string) {
    if (!this.loaded.has(name)) throw new Error(`PropertyNotLoaded: ${name}`);
  }
  /** Where the range starts on the sheet, zero-based, as Excel's `rowIndex` and `columnIndex` say. */
  get rowIndex() {
    this.need("rowIndex");
    return this.r0;
  }
  get rowCount() {
    this.need("rowCount");
    return this.height;
  }
  get columnCount() {
    this.need("columnCount");
    return this.width;
  }
  get columnIndex() {
    this.need("columnIndex");
    return this.c0;
  }
  get address() {
    this.need("address");
    return `Sheet1!R${this.r0 + 1}C${this.c0 + 1}:R${this.r0 + this.height}C${this.c0 + this.width}`;
  }
  load(names = "") {
    for (const n of String(names).split(",")) this.loaded.add(n.trim());
  }
  getCell(r: number, c: number) {
    return new FakeRange(this.r0 + r, this.c0 + c, 1, 1);
  }
  getBoundingRect(o: FakeRange) {
    return new FakeRange(this.r0, this.c0, o.r0 - this.r0 + 1, o.c0 - this.c0 + 1);
  }
  getRow(i: number) {
    return new FakeRange(this.r0 + i, this.c0, 1, this.width);
  }
  getColumn(j: number) {
    return new FakeRange(this.r0, this.c0 + j, this.height, 1);
  }
  getUsedRange() {
    let [r0, r1, c0, c1] = [Infinity, -1, Infinity, -1];
    for (const [k, v] of sheet.cells) {
      const [r, c] = k.split(",").map(Number);
      if (r < this.r0 || r >= this.r0 + this.height || c < this.c0 || c >= this.c0 + this.width) continue;
      if (v === "" || v == null) continue;
      [r0, r1, c0, c1] = [Math.min(r0, r), Math.max(r1, r), Math.min(c0, c), Math.max(c1, c)];
    }
    if (r1 < 0) throw Object.assign(new Error("ItemNotFound"), { code: "ItemNotFound" });
    return new FakeRange(r0, c0, r1 - r0 + 1, c1 - c0 + 1);
  }
  /** The grid of `f(cell)`; blank cells are filled in bulk and only the cells that hold something are visited. */
  private grid<T>(f: (v: unknown) => T): T[][] | null {
    if (this.unbounded) return null;
    const blank = f("");
    const out = Array.from({ length: this.height }, () => new Array<T>(this.width).fill(blank));
    for (const [k, v] of sheet.cells) {
      const [r, c] = k.split(",").map(Number);
      const [y, x] = [r - this.r0, c - this.c0];
      if (y >= 0 && y < this.height && x >= 0 && x < this.width) out[y][x] = f(v);
    }
    return out;
  }
  get values() {
    this.need("values");
    if (!this.unbounded) sheet.served += this.height * this.width;
    return this.grid((v) => v);
  }
  get numberFormat() {
    this.need("numberFormat");
    const out = this.grid(() => "General");
    if (out)
      for (const [k, code] of sheet.formats) {
        const [r, c] = k.split(",").map(Number);
        const [y, x] = [r - this.r0, c - this.c0];
        if (y >= 0 && y < this.height && x >= 0 && x < this.width) out[y][x] = code;
      }
    return out;
  }
  get text() {
    this.need("text");
    const out = this.grid((v) => String(v));
    if (out)
      for (const [k, shown] of sheet.texts) {
        const [r, c] = k.split(",").map(Number);
        const [y, x] = [r - this.r0, c - this.c0];
        if (y >= 0 && y < this.height && x >= 0 && x < this.width) out[y][x] = shown;
      }
    return out;
  }
  get rowHidden() {
    this.need("rowHidden");
    const n = [...Array(this.height).keys()].filter((i) => sheet.hiddenRows.has(this.r0 + i)).length;
    return n === 0 ? false : n === this.height ? true : null;
  }
  get columnHidden() {
    this.need("columnHidden");
    const n = [...Array(this.width).keys()].filter((i) => sheet.hiddenCols.has(this.c0 + i)).length;
    return n === 0 ? false : n === this.width ? true : null;
  }
}

/** Put the pane's DOM and the Office/Excel globals in place and load the bridge. */
export async function installExcel() {
  document.body.innerHTML = `<select id="kind"><option value="column">c</option></select><input id="title"><input type="checkbox" id="transpose"><button id="generate"></button><button id="copy"></button><textarea id="output"></textarea><p id="note"></p>`;
  vi.stubGlobal("Office", {
    onReady: (cb: () => void) => cb(),
    context: { host: "Excel", requirements: { isSetSupported: () => true } },
  });
  vi.stubGlobal("Excel", {
    run: async (cb: (c: unknown) => Promise<void>) =>
      cb({
        workbook: {
          getSelectedRange: () => {
            const s = sheet.selection;
            return new FakeRange(s.r0, s.c0, s.rows, s.cols, s.rows >= SHEET_ROWS || s.cols >= SHEET_COLS);
          },
          functions: { date: () => ({ load() {}, value: 36526 }) },
        },
        sync: async () => {},
      }),
  });
  await import("../../src/excel/excel");
}

/** A table: header at `top`, series names in column `left`, `nSeries` rows of `nCats` numbers. */
export function table(top: number, left: number, nSeries: number, nCats: number) {
  for (let c = 0; c < nCats; c++) sheet.cells.set(key(top, left + 1 + c), `C${c + 1}`);
  for (let s = 0; s < nSeries; s++) {
    sheet.cells.set(key(top + 1 + s, left), `S${s + 1}`);
    for (let c = 0; c < nCats; c++) sheet.cells.set(key(top + 1 + s, left + 1 + c), s + c / 10 + 2);
  }
}

/** Press Generate on `selection` and say what came out. */
export async function generate(selection: typeof sheet.selection, transpose = false) {
  sheet.selection = selection;
  (document.getElementById("transpose") as HTMLInputElement).checked = transpose;
  (document.getElementById("output") as HTMLTextAreaElement).value = "";
  sheet.served = 0;
  document.getElementById("generate")!.click();
  await new Promise((r) => setTimeout(r, 0));
  const json = (document.getElementById("output") as HTMLTextAreaElement).value;
  return {
    cfg: json ? (JSON.parse(json) as { data: { series: unknown[]; categories: string[] } }) : undefined,
    note: document.getElementById("note")!.textContent ?? "",
  };
}
