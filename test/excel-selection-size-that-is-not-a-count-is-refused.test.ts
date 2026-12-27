// @vitest-environment jsdom
import { beforeAll, describe, expect, it, vi } from "vitest";

/**
 * A SIZE FROM EXCEL THAT IS NOT A COUNT OF CELLS IS REFUSED, NOT LOOKED AT FOREVER.
 *
 * `sizeOf` accepted any number, NaN included. The window scan (`reachBoth` / `scanSpans`) ends when it has looked at `size`
 * rows, and "has looked at NaN rows" is never true, so a host that reported `rowCount: NaN` kept the pane asking whether the next
 * span was hidden for good. A size is a whole number of rows and columns, or the selection cannot be read, and the note says so.
 *
 * The fake's sync gives the event loop back and gives up after SPIN_LIMIT syncs with "SPIN", so a loop that never ends fails
 * here on an assertion instead of freezing the test run.
 */
const SPIN_LIMIT = 300;
let ROWS: number = 0;
let COLS: number = 0;
let syncs = 0;
let probes = 0;
/** The scan can spin without ever syncing, which no sync limit stops: count the cells it asks for and fail it past any real need. */
function probe() {
  if (++probes > 20000) throw new Error("SPIN: the pane asked for more than 20000 cells of a selection");
}

class FakeRange {
  constructor(
    readonly r0 = 0,
    readonly c0 = 0,
    readonly rowCount = ROWS,
    readonly columnCount = COLS,
  ) {}
  address = "Sheet1!A1:C3";
  rowHidden = false;
  columnHidden = false;
  load() {}
  getCell(r: number, c: number) {
    probe();
    return new FakeRange(this.r0 + r, this.c0 + c, 1, 1);
  }
  getBoundingRect(other: FakeRange) {
    return new FakeRange(this.r0, this.c0, other.r0 - this.r0 + 1, other.c0 - this.c0 + 1);
  }
  getRow(r: number) {
    return new FakeRange(this.r0 + r, this.c0, 1, this.columnCount);
  }
  getColumn(c: number) {
    return new FakeRange(this.r0, this.c0 + c, this.rowCount, 1);
  }
  getRowsBelow() {
    return this;
  }
  get values(): unknown[][] {
    return Array.from({ length: this.rowCount }, (_, r) =>
      Array.from({ length: this.columnCount }, (_, c) => (r === 0 ? (c ? "C" + c : "") : c === 0 ? "S" + r : r * c)),
    );
  }
  get numberFormat(): unknown[][] {
    return this.values.map((row) => row.map(() => "General"));
  }
  get text(): unknown[][] {
    return this.values.map((row) => row.map(String));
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
        workbook: { getSelectedRange: () => new FakeRange(), functions: { date: () => ({ load() {}, value: 36526 }) } },
        sync: async () => {
          if (++syncs > SPIN_LIMIT) throw new Error("SPIN: the pane is still asking after " + SPIN_LIMIT + " syncs");
          await new Promise((r) => setTimeout(r, 0));
        },
      }),
  });
  await import("../src/excel/excel");
});

async function generate(rows: number, cols: number) {
  ROWS = rows;
  COLS = cols;
  syncs = 0;
  probes = 0;
  (document.getElementById("output") as HTMLTextAreaElement).value = "";
  document.getElementById("note")!.textContent = "";
  document.getElementById("generate")!.click();
  for (let i = 0; i < 400 && /^(Reading|$)/.test(document.getElementById("note")!.textContent!); i++)
    await new Promise((r) => setTimeout(r, 5));
  return {
    json: (document.getElementById("output") as HTMLTextAreaElement).value,
    note: document.getElementById("note")!.textContent ?? "",
    syncs,
  };
}

describe("a size that is not a whole number of rows and columns", () => {
  for (const [label, rows, cols] of [
    ["NaN rows", NaN, 3],
    ["NaN columns", 3, NaN],
    ["Infinity rows", Infinity, 3],
    ["a fractional count", 2.5, 3],
    ["a negative count", -4, 3],
    ["a count past what a number holds exactly", 2 ** 60, 3],
  ] as const)
    it(`${label}: a clear note, no chart, and the pane does not keep asking`, async () => {
      const out = await generate(rows, cols);
      expect(out.syncs, "the pane kept asking Excel").toBeLessThan(10);
      expect(out.note).toMatch(/Excel reported a size for Sheet1!A1:C3 that is not a number of rows and columns/);
      expect(out.note).toMatch(/select the cells again/i);
      expect(out.note).not.toMatch(/SPIN/);
      expect(out.json).toBe("");
    });

  it("control: a selection with an ordinary size is read and charted", async () => {
    const out = await generate(3, 3);
    expect(out.note).not.toMatch(/not a number of rows/);
    expect(out.note).toMatch(/Generated from/);
    expect(JSON.parse(out.json).data.series.length).toBe(2);
  });
});
