// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { SHEET_ROWS, generate, installExcel, sheet, table } from "./helpers/excel-fake-sheet";

/**
 * An ordinary selection costs the host as many round trips as it did before the window was sized
 * by hidden-ness: the size, one look at which rows AND columns are hidden, and the cells. The rows
 * and the columns were asked one axis after the other, which added a round trip to every selection
 * (a 10x5 table 4 against 3, one with hidden rows 5 against 4, whole columns 5 against 4), and a
 * 256-row first span needed a third round to split a mixed window where the old per-row ask needed one.
 */
beforeAll(installExcel);

async function syncsFor(selection: Parameters<typeof generate>[0]) {
  const ex = (
    globalThis as unknown as { Excel: { run: (cb: (c: Record<string, unknown>) => Promise<void>) => Promise<void> } }
  ).Excel;
  const run = ex.run;
  let syncs = 0;
  ex.run = (cb) =>
    run((c) =>
      cb({
        ...c,
        sync: async () => {
          syncs++;
          await (c.sync as () => Promise<void>)();
        },
      }),
    );
  try {
    const out = await generate(selection);
    return { syncs, ...out };
  } finally {
    ex.run = run;
  }
}

describe("host round trips of an ordinary selection", () => {
  it("a 10x5 table: size, hidden rows and columns, cells = 3", async () => {
    sheet.reset();
    table(0, 0, 10, 4);
    const r = await syncsFor({ r0: 0, c0: 0, rows: 11, cols: 5 });
    expect(r.cfg?.data.series.length).toBe(10);
    expect(r.syncs).toBeLessThanOrEqual(3);
    expect(sheet.served, "cells asked for").toBe(11 * 5);
  });

  it("the same with two hidden rows: 4", async () => {
    sheet.reset();
    table(0, 0, 10, 4);
    sheet.hiddenRows.add(3);
    sheet.hiddenRows.add(4);
    const r = await syncsFor({ r0: 0, c0: 0, rows: 11, cols: 5 });
    expect(r.cfg?.data.series.length).toBe(8);
    expect(r.syncs).toBeLessThanOrEqual(4);
    expect(sheet.served, "cells asked for").toBe(11 * 5);
  });

  it("a hidden column and hidden rows, found in the same round trips: 4", async () => {
    sheet.reset();
    table(0, 0, 40, 6);
    sheet.hiddenRows.add(7);
    sheet.hiddenCols.add(2);
    const r = await syncsFor({ r0: 0, c0: 0, rows: 41, cols: 7 });
    expect(r.cfg?.data.series.length).toBe(39);
    expect(r.syncs).toBeLessThanOrEqual(4);
  });

  it("whole columns A:E: size, used range, hidden, cells = 4", async () => {
    sheet.reset();
    table(0, 0, 10, 4);
    const r = await syncsFor({ r0: 0, c0: 0, rows: SHEET_ROWS, cols: 5 });
    expect(r.cfg?.data.series.length).toBe(10);
    expect(r.syncs).toBeLessThanOrEqual(4);
  });
});
