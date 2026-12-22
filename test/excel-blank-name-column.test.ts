// @vitest-environment jsdom
import { beforeAll, describe, expect, it, vi } from "vitest";
import { leadingBlank } from "../src/excel/cell-text";

/**
 * A blank first column in front of NUMBERS is the (empty) series-name column of an unnamed table, not
 * padding. The leading-blank trim cut it and made the first data column the name column, so
 * [["","Q1","Q2"],["",5,6],["",7,8]] gave the single category "Q2".
 */
let R: { values: unknown[][]; text?: unknown[][]; numberFormat?: unknown[][] } = { values: [] };
beforeAll(async () => {
  document.body.innerHTML = `<select id="kind"><option value="column">c</option></select><input id="title"><input type="checkbox" id="transpose"><button id="generate"></button><button id="copy"></button><textarea id="output"></textarea><p id="note"></p>`;
  vi.stubGlobal("Office", { onReady: (cb: () => void) => cb(), context: { host: "Excel" } });
  vi.stubGlobal("Excel", {
    run: async (cb: (c: unknown) => Promise<void>) =>
      cb({
        workbook: {
          getSelectedRange: () => ({
            load() {},
            get values() {
              return R.values;
            },
            get text() {
              return R.text;
            },
            get numberFormat() {
              return R.numberFormat;
            },
            address: "Sheet1!A1:C3",
          }),
        },
        sync: async () => {},
      }),
  });
  await import("../src/excel/excel");
});

async function generated(): Promise<{ categories: string[]; series: { name: string }[] }> {
  document.getElementById("generate")!.click();
  await new Promise((r) => setTimeout(r, 0));
  return JSON.parse((document.getElementById("output") as HTMLTextAreaElement).value).data;
}

describe("a blank first column that is the name column of an unnamed table", () => {
  it("reads as it did before the trim: categories Q1,Q2 and Series 1, Series 2", async () => {
    R = {
      values: [
        ["", "Q1", "Q2"],
        ["", 5, 6],
        ["", 7, 8],
      ],
    };
    const data = await generated();
    expect(data.categories).toEqual(["Q1", "Q2"]);
    expect(data.series.map((s) => s.name)).toEqual(["Series 1", "Series 2"]);
  });

  it("padding in front of the table is still cut, whatever follows it", async () => {
    R = {
      values: [
        ["", "", ""],
        ["", "Q1", "Q2"],
        ["A", 5, 6],
      ],
    };
    const data = await generated();
    expect(data.categories).toEqual(["Q1", "Q2"]);
    expect(data.series.map((s) => s.name)).toEqual(["A"]);
    expect(
      leadingBlank([
        ["", "", ""],
        ["", "x", "y"],
        ["A", 5, 6],
      ]),
    ).toEqual({ rows: 1, cols: 0 });
  });

  it("a blank column then a NAME column is padding and is cut", () => {
    expect(
      leadingBlank([
        ["", "", "A", "B"],
        ["", "x", 1, 2],
      ]),
    ).toEqual({ rows: 0, cols: 1 });
  });

  it("two blank columns in front of numbers keep exactly one", () => {
    expect(
      leadingBlank([
        ["", "", "Q1"],
        ["", "", 5],
      ]),
    ).toEqual({ rows: 0, cols: 1 });
  });
});
