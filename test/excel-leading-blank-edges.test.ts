// @vitest-environment jsdom
import { beforeAll, describe, expect, it, vi } from "vitest";
import { dropLeading, leadingBlank } from "../src/excel/cell-text";

/**
 * MANUAL: blank rows and columns around a table are ignored. A selection that STARTS with a blank
 * row or column used to yield empty categories and a "Series 1" of nothing, because only the
 * trailing edge was trimmed.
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

describe("a selection that starts with blank rows or columns", () => {
  it("a blank first row is not two empty categories and a nameless series", async () => {
    R = {
      values: [
        ["", "", ""],
        ["", "A", "B"],
        ["x", 1, 2],
      ],
    };
    const data = await generated();
    expect(data.categories).toEqual(["A", "B"]);
    expect(data.series.map((s) => s.name)).toEqual(["x"]);
  });

  it("a blank first column and row together", async () => {
    R = {
      values: [
        ["", "", "", ""],
        ["", "", "A", "B"],
        ["", "x", 1, 2],
        ["", "y", 3, 4],
      ],
    };
    const data = await generated();
    expect(data.categories).toEqual(["A", "B"]);
    expect(data.series.map((s) => s.name)).toEqual(["x", "y"]);
  });

  it("reads the header as a label once the edge is gone: its displayed text, not its serial", async () => {
    R = {
      values: [
        ["", "", ""],
        ["", 46027, 46058],
        ["x", 1, 2],
      ],
      numberFormat: [
        ["General", "General", "General"],
        ["General", "mmm-yy", "mmm-yy"],
        ["General", "General", "General"],
      ],
      text: [
        ["", "", ""],
        ["", "Jan-26", "Feb-26"],
        ["x", "1", "2"],
      ],
    };
    expect((await generated()).categories).toEqual(["Jan-26", "Feb-26"]);
  });

  it("leaves a blank row or column inside the table alone", () => {
    const edge = leadingBlank([
      ["", "", ""],
      ["x", "", 1],
    ]);
    expect(edge).toEqual({ rows: 1, cols: 0 });
    expect(
      dropLeading(
        [
          ["", "a"],
          ["", "b"],
        ],
        { rows: 0, cols: 1 },
      ),
    ).toEqual([["a"], ["b"]]);
  });
});
