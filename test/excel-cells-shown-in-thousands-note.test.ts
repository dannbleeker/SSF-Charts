// @vitest-environment jsdom
import { beforeAll, describe, expect, it, vi } from "vitest";
import { thousandsHidden } from "../src/excel/cell-text";

/**
 * A CELL SHOWN IN THOUSANDS ARRIVES AS ITS FULL NUMBER, AND THE NOTE SAYS SO.
 *
 * `#,##0,` shows 1234567 as 1,235, and the chart printed 1,234,567 with nothing said. Owner's decision, 2026-12-24: keep the
 * full number and say it in the pane.
 */
describe("thousandsHidden", () => {
  it.each([
    ["#,##0", 0],
    ["#,##0.00", 0],
    ["#,##0,", 1],
    ["#,##0,,", 2],
    ["0.0,", 1],
    ['0.0,,"M"', 2],
    ["#,##0,.0", 1],
    ['#,##0,"K"', 1],
    ["#,##0\\,", 0],
    ['#,##0","', 0],
    ["#,##0_,", 0],
    ['_($* #,##0,_);_($* (#,##0,);_($* "-"_)', 1],
    ["[$kr.-406] #,##0,", 1],
    ["General", 0],
    ["mmm d, yyyy", 0],
    [undefined, 0],
  ])("%s", (code, times) => {
    expect(thousandsHidden(1234567, code)).toBe(times);
  });

  it("goes by the section that shows the value", () => {
    const k = '[>=1000]#,##0,"K";0';
    expect(thousandsHidden(5000, k)).toBe(1);
    expect(thousandsHidden(500, k)).toBe(0);
    const mk = '[>=1000000]0.0,,"M";[>=1000]0,"K";0';
    expect([2e6, 2e3, 2].map((v) => thousandsHidden(v, mk))).toEqual([2, 1, 0]);
    expect(thousandsHidden(-5000, "#,##0,;(#,##0)")).toBe(0);
    expect(thousandsHidden(-5000, "#,##0;(#,##0,)")).toBe(1);
    expect(thousandsHidden(-5000, "#,##0,")).toBe(1);
  });

  it("is 0 for anything that is not a number other than zero", () => {
    for (const v of [0, "1234567", "", null, NaN]) expect(thousandsHidden(v, "#,##0,")).toBe(0);
  });
});

let R: { values: unknown[][]; numberFormat: unknown[][] };
beforeAll(async () => {
  document.body.innerHTML = `<select id="kind"></select><input id="title"><input type="checkbox" id="transpose"><button id="generate"></button><button id="copy"></button><textarea id="output"></textarea><p id="note"></p>`;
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

async function generate(values: unknown[][], format: (r: number, c: number) => string) {
  R = { values, numberFormat: values.map((row, r) => row.map((_, c) => format(r, c))) };
  document.getElementById("generate")!.click();
  await new Promise((r) => setTimeout(r, 0));
  const out = (document.getElementById("output") as HTMLTextAreaElement).value;
  return { note: document.getElementById("note")!.textContent ?? "", cfg: JSON.parse(out) };
}

const TABLE = [
  ["", "Q1", "Q2"],
  ["Nord", 1234567, 2000000],
  ["Syd", 3000000, 4000000],
];

describe("the note under the JSON", () => {
  it("keeps the full number and counts the cells", async () => {
    const { note, cfg } = await generate(TABLE, () => "#,##0,");
    expect(cfg.data.series[0].values).toEqual([1234567, 2000000]);
    expect(note).toContain("4 data cells are shown in thousands in Excel; the chart uses their full numbers.");
  });

  it("says one in the singular, millions as millions, and a mix as a mix", async () => {
    const one = await generate(TABLE, (r, c) => (r === 1 && c === 1 ? "0.0,," : "0"));
    expect(one.note).toContain("1 data cell is shown in millions in Excel; the chart uses its full number.");
    const mix = await generate(TABLE, (r) => (r === 1 ? "0.0,," : "0,"));
    expect(mix.note).toContain("4 data cells are shown in thousands, millions or larger units in Excel");
  });

  it("says nothing for ordinary formats, or for a label shown that way", async () => {
    expect((await generate(TABLE, () => "#,##0")).note).not.toContain("shown in");
    const years = [["", 2023, 2024], ...TABLE.slice(1)];
    expect((await generate(years, (r) => (r === 0 ? "0," : "0"))).note).not.toContain("shown in");
  });
});
