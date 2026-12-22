// @vitest-environment jsdom
import { beforeAll, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";

/**
 * A text cell that starts with "=" is text, never a formula.
 */
let rangeValues: unknown[][] = [];

beforeAll(async () => {
  document.body.innerHTML = `
    <select id="kind"><option value="stacked">stacked</option></select>
    <input id="title" value="">
    <input type="checkbox" id="transpose">
    <button id="generate"></button>
    <button id="copy"></button>
    <textarea id="output"></textarea>
    <p id="note"></p>`;
  vi.stubGlobal("Office", { onReady: (cb: () => void) => cb(), context: { host: "Excel" } });
  vi.stubGlobal("Excel", {
    run: async (cb: (ctx: unknown) => Promise<void>) =>
      cb({
        workbook: {
          getSelectedRange: () => ({
            load() {},
            get values() {
              return rangeValues;
            },
            address: "Sheet1!A1:C3",
          }),
        },
        sync: async () => {},
      }),
  });
  await import("../src/excel/excel");
});

const generate = async (values: unknown[][]): Promise<ChartConfig> => {
  rangeValues = values;
  document.getElementById("generate")!.click();
  await new Promise((r) => setTimeout(r, 0));
  return JSON.parse((document.getElementById("output") as HTMLTextAreaElement).value);
};

describe("a text cell that starts with =", () => {
  it("is text and never evaluated as a formula", async () => {
    const cfg = await generate([
      ["", "A", "B"],
      ["S", "=1+1", 5],
      ["T", " =B2*2", 3],
    ]);
    expect(cfg.data.series[0].values).toEqual([null, 5]);
    expect(cfg.data.series[1].values).toEqual([null, 3]);
  });

  it("keeps a row of such text from reading as a blank stack separator", async () => {
    const cfg = await generate([
      ["", "A"],
      ["S", 1],
      ["", "=1+1"],
      ["T", 2],
    ]);
    expect(cfg.data.series).toHaveLength(3);
    expect(cfg.data.series.every((s) => s.stack === undefined)).toBe(true);
  });
});
