// @vitest-environment jsdom
import { beforeAll, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";

/**
 * Text-typed European numbers in the selection are read the way a paste reads them.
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

describe("text-typed European numbers", () => {
  it("are read when the text cells agree, as a paste reads them", async () => {
    const cfg = await generate([
      ["", "A", "B"],
      ["S", "1.234,5", "12,5"],
    ]);
    expect(cfg.data.series[0].values).toEqual([1234.5, 12.5]);
  });

  it("leave a mixed block alone, as a paste does", async () => {
    const cfg = await generate([
      ["", "A", "B"],
      ["S", "1,234.5", "12,5"],
    ]);
    expect(cfg.data.series[0].values).toEqual([1234.5, null]);
  });

  it("are not outvoted by real numbers, which carry no locale", async () => {
    const cfg = await generate([
      ["", "A", "B", "C"],
      ["S", "1.234,5", 987.5, "12,5"],
    ]);
    expect(cfg.data.series[0].values).toEqual([1234.5, 987.5, 12.5]);
  });

  it("take no vote from a label that looks European, and leave it as it is", async () => {
    const cfg = await generate([
      ["", "1,5", "2,5"],
      ["7,5", "3,5", "4,5"],
    ]);
    expect(cfg.data.categories).toEqual(["1,5", "2,5"]);
    expect(cfg.data.series[0].name).toBe("7,5");
    expect(cfg.data.series[0].values).toEqual([3.5, 4.5]);
  });
});
