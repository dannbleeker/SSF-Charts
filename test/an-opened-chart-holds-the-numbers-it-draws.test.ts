// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { sheetToData } from "../src/taskpane/sheet-model";
import { stateFromConfig } from "../src/taskpane/pane-state";
import { repairStoredStyle, checkStyleFields } from "../src/taskpane/style-check";

/**
 * A config's cells were copied into the sheet as text, and the sheet reads more spellings of a number than the engine does: a chart that
 * drew one bar held five in the pane, and its next Update drew them.
 */
describe("a chart opened in the pane", () => {
  const odd = [5, "1,234", "35%", "1,5", "€7", "=1+1", "e", " 2.5 "] as unknown as number[];
  const cats = odd.map((_, i) => `C${i}`);

  it("shows the numbers the engine draws, and the others as blanks", () => {
    const cfg: ChartConfig = {
      ...sampleConfig("stacked100"),
      data: { categories: cats, series: [{ name: "S", values: odd }], hundredPercent: odd },
    };
    const back = sheetToData(stateFromConfig(cfg).sheet);
    const drawn = [5, null, null, null, null, null, null, 2.5];
    expect(back.series[0].values).toEqual(drawn);
    expect(back.hundredPercent).toEqual(drawn);
  });

  it("keeps the dates of a calendar Gantt that are written as text", () => {
    const gantt: ChartConfig = {
      ...sampleConfig("gantt"),
      numberFormat: { locale: "da-DK" },
      data: {
        categories: ["Task"],
        series: [
          { name: "Start", values: ["03-01-2026"] as unknown as number[] },
          { name: "End", values: ["2026-02-10"] as unknown as number[] },
        ],
      },
    };
    const { sheet } = stateFromConfig(gantt);
    expect(sheet.cells.slice(1)).toEqual([
      ["Start", "2026-01-03"],
      ["End", "2026-02-10"],
    ]);
    const again = { ...gantt, data: sheetToData(sheet) };
    expect(JSON.stringify(buildChart(again).nodes)).toBe(JSON.stringify(buildChart(gantt).nodes));
  });

  it("reads a font size and a count of decimals written as text", () => {
    expect(repairStoredStyle({ fontSize: "13" })).toEqual({ fontSize: 13 });
    expect(checkStyleFields({ fontSize: " 13 " })).toMatchObject({ style: { fontSize: 13 }, dropped: [] });
    const decimals = (v: unknown) =>
      stateFromConfig({ ...sampleConfig("stacked"), numberFormat: { decimals: v as number } }).decimals;
    expect([decimals("Auto"), decimals(" 2 "), decimals(1)]).toEqual(["auto", "2", "1"]);
    expect(decimals({ toString: 1 }), "an object with no text of its own").toBe("auto");
  });
});
