// @vitest-environment jsdom
import { beforeAll, describe, expect, it, vi } from "vitest";

/**
 * Generate must not leave the previous chart's JSON in the output box under a "Failed" note (Copy
 * would copy the OLD chart), and a selection with no data in it must not claim a chart was made.
 */
let rangeValues: unknown[][] = [];
beforeAll(async () => {
  document.body.innerHTML = `<select id="kind"><option value="stacked">s</option></select><input id="title" value=""><input type="checkbox" id="transpose"><button id="generate"></button><button id="copy"></button><textarea id="output"></textarea><p id="note"></p>`;
  vi.stubGlobal("Office", { onReady: (cb: () => void) => cb(), context: { host: "Excel" } });
  vi.stubGlobal("Excel", {
    run: async (cb: any) =>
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
const gen = async () => {
  (document.getElementById("generate") as HTMLButtonElement).click();
  await new Promise((r) => setTimeout(r, 0));
  return {
    out: (document.getElementById("output") as HTMLTextAreaElement).value,
    note: document.getElementById("note")!.textContent!,
  };
};

describe("a failed Generate", () => {
  it("does not leave the previous chart's JSON in the output box", async () => {
    rangeValues = [
      ["", "A", "B"],
      ["S", 1, 2],
    ];
    const ok = await gen();
    expect(ok.out).toContain('"S"');
    expect(ok.note).toMatch(/^Generated/);
    rangeValues = null as any; // Excel hands back nothing: readSelection throws
    const bad = await gen();
    expect(bad.note).toMatch(/Failed/);
    expect(bad.out, "Copy would now copy the OLD chart under a Failed note").toBe("");
  });
});

describe("a selection with no data in it", () => {
  const shapes: Record<string, unknown[][]> = {
    "one text cell": [["lonely"]],
    "one number": [[5]],
    "blank cells": [
      ["", ""],
      ["", ""],
    ],
    "a header row alone": [["", "A", "B"]],
    "rows with names and no numbers yet": [
      ["", "Q1", "Q2"],
      ["North", "", ""],
    ],
    "a column of labels and numbers, no header row": [["A"], [1], [2]],
  };
  for (const [name, values] of Object.entries(shapes)) {
    it(`${name} says there is nothing to chart and leaves the box empty`, async () => {
      // A good chart first, so a leftover would show.
      rangeValues = [
        ["", "A", "B"],
        ["S", 1, 2],
      ];
      await gen();
      rangeValues = values;
      const r = await gen();
      expect(r.note).toMatch(/^Failed: .*nothing to chart/i);
      expect(r.note).toContain("Sheet1!A1:C3");
      expect(r.out).toBe("");
    });
  }

  it("a one-series, one-category selection is still a chart", async () => {
    rangeValues = [
      ["", "A"],
      ["S", 1],
    ];
    const r = await gen();
    expect(r.note).toMatch(/^Generated/);
    expect(JSON.parse(r.out).data.series).toHaveLength(1);
  });
});
