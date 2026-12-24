// @vitest-environment jsdom
import { beforeAll, describe, expect, it, vi } from "vitest";

/** A selection bigger than a chart holds is still generated whole, and the note says what the chart will keep. */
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

const note = () => document.getElementById("note")!.textContent ?? "";

describe("a selection past the chart's series or category limit", () => {
  it("365 series of 3 categories: said, with the counts", async () => {
    R = { values: [["", "a", "b", "c"], ...Array.from({ length: 365 }, (_, i) => ["s" + i, 1, 2, 3])] };
    const data = await generated();
    expect(data.series.length).toBe(365);
    expect(note()).toContain("Used the first 256 series and 3 categories of 365 × 3");
  });

  it("365 series of 1 category says '1 category', not '1 categories'", async () => {
    R = { values: [["", "a"], ...Array.from({ length: 365 }, (_, i) => ["s" + i, 1])] };
    await generated();
    expect(note()).toContain("Used the first 256 series and 1 category of 365 × 1");
  });

  it("a table that fits says nothing about limits", async () => {
    R = {
      values: [
        ["", "a", "b"],
        ["x", 1, 2],
      ],
    };
    await generated();
    expect(note()).toContain("Generated from");
    expect(note()).not.toContain("Used the first");
  });
});
