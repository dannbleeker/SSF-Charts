// @vitest-environment jsdom
import { beforeAll, describe, expect, it, vi } from "vitest";

/**
 * A data cell that holds text and no number ("n/a", "tbd") is a gap in the chart, as the manual says, and the Excel page said
 * nothing: a sheet with three of them read as complete. Found driving the page in Excel for the web, 2026-12-23. The note under the
 * JSON now counts them, singular and plural, and counts nothing that is not such a cell.
 */
let R: { values: unknown[][] } = { values: [] };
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
            address: "Sheet1!A1:D3",
          }),
        },
        sync: async () => {},
      }),
  });
  await import("../src/excel/excel");
});

async function generate(values: unknown[][], kind = "stacked", transpose = false): Promise<string> {
  R = { values };
  (document.getElementById("kind") as HTMLSelectElement).value = kind;
  (document.getElementById("transpose") as HTMLInputElement).checked = transpose;
  document.getElementById("generate")!.click();
  await new Promise((r) => setTimeout(r, 0));
  return document.getElementById("note")!.textContent ?? "";
}

const SAYS = /data cells? (?:holds?|hold) no number/;

describe("the note counts data cells that hold no number", () => {
  it("says one in the singular", async () => {
    const note = await generate([
      ["", "Q1", "Q2", "Q3"],
      ["Nord", 1, "n/a", 3],
    ]);
    expect(note).toContain(
      "1 data cell holds no number (text, an error such as #N/A, or TRUE/FALSE) and was read as empty.",
    );
  });

  it("says several in the plural, in a transposed selection too", async () => {
    const rows = [
      ["", "Nord", "Syd"],
      ["Q1", "tbd", 2],
      ["Q2", "n/a", 4],
      ["Q3", 5, "-"],
    ];
    expect(await generate(rows, "stacked", true)).toContain(
      "3 data cells hold no number (text, errors such as #N/A, or TRUE/FALSE) and were read as empty.",
    );
    expect(await generate(rows, "stacked", false)).toContain(
      "3 data cells hold no number (text, errors such as #N/A, or TRUE/FALSE) and were read as empty.",
    );
  });

  it("counts neither blanks, labels, percents, formulas nor numbers", async () => {
    const note = await generate([
      ["", "Q1 (text label)", "Q2", "Q3"],
      ["Region: Nord", 1, "", "35%"],
      ["Syd", "=1+2", " ", 4],
    ]);
    expect(note).toContain("Generated from");
    expect(note).not.toMatch(SAYS);
  });

  it("does not count the marks a waterfall accepts as a total", async () => {
    const note = await generate(
      [
        ["", "Start", "Gain", "End", "Sum"],
        ["Bridge", 10, 5, "e", "Σ"],
      ],
      "waterfall",
    );
    expect(note).not.toMatch(SAYS);
  });

  it("stands beside the left-out part, not in place of it", async () => {
    const note = await generate([
      ["", "Q1", "Q2"],
      ["Nord", "tbd", 2],
    ]);
    expect(note).toMatch(/^Generated from Sheet1!A1:D3.* 1 data cell holds no number/);
  });
});

describe("errors and TRUE/FALSE are counted, and the sentence says so", () => {
  it("counts #N/A, #DIV/0! and TRUE/FALSE as cells that hold no number", async () => {
    const note = await generate([
      ["", "Q1", "Q2", "Q3", "Q4"],
      ["Nord", "#N/A", "#DIV/0!", true, false],
    ]);
    expect(note).toContain(
      "4 data cells hold no number (text, errors such as #N/A, or TRUE/FALSE) and were read as empty.",
    );
  });
});
