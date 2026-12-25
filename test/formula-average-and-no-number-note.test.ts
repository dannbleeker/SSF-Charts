// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import { evaluateFormula } from "../src/taskpane/sheet-formula";
import type { SheetModel } from "../src/taskpane/sheet-model";

/**
 * AVERAGE is AVG (Excel's name for it), and a pasted block whose formulas give no number says so:
 * they are gaps in the chart, as a text cell is, and nothing said it.
 */
const cells = [
  ["", "A", "B", "C"],
  ["S1", "2", "4", ""],
  ["S2", "", "", ""],
  ["S3", "", "", ""],
  ["S4", "", "", ""],
];

describe("AVERAGE", () => {
  it("reads AVERAGE as AVG, in any case", () => {
    expect(evaluateFormula(cells, "AVERAGE(B2:C2)")).toBe(3);
    expect(evaluateFormula(cells, "average(B2:C2)+1")).toBe(4);
    expect(evaluateFormula(cells, "AVG(B2:C2)")).toBe(3);
  });
});

function paste(text: string, at = [3, 1]) {
  const host = document.createElement("div");
  const model: SheetModel = { cells: cells.map((r) => r.slice()) };
  const said: { msg: string; params?: Record<string, string | number> }[] = [];
  mountDatasheet(
    host,
    model,
    () => {},
    () => {},
    (msg, params) => said.push({ msg, params }),
  );
  const e = new Event("paste", { cancelable: true }) as ClipboardEvent;
  Object.defineProperty(e, "clipboardData", { value: { getData: (t: string) => (t === "text/plain" ? text : "") } });
  host.querySelector<HTMLInputElement>(`input[data-row="${at[0]}"][data-col="${at[1]}"]`)!.dispatchEvent(e);
  return said;
}

describe("a paste whose formulas give no number", () => {
  it("counts the unreadable ones, a division by zero and the average of nothing, and says so once", () => {
    const said = paste("=B2*1,05\t=B2/0\t=AVERAGE(B3:C3)\r\n=B2^2\t=ROUND(B2)\t=SUM(B2:C2)\r\n");
    expect(said).toHaveLength(1);
    expect(said[0].msg).toMatch(/^\{n\} formulas gave no number/);
    expect(said[0].params).toEqual({ n: 5 });
  });
  it("says the singular for one", () => {
    const said = paste("=ROUND(B2)\t=SUM(B2:C2)\r\n1\t2\r\n");
    expect(said.map((s) => s.msg)).toEqual([expect.stringMatching(/^1 formula gave no number/)]);
  });
  it("names what a Danish or German hand gets wrong: ; between arguments and a comma as the decimal sign", () => {
    expect(paste("=SUM(B2;C2)\t5\r\n")[0].msg).toMatch(
      /commas between arguments \(not ;\) and a point as the decimal sign/,
    );
  });
  it("says nothing for formulas that read, over blank cells too", () => {
    expect(paste("=B2*2\t=SUM(B3:C3)\r\n=C3+1\t=AVERAGE(B2:C2)\r\n")).toEqual([]);
  });
});

describe("a typed formula that gives no number", () => {
  function mountSheet() {
    const host = document.createElement("div");
    const model: SheetModel = { cells: cells.map((r) => r.slice()) };
    const said: string[] = [];
    mountDatasheet(
      host,
      model,
      () => {},
      () => {},
      (msg) => said.push(msg),
    );
    const type = (r: number, c: number, text: string, leave = true) => {
      const el = host.querySelector<HTMLInputElement>(`input[data-row="${r}"][data-col="${c}"]`)!;
      el.value = text;
      el.dispatchEvent(new Event("input", { bubbles: true }));
      if (leave) el.dispatchEvent(new Event("change", { bubbles: true }));
    };
    return { said, type };
  }
  it("says so on leaving the cell, not on each keystroke", () => {
    const { said, type } = mountSheet();
    type(3, 1, "=ROUND(B2)", false);
    expect(said).toEqual([]);
    type(3, 1, "=ROUND(B2)");
    type(3, 2, "=B2*1,05");
    expect(said).toHaveLength(2);
    expect(said[0]).toMatch(/^1 formula gave no number/);
  });
  it("says nothing for a formula that reads, for a number, or for a header", () => {
    const { said, type } = mountSheet();
    type(3, 1, "=B2*2");
    type(3, 2, "5");
    type(0, 1, "=ROUND(B2)");
    expect(said).toEqual([]);
  });
});
