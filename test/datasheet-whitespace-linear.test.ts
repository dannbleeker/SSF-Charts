import { describe, expect, it } from "vitest";
import { dataToSheet, sheetToData } from "../src/taskpane/sheet-model";
import { sampleConfig } from "../src/core/samples";

/**
 * A cell is user text. `text.replace(/\s*%$/, "")` backtracks from every space of a long run of
 * whitespace that does not end in a percent sign: quadratic, 4 s for 80,000 spaces in one cell.
 */
const timeIt = (cell: string): number => {
  const sheet = dataToSheet(sampleConfig("clustered").data);
  sheet.cells[1][1] = cell;
  const t = performance.now();
  sheetToData(sheet);
  return performance.now() - t;
};

describe("reading a cell is linear in its length", () => {
  it("a number, 80,000 spaces, then a letter", () => {
    const ms = timeIt("1" + " ".repeat(80000) + "x");
    expect(ms, `${Math.round(ms)} ms`).toBeLessThan(500);
  });
  it("80,000 spaces before a letter, and between a number and its percent sign", () => {
    expect(timeIt(" ".repeat(80000) + "x")).toBeLessThan(500);
    expect(timeIt("12" + " ".repeat(80000) + "%")).toBeLessThan(500);
  });
  it("still reads 5 %, 5% and 5  % as five", () => {
    const sheet = dataToSheet(sampleConfig("clustered").data);
    for (const [i, text] of ["5 %", "5%", "5  %"].entries()) sheet.cells[1][i + 1] = text;
    expect(sheetToData(sheet).series[0].values.slice(0, 3)).toEqual([5, 5, 5]);
  });
});

describe("the paste sniffer is linear too", () => {
  it("a comma number followed by a long run of spaces and a digit", async () => {
    const { parseClipboardGrid } = await import("../src/taskpane/clipboard-grid");
    const line = "3,5" + " ".repeat(80000) + "1";
    const t = performance.now();
    parseClipboardGrid(`${line}\n${line}`);
    expect(performance.now() - t).toBeLessThan(500);
  });
});
