// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import { rawCellValue, readNumberText } from "../src/taskpane/cell-number";
import { sheetToData, type SheetModel } from "../src/taskpane/sheet-model";

// Turkish writes the percent sign first: "%50", "-%0,2", "%12,5". It was a gap. Read where a trailing one is read, and not both.
describe("a percent sign ahead of the number", () => {
  it("reads as the trailing one does", () => {
    expect(rawCellValue("%50").n).toBe(50);
    expect(rawCellValue("50%").n).toBe(50);
    expect(rawCellValue("-%5").n).toBe(-5);
    expect(rawCellValue("%-5").n).toBe(-5);
    expect(readNumberText("-%0,2")).toMatchObject({ sign: -1, core: "0,2" });
  });
  it("not a percent sign on both sides, nor beside a currency sign, nor two ahead", () => {
    for (const text of ["%5%", "%$5", "$%5", "5%$", "%%5", "%"]) expect(rawCellValue(text).n, text).toBeNaN();
  });
  it("a pasted Turkish column is read as numbers with its decimal comma", () => {
    const host = document.createElement("div");
    const model: SheetModel = {
      cells: [
        ["", "A", "B"],
        ["S1", "", ""],
      ],
    };
    mountDatasheet(host, model, () => {});
    const e = new Event("paste", { cancelable: true }) as ClipboardEvent;
    Object.defineProperty(e, "clipboardData", {
      value: { getData: (t: string) => (t === "text/plain" ? "%12,5\t-%0,2\r\n" : "") },
    });
    host.querySelector<HTMLInputElement>('input[data-row="1"][data-col="1"]')!.dispatchEvent(e);
    expect(sheetToData(model).series[0].values).toEqual([12.5, -0.2]);
  });
});
