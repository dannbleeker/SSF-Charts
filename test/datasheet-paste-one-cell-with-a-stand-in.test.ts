// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";

/**
 * A one-cell paste of text holding a real "↵" or word joiner went to the browser's own paste, and the box read it back as a line break;
 * a block paste of the same text kept it as it was. Both go through the sheet's own paste now.
 */
function paste(text: string) {
  const host = document.createElement("div");
  let model: SheetModel = {
    cells: [
      ["", "A"],
      ["S", "1"],
    ],
  };
  mountDatasheet(host, model, (m) => (model = m));
  const e = new Event("paste", { cancelable: true, bubbles: true }) as ClipboardEvent;
  Object.defineProperty(e, "clipboardData", { value: { getData: (t: string) => (t === "text/plain" ? text : "") } });
  host.querySelector<HTMLInputElement>('input[data-row="0"][data-col="1"]')!.dispatchEvent(e);
  return { cell: model.cells[0][1], prevented: e.defaultPrevented };
}

describe("a one-cell paste of text with a stand-in character", () => {
  it("keeps a real arrow as an arrow, as a block paste does", () => {
    const r = paste("Q1↵Q2");
    expect(r.prevented, "left to the browser, which would read it back as a line break").toBe(true);
    expect(r.cell).toBe("Q1↵Q2");
  });
  it("keeps a word joiner too", () => {
    expect(paste("a⁠b").cell).toBe("a⁠b");
  });
  it("leaves plain text to the browser", () => {
    const r = paste("plain");
    expect(r.prevented).toBe(false);
  });
});
