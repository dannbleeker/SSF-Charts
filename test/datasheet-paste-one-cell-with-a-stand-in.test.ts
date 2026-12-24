// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";

/**
 * A one-cell paste of text holding a real "↵" or word joiner went to the browser's own paste, and the box read it back as a line break.
 * It goes in as the box shows it now, at the caret and over the selection only, like an ordinary paste.
 */
function paste(text: string, caret: [number, number] | null = null) {
  const host = document.createElement("div");
  let model: SheetModel = {
    cells: [
      ["", "ABCD"],
      ["S", "1"],
    ],
  };
  const changes: number[] = [];
  mountDatasheet(host, model, (m) => {
    model = m;
    changes.push(1);
  });
  const box = host.querySelector<HTMLInputElement>('input[data-row="0"][data-col="1"]')!;
  if (caret) box.setSelectionRange(caret[0], caret[1]);
  const inputs: string[] = [];
  box.addEventListener("input", (ev) => inputs.push((ev as InputEvent).inputType));
  const e = new Event("paste", { cancelable: true, bubbles: true }) as ClipboardEvent;
  Object.defineProperty(e, "clipboardData", { value: { getData: (t: string) => (t === "text/plain" ? text : "") } });
  box.dispatchEvent(e);
  return { cell: model.cells[0][1], prevented: e.defaultPrevented, inputs, changes: changes.length, shown: box.value };
}

describe("a one-cell paste of text with a stand-in character", () => {
  it("keeps a real arrow as an arrow, replacing only the selection", () => {
    const r = paste("Q1↵Q2", [1, 3]);
    expect(r.prevented).toBe(true);
    expect(r.cell).toBe("AQ1↵Q2D");
    expect(r.shown).toBe("AQ1\u2060↵Q2D");
  });
  it("inserts at the caret when nothing is selected", () => {
    expect(paste("x\u2060y", [2, 2]).cell).toBe("ABx\u2060yCD");
  });
  it("is one edit with the input event an ordinary paste has", () => {
    const r = paste("Q1↵Q2", [0, 4]);
    expect(r.cell).toBe("Q1↵Q2");
    expect(r.inputs).toEqual(["insertFromPaste"]);
    expect(r.changes).toBe(1);
  });
  it("leaves plain text to the browser", () => {
    const r = paste("plain");
    expect(r.prevented).toBe(false);
  });
});
