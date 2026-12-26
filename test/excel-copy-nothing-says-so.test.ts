// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";
import { generate, installExcel, sheet, table } from "./helpers/excel-fake-sheet";

/**
 * COPY WITH NOTHING GENERATED SAYS SO.
 *
 * The handler read `if (!out) return;`, so Copy on an empty box did nothing and said
 * nothing, which reads as a broken button. Every other outcome of the button (copied,
 * could not copy, no clipboard) is in `#note`; this one was the only silence left.
 */
describe("excel Copy with nothing generated", () => {
  it("puts a note on the pane that names the way out", async () => {
    await installExcel();
    sheet.reset();
    table(0, 0, 2, 2);
    await generate({ r0: 0, c0: 0, rows: 1, cols: 1 }); // fails: output stays empty
    const note = document.getElementById("note")!;
    note.textContent = "";
    (document.getElementById("copy") as HTMLButtonElement).click();
    await new Promise((r) => setTimeout(r, 20));
    expect(note.textContent).toBe("Nothing to copy — press Generate first.");
  });

  it("does not point at Generate where the page runs outside Excel and Generate is off", async () => {
    vi.resetModules();
    vi.stubGlobal("Excel", undefined);
    vi.stubGlobal("Office", undefined);
    document.body.innerHTML =
      '<select id="kind"></select><button id="generate"></button><button id="copy"></button><textarea id="output"></textarea><p id="note"></p>';
    await import("../src/excel/excel");
    document.getElementById("copy")!.click();
    expect(document.getElementById("note")!.textContent).toBe("Nothing to copy — Generate works inside Excel only.");
    vi.unstubAllGlobals();
  });
});
