// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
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
});
