// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * Past 100,000 cells an edit does not redraw the preview and the pane says so. The note was posted
 * once and nothing took it back, so it stayed after the sheet shrank under the threshold and the
 * preview was drawing again, and it told a person with "Insert into slide" on the button to press
 * "Update".
 */
const grid = (rows: number, cols: number) =>
  Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => (r === 0 || c === 0 ? "x" : "1")));

describe("the preview-paused note", () => {
  beforeAll(async () => {
    installHost([makeSlide("s1")], []);
    await bootPane();
  });

  it("names the button the pane shows, and goes when the sheet shrinks and the preview redraws", async () => {
    const { state } = await import("../src/taskpane/pane-state");
    const { renderPreviewForEdit } = await import("../src/taskpane/preview");
    state.sheet.cells = grid(41, 2441); // 100,081 cells: past the pause threshold
    renderPreviewForEdit();
    await sleep(200);
    const paused = $("host-note").textContent ?? "";
    expect(paused).toMatch(/Preview paused/);
    expect($("insert").textContent, "no chart is being edited here").toBe("Insert into slide");
    expect(paused, "the note must not name only Update while the button says Insert").toMatch(/Insert or Update/);
    state.sheet.cells = grid(5, 5);
    renderPreviewForEdit();
    await sleep(300);
    expect($("host-note").textContent, "the preview is live again").not.toMatch(/Preview paused/);
  });
});
