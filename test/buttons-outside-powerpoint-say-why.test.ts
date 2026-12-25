// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

afterAll(async () => {
  await sleep(250);
});
const IDS = [
  "insert",
  "load-selection",
  "explode",
  "same-scale",
  "same-scale-sel",
  "json-insert-batch",
  "agenda-insert",
  "demo-insert",
  "harvey-insert",
  "check-insert",
  "flow-insert",
  "kpi-insert",
  "table-insert",
  "style-to-deck",
  "style-from-deck",
  "style-deck-theme",
];

describe("Buttons that need PowerPoint", () => {
  it("give one reason in a browser, and keep their own title in PowerPoint", async () => {
    installHost([makeSlide("s1")]);
    (globalThis as any).Office.context.host = undefined;
    await bootPane();
    for (const id of IDS) expect($(id).title, id).toBe("Needs PowerPoint: this pane is open in a browser.");

    installHost([makeSlide("s1")]);
    await bootPane();
    for (const id of IDS) expect($(id).title, id).not.toContain("Needs PowerPoint");
    expect($("explode").title).toBe("Re-draw the selected picture chart as native, editable shapes");
  });

  it("keeps both after the options panel is rebuilt (Use deck theme is made anew)", async () => {
    installHost([makeSlide("s1")]);
    (globalThis as any).Office.context.host = undefined;
    await bootPane();
    await importConfig(sampleConfig("waterfall"));
    const theme = $<HTMLButtonElement>("style-deck-theme");
    expect(theme.disabled).toBe(true);
    expect(theme.title).toBe("Needs PowerPoint: this pane is open in a browser.");
  });
});
