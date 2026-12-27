// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

afterAll(async () => {
  await sleep(250);
});

/** The pane says, under the preview, which categories of a tile map name no tile and so are not drawn. */
const hint = () => $<HTMLElement>("unmatched-regions-hint");
const tilemap = (categories: string[], map = "europe") => ({
  kind: "tilemap",
  map,
  data: { categories, series: [{ name: "S", values: categories.map((_, i) => 10 + i) }] },
});

describe("a tile map's unmatched categories are said in the pane", () => {
  it("names the first few, cut short, and how many", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(tilemap(["DE", "FR", "Germany", "XX", "Spain", "Italia", "A very long name that is cut short"]));
    expect(hint().hidden).toBe(false);
    expect(hint().textContent).toBe(
      "5 categories match no tile of the map and are not drawn: Germany, XX, Spain, and 2 more.",
    );
  });

  it("says one in the singular, and goes when every category is drawn (UK and EL included)", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(tilemap(["DE", "Germany"]));
    expect(hint().textContent).toBe("1 category matches no tile of the map and is not drawn: Germany.");
    await importConfig(tilemap(["DE", "UK", "EL"]));
    expect(hint().hidden).toBe(true);
    expect(hint().textContent).toBe("");
  });

  it("names a region given twice, whose first number is not drawn", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(tilemap(["DE", "FR", "de", "Germany"]));
    expect(hint().textContent).toBe(
      "1 category matches no tile of the map and is not drawn: Germany. Listed more than once: DE. The last value of each is drawn.",
    );
  });

  it("names a day a calendar is given twice", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const categories = ["2026-01-05", "2026-01-06", "2026-01-06"];
    const data = { categories, series: [{ name: "S", values: [1, 2, 3] }] };
    await importConfig({ kind: "heatmap", heatmap: { calendar: true }, data });
    expect(hint().textContent).toBe("Listed more than once: 2026-01-06. The last value of each is drawn.");
  });

  it("says nothing for a chart that is not a tile map", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig({ kind: "clustered", data: { categories: ["Germany"], series: [{ name: "S", values: [1] }] } });
    expect(hint().hidden).toBe(true);
  });

  it("goes when the preview is paused for a large sheet, or could not be drawn: it would describe a preview that is not there", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { state } = await import("../src/taskpane/pane-state");
    const { renderPreviewForEdit, drawPreview } = await import("../src/taskpane/preview");
    await importConfig(tilemap(["DE", "Germany"]));
    expect(hint().hidden).toBe(false);
    const kept = state.sheet.cells;
    state.sheet.cells = Array.from({ length: 41 }, () => Array.from({ length: 2441 }, () => "1"));
    renderPreviewForEdit();
    expect(hint().hidden, "paused").toBe(true);
    expect(hint().textContent).toBe("");
    state.sheet.cells = kept;
    drawPreview();
    expect(hint().hidden, "drawn again").toBe(false);
    state.sheet.cells = null as never;
    drawPreview();
    expect($("preview").textContent, "precondition: the draw failed").toMatch(/Could not render/);
    expect(hint().hidden, "could not be drawn").toBe(true);
  });
});
