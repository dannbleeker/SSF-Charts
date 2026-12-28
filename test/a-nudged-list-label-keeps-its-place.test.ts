// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, exportCfg, sleep } from "./helpers/pane-boot";

/**
 * A label's nudge is kept under its place in a list. The list of value lines is built anew by two boxes, and each panel of small
 * multiples has a list of callouts of its own: the nudge of one label went to another, or was lost.
 */
afterEach(() => vi.resetModules());
const NUDGE = { dx: 100, dy: -10 };
async function open(cfg: object) {
  installHost([makeSlide("s1")]);
  await bootPane();
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(cfg);
  $("json-import").click();
  await sleep(60);
}

describe("the nudge of a label numbered by its place in a list", () => {
  it("stays with its value line when the mean before it goes and comes back", async () => {
    const cfg = sampleConfig("clustered");
    await open({
      ...cfg,
      decorations: { ...cfg.decorations, valueLines: [{ mode: "mean" }, { mode: "value", value: 45 }] },
      labelOffsets: { "value-line-label-1": NUDGE, "category-0": NUDGE },
    });
    const mean = document.querySelector<HTMLInputElement>('[aria-label="Value line: mean"]')!;
    mean.click();
    expect(exportCfg().labelOffsets).toEqual({ "value-line-label-0": NUDGE, "category-0": NUDGE });
    mean.click();
    expect(exportCfg().labelOffsets).toEqual({ "value-line-label-1": NUDGE, "category-0": NUDGE });
  });

  it("is kept in small multiples, where every panel numbers its own callouts", async () => {
    const { shiftIndexFields } = await import("../src/taskpane/index-shift");
    const { state } = await import("../src/taskpane/pane-state");
    state.kind = "clustered";
    state.extras = { multiples: { columns: 2 }, labelOffsets: { "callout-text-0": NUDGE } } as never;
    state.decorations.callouts = [
      { category: 0, series: 0, text: "first" },
      { category: 2, series: 1, text: "second" },
    ];
    shiftIndexFields({ kind: "category-remove", index: 0 });
    expect(state.decorations.callouts).toHaveLength(1);
    expect({ ...(state.extras.labelOffsets as object) }).toEqual({ "callout-text-0": NUDGE });
  });

  it.each([[2], [1]])("follows a callout that is on every panel, with %i series", async (series) => {
    const cfg = sampleConfig("clustered");
    await open({
      ...cfg,
      multiples: true,
      data: { ...cfg.data, series: cfg.data.series.slice(0, series) },
      decorations: {
        callouts: [
          { category: 0, text: "first" },
          { category: 2, text: "second" },
        ],
      },
      labelOffsets: { "callout-text-1": NUDGE },
    });
    const { shiftIndexFields } = await import("../src/taskpane/index-shift");
    shiftIndexFields({ kind: "category-remove", index: 0 });
    expect(exportCfg().labelOffsets).toEqual({ "callout-text-0": NUDGE });
  });
});
