// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { bootPane, importConfig, optionLabel } from "./helpers/pane-boot";

// The lists types.ts (Decorations.labelContent) and the manual give.
const READS = [
  "stacked",
  "clustered",
  "stacked100",
  "line",
  "combo",
  "mekko",
  "pie",
  "doughnut",
  "scatter",
  "bubble",
  "waterfall",
  "butterfly",
  "funnel",
];
const IGNORES = [
  "area",
  "gantt",
  "boxplot",
  "radar",
  "heatmap",
  "tilemap",
  "cascade",
  "waffle",
  "treemap",
  "sunburst",
  "violin",
  "candlestick",
];

describe("Label content is offered only for the kinds that read it", () => {
  it("shows the control for every kind that reads labelContent and hides it for the rest", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const wrong: string[] = [];
    for (const kind of [...READS, ...IGNORES]) {
      await importConfig(sampleConfig(kind as any));
      const shown = !!optionLabel("Label content");
      if (shown !== READS.includes(kind)) wrong.push(`${kind}: ${shown ? "shown" : "hidden"}`);
    }
    expect(wrong).toEqual([]);
  }, 120_000);
});
