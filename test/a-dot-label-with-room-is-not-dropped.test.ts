import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";

/** A label of a later category, not yet moved or dropped, once took the only free place of an earlier one for good. */
describe("a dot label with free room is drawn", () => {
  it("beside lollipops with long labels, whatever the labels still to be placed stood on", () => {
    const cfg = sampleConfig("clustered");
    cfg.width = 640;
    cfg.height = 360;
    delete cfg.title;
    cfg.data = {
      categories: Array.from({ length: 12 }, (_, i) => `Category number ${i}`),
      series: Array.from({ length: 4 }, (_, s) => ({
        name: `Series ${s}`,
        values: Array.from({ length: 12 }, (_, i) => ((i * 7 + s * 13) % 97) + s),
      })),
    };
    cfg.decorations = {
      barStyle: "lollipop",
      segmentLabels: true,
      labelContent: ["value", "percent", "series", "category"],
    };
    const names = buildChart(cfg).nodes.map((n) => n.name);
    // "91 Series 3 Category number 7", beside its neighbours for categories 5 and 6.
    expect(names).toEqual(expect.arrayContaining(["label-3-5", "label-3-6", "label-3-7"]));
  });
});
