import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { RectNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** A number in front of a gap's hatch stands on a plate. On a chart without a background the plate had no paint, and a moved number left it behind. */
const inFront = (more: object = {}) =>
  ({
    kind: "waterfall",
    horizontal: true,
    width: 480,
    height: 300,
    waterfall: { totalIndices: [2] },
    data: {
      categories: ["Start", "Price", "Volume"],
      series: [
        { name: "D", values: [114, 36, null] },
        { name: "Target", values: [null, null, -99] },
      ],
    },
    ...more,
  }) as ChartConfig;
const plates = (cfg: ChartConfig) =>
  buildChart(cfg).nodes.filter((n): n is RectNode => n.kind === "rect" && /plate/.test(n.name ?? ""));

describe("the plate under a text", () => {
  it.each(["none", "transparent", "#00000000"])("is white on a chart whose background is %s", (background) => {
    expect(plates(inFront({ style: { background } })).map((p) => p.fill)).toEqual(["#ffffff"]);
    const rings = { ...sampleConfig("radar"), radar: { bars: true }, style: { background } } as ChartConfig;
    for (const p of plates(rings)) expect(p.fill).toBe("#ffffff");
  });

  it("goes where its number is moved to", () => {
    const [at] = plates(inFront());
    const [moved] = plates(inFront({ labelOffsets: { "label-2": { dx: 5, dy: -30 } } }));
    expect([moved.x - at.x, moved.y - at.y]).toEqual([5, -30]);
  });
});
