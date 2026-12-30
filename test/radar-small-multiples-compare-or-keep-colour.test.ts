import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const radar = (extra: Partial<ChartConfig>): ChartConfig => ({
  kind: "radar",
  width: 480,
  height: 300,
  data: {
    categories: ["Speed", "Cost", "Quality", "Reach"],
    series: [
      { name: "Us", values: [10, 2000, 4.8, 90], color: "#ff0000" },
      { name: "Them", values: [1, 200, 0.5, 9], color: "#000000" },
    ],
  },
  ...extra,
});

describe("small multiples of a radar chart", () => {
  it("are not drawn where each spoke is scaled against the other series", () => {
    const whole = buildChart(radar({ radar: { perSpoke: true } }));
    expect(buildChart(radar({ radar: { perSpoke: true }, multiples: {} }))).toEqual(whole);
  });

  it("are not drawn where the chart shades the peers' range", () => {
    const whole = buildChart(radar({ decorations: { radarBand: true } }));
    expect(buildChart(radar({ decorations: { radarBand: true }, multiples: {} }))).toEqual(whole);
  });

  it("have a ring at or beyond the highest value", () => {
    const data = {
      categories: ["A", "B", "C"],
      series: [
        { name: "Us", values: [9, 4, 2] },
        { name: "Them", values: [3, 5, 1] },
      ],
    };
    const ticks = buildChart(radar({ data, multiples: {} })).nodes.flatMap((n) =>
      n.kind === "text" && /^p0-tick/.test(n.name ?? "") ? [Number(n.text)] : [],
    );
    expect(Math.max(...ticks)).toBeGreaterThanOrEqual(9);
  });

  it("give each panel of radial bars its series' colour", () => {
    const nodes = buildChart(radar({ radar: { bars: true }, multiples: {} })).nodes;
    const fills = (panel: string) =>
      new Set(nodes.flatMap((n) => (n.kind === "wedge" && n.name?.startsWith(`${panel}-bar-`) ? [n.fill] : [])));
    expect([...fills("p0")]).toEqual(["#ff0000"]);
    expect([...fills("p1")]).toEqual(["#000000"]);
  });
});
