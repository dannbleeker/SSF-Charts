import { describe, expect, it } from "vitest";
import { describeChart } from "../src/core/chart";
import type { ChartConfig, ChartKind } from "../src/core/types";

const two = (kind: ChartKind, extra: Partial<ChartConfig> = {}): ChartConfig => ({
  kind,
  width: 480,
  height: 300,
  data: {
    categories: ["North", "South", "East"],
    series: [
      { name: "Sales", values: [10, 20, 30] },
      { name: "Other year", values: [12, 18, 33] },
    ],
  },
  ...extra,
});

const ONE = { categories: ["a", "b"], series: [{ name: "x", values: [1, 2] }] };

describe("describeChart lists the series a kind draws, not every row", () => {
  it.each(["pie", "doughnut", "waffle", "funnel", "treemap", "sunburst", "cascade"] as ChartKind[])(
    "%s draws the first series only",
    (kind) => {
      const d = describeChart(two(kind));
      expect(d).toContain("1 data series: Sales");
      expect(d).not.toContain("Other year");
    },
  );

  it("a pie names the second series when it is drawn as the radius", () => {
    expect(describeChart(two("pie", { pie: { variableRadius: true } }))).toContain("2 data series: Sales, Other year");
    const radiusRow = two("pie");
    radiusRow.data.series[1].name = "Radius";
    expect(describeChart(radiusRow)).toContain("2 data series: Sales, Radius");
    // a doughnut has no radius to encode
    expect(describeChart(two("doughnut", { pie: { variableRadius: true } }))).toContain("1 data series: Sales");
  });

  it("a butterfly draws two series, or all of them when it splits", () => {
    const three = two("butterfly");
    three.data.series.push({ name: "Third", values: [1, 2, 3] });
    expect(describeChart(three)).toContain("2 data series: Sales, Other year");
    expect(describeChart({ ...three, butterfly: { split: 2 } })).toContain("3 data series");
  });

  it("a tile map draws every series only as glyph bars", () => {
    const map = (extra: Partial<ChartConfig> = {}) =>
      two("tilemap", {
        width: 900,
        height: 600,
        map: "us",
        ...extra,
        data: { ...two("tilemap").data, categories: ["CA", "TX", "NY"] },
      });
    expect(describeChart(map())).toContain("1 data series: Sales");
    expect(describeChart(map({ tilemap: { glyph: "bars" } }))).toContain("2 data series");
  });

  it("a column chart still lists all of them", () => {
    expect(describeChart(two("clustered"))).toContain("2 data series: Sales, Other year");
  });
});

describe("describeChart counts what is drawn when names are missing", () => {
  it("counts an unnamed series and names the rest", () => {
    const cfg = two("clustered");
    cfg.data.series[0].name = "";
    expect(describeChart(cfg)).toContain("2 data series, 1 named: Other year");
    cfg.data.series[1].name = "";
    expect(describeChart(cfg)).toContain("2 data series.");
  });

  it("counts a blank category and names the rest", () => {
    const cfg = two("clustered");
    cfg.data.categories = ["North", "", "East"];
    expect(describeChart(cfg)).toContain("3 categories, 2 named: North, East");
  });

  it("leaves a waterfall's blank spacer out of the count", () => {
    const cfg = two("waterfall", { waterfall: { spacerIndices: [1] } });
    cfg.data.categories = ["Start", "", "End"];
    expect(describeChart(cfg)).toContain("2 categories: Start, End");
  });
});

describe("describeChart on a config nobody has cleaned", () => {
  it.each([
    [{ kind: "heatmap" }, "heatmap."],
    [{ kind: "pie", data: ONE, pie: { breakout: 5 } }, "pie chart. 1 data series: x. 2 categories: a, b."],
    [
      { kind: "waterfall", data: ONE, waterfall: { spacerIndices: 7 } },
      "waterfall chart. 1 data series: x. 2 categories: a, b.",
    ],
  ])("%j is described, not thrown on", (cfg, said) => {
    expect(describeChart(cfg as unknown as ChartConfig)).toBe(said);
  });
});
