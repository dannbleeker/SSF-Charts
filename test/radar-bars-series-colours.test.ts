import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";

const uses = (cfg: any, hex: string) =>
  JSON.stringify(buildChart(cfg).nodes.map((n: any) => [n.fill, n.stroke]))
    .toLowerCase()
    .includes(hex);
const withColors = (radar: any) => {
  const s = sampleConfig("radar") as any;
  const first = { ...s.data.series[0], colors: s.data.series[0].values.map(() => "#654321") };
  return { ...s, radar, data: { ...s.data, series: [first] } };
};

// The docs (skill/reference.md, MANUAL, types.ts) say exactly this: series.colors is drawn by
// radar only as bars with one series, and not by the polygon.
describe("radar and series.colors", () => {
  it("one-series radar bars draw them", () => expect(uses(withColors({ bars: true }), "#654321")).toBe(true));
  it("the radar polygon does not", () => expect(uses(withColors({}), "#654321")).toBe(false));
});
