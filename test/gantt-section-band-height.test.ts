import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { RectNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * A section band is its row's slot less two points of air. Past ~140 rows at
 * 480x300 a slot is under two points, and the band's height went negative.
 */
const gantt = (n: number): ChartConfig => {
  const cats = Array.from({ length: n }, (_, i) => (i % 5 === 0 ? `Phase ${i / 5}` : `Task ${i}`));
  const mk = (f: (i: number) => number) => cats.map((_, i) => (i % 5 === 0 ? null : f(i)));
  return {
    ...JSON.parse(JSON.stringify(sampleConfig("gantt"))),
    width: 480,
    height: 300,
    data: {
      categories: cats,
      series: [
        { name: "Start", values: mk((i) => i) },
        { name: "End", values: mk((i) => i + 3) },
      ],
    },
  } as ChartConfig;
};

describe("gantt section bands", () => {
  it("150 rows draw no band of negative height", () => {
    const rects = buildChart(gantt(150)).nodes.filter((x): x is RectNode => x.kind === "rect");
    expect(rects.filter((r) => r.h < 0 || r.w < 0).map((r) => `${r.name} h=${r.h}`)).toEqual([]);
  });
  it("a band is skipped, not drawn as a sliver, once its slot cannot hold one", () => {
    const rects = buildChart(gantt(150)).nodes.filter((x): x is RectNode => /^section-\d+$/.test(x.name ?? ""));
    for (const r of rects) expect(r.h).toBeGreaterThan(0);
  });
  it("a gantt whose slots hold their bands still draws every one", () => {
    const sections = buildChart(gantt(20)).nodes.filter((x) =>
      /^section-\d+$/.test((x as { name?: string }).name ?? ""),
    );
    expect(sections).toHaveLength(4);
  });
});
