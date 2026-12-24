import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { inkOf, textsOf } from "./helpers/label-ink";

/**
 * A gantt with extra text columns ("Cost k€", "FTE") on a calendar timeline: the
 * first tick label is centred on the plot's left edge and reached into the gutter,
 * onto the last column head ("FTE" over "29 Dec" at 480 pt). It starts past the heads.
 */

const day = (iso: string) => Math.round(Date.parse(iso) / 86400000);
const chart = (width: number, columns: boolean): ChartConfig =>
  ({
    kind: "gantt",
    width,
    height: 240,
    data: {
      categories: ["Spec", "Build", "Review", "Ship"],
      series: [
        { name: "Start", values: [day("2026-01-05"), day("2026-01-08"), day("2026-01-15"), day("2026-01-20")] },
        { name: "End", values: [day("2026-01-08"), day("2026-01-15"), day("2026-01-20"), day("2026-01-22")] },
        ...(columns
          ? [
              { name: "Column Cost k€", values: [120, 45, 75, 260] },
              { name: "Column FTE", values: [2, 1, 1, 3] },
            ]
          : []),
      ],
      dates: true,
    },
  }) as ChartConfig;

describe("the first timeline label next to the gutter column heads", () => {
  it("never touches a column head, at common widths", () => {
    const bad: string[] = [];
    for (const width of [320, 360, 400, 480, 560, 640, 800]) {
      const texts = textsOf(buildChart(chart(width, true)));
      const heads = texts.filter((t) => /^col-head-/.test(t.name ?? "")).map(inkOf);
      for (const tick of texts.filter((t) => t.name === "timeline").map(inkOf))
        for (const h of heads) if (Math.min(h.x1, tick.x1) - Math.max(h.x0, tick.x0) > -1) bad.push(`${width}`);
    }
    expect(bad).toEqual([]);
  });

  it("a gantt with no extra columns keeps its first label on its tick", () => {
    const { nodes } = buildChart(chart(480, false));
    const tick = nodes.find((n) => n.kind === "line" && n.name === "gridline");
    const label = nodes.find((n) => n.kind === "text" && n.name === "timeline");
    if (tick?.kind !== "line" || label?.kind !== "text") throw new Error("missing");
    expect(label.x + label.w / 2).toBeCloseTo(tick.x1, 1);
  });
});
