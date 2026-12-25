import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * A line's point label that stands over its own error whisker is lifted above the whisker's upper cap, or beyond it
 * sideways. It went there without looking: with two series close together, "100" (Actual) was set down on "112" (Plan).
 */
const chart = (over: Partial<ChartConfig>): ChartConfig =>
  ({
    kind: "line",
    width: 520,
    height: 320,
    decorations: { segmentLabels: true },
    data: {
      categories: ["Q1", "Q2", "Q3", "Q4"],
      series: [
        { name: "Actual", values: [100, 104, 98, 110] },
        { name: "Plan", values: [112, 108, 115, 112] },
        { name: "Error", values: [10, 12, 9, 11] },
      ],
    },
    ...over,
  }) as ChartConfig;

const labels = (nodes: SceneNode[]) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && /^label-\d+-\d+$/.test(n.name ?? ""));
const touching = (nodes: SceneNode[]) => {
  const ls = labels(nodes).map((t) => ({ name: t.name, b: tightBox(t) }));
  const out: string[] = [];
  for (let i = 0; i < ls.length; i++)
    for (let j = i + 1; j < ls.length; j++) {
      const a = ls[i].b;
      const b = ls[j].b;
      if (a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y)
        out.push(`${ls[i].name} ${ls[j].name}`);
    }
  return out;
};

describe("a point label lifted off its error whisker", () => {
  it("does not land on another label (upright)", () => {
    expect(touching(buildChart(chart({})).nodes)).toEqual([]);
  });

  it("does not land on another label (sideways)", () => {
    expect(touching(buildChart(chart({ horizontal: true, width: 420, height: 360 })).nodes)).toEqual([]);
  });

  it("never climbs past the label of a line above it, whose number it would seem to be", () => {
    const three = chart({
      height: 330,
      data: {
        categories: ["Jan", "Feb", "Mar", "Apr", "May", "Jun"],
        series: [
          { name: "North", values: [60, 72, 65, 80, 78, 90] },
          { name: "South", values: [74, 86, 80, 95, 93, 104] },
          { name: "Error", values: [8, 8, 9, 9, 8, 8] },
        ],
      },
    });
    const ls = labels(buildChart(three).nodes);
    for (let c = 0; c < 6; c++) {
      const y = (s: number) => tightBox(ls.find((t) => t.name === `label-${s}-${c}`)!).y;
      expect(y(0), `North's label over South's at category ${c}`).toBeGreaterThan(y(1));
    }
  });

  it("is still lifted above the cap where the way is clear", () => {
    const solo = chart({
      data: {
        categories: ["Q1", "Q2", "Q3", "Q4"],
        series: [
          { name: "Actual", values: [100, 104, 98, 110] },
          { name: "Error", values: [10, 12, 9, 11] },
        ],
      },
    });
    const nodes = buildChart(solo).nodes;
    const label = labels(nodes).find((t) => t.name === "label-0-0")!;
    const cap = nodes.find((n) => n.kind === "line" && n.name === "error-cap-hi-0");
    if (!cap || cap.kind !== "line") throw new Error("no cap");
    expect(tightBox(label).y + tightBox(label).h).toBeLessThanOrEqual(cap.y1);
  });
});
