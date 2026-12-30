import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const cfg: ChartConfig = {
  kind: "clustered",
  horizontal: true,
  width: 480,
  height: 300,
  data: {
    categories: ["A", "B", "C", "D", "E", "F", "G", "H"],
    series: [
      { name: "2024", values: [58, 65, 69, 38, 69, 89, 83, 83] },
      { name: "2025", values: [32, 50, 40, 33, 71, 55, 31, 81] },
    ],
  },
  decorations: { barStyle: "range", segmentLabels: true, seriesLabels: true },
};

it("moves no number of a sideways dumbbell nearer to another category's dots than its own", () => {
  const nodes = buildChart(cfg).nodes;
  const rows = [...new Set(nodes.flatMap((n) => (n.kind === "ellipse" ? [n.cy] : [])))].sort((a, b) => a - b);
  const strayed = nodes.flatMap((n) => {
    const [, c] = /^label-\d+-(\d+)$/.exec(n.name ?? "") ?? [];
    if (n.kind !== "text" || c === undefined) return [];
    const middle = n.y + n.h / 2;
    const nearest = rows.reduce((b, y, i) => (Math.abs(y - middle) < Math.abs(rows[b] - middle) ? i : b), 0);
    return nearest === +c ? [] : [`${n.name} ${n.text}`];
  });
  expect(rows).toHaveLength(8);
  expect(strayed).toEqual([]);
});
