import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

it.each(["scatter", "bubble"] as const)("the bars beside a %s chart begin and end on its ticks", (kind) => {
  const at = Array.from({ length: 18 }, (_, i) => i * 6);
  const { nodes } = buildChart({
    kind,
    data: {
      categories: at.map((v) => `P${v}`),
      series: [
        { name: "X", values: at },
        { name: "Y", values: at.map((v) => (v * 7) % 100) },
        ...(kind === "bubble" ? [{ name: "Size", values: at.map((v) => 5 + v) }] : []),
      ],
    },
    decorations: { marginals: "x", valueAxis: true },
    width: 480,
    height: 300,
  } as ChartConfig);
  const bars = nodes.filter((n): n is RectNode => n.kind === "rect" && !!n.name?.startsWith("marginal-x-"));
  const ticks = nodes.filter((n): n is TextNode => n.kind === "text" && n.name === "x-axis").map((n) => n.x + n.w / 2);
  expect(bars.length).toBeGreaterThan(3);
  expect(ticks.length).toBeGreaterThan(2);
  const edges = bars.map((b) => b.x);
  const step = Math.min(...edges.slice(1).map((e, i) => e - edges[i]));
  for (const t of ticks) {
    const off = (t - edges[0]) / step;
    expect(Math.abs(off - Math.round(off)), `the tick at ${t}`).toBeLessThan(0.06);
  }
});
