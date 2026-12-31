import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { inkBoxOf } from "../src/core/layout/pie-leaders";
import type { ChartConfig } from "../src/core/types";
import type { LineNode, RectNode, TextNode } from "../src/core/scene";

it("keeps a callout's tail off a gap number far above the column", () => {
  const { nodes } = buildChart({
    kind: "waterfall",
    width: 360,
    height: 400,
    style: { fontSize: 12 },
    data: {
      categories: ["2025", "Price", "Volume", "Mix", "FX", "Cost", "Other", "2026"],
      series: [
        { name: "EBIT", values: [120, -40, -40, 40, -10, -60, -10, null] },
        { name: "Target", values: [null, 130, null, null, null, null, null, null] },
      ],
    },
    waterfall: { totalIndices: [7] },
    decorations: { callouts: [{ text: "FX hit", category: 1 }] },
  } as ChartConfig);
  const tail = nodes.find((n) => n.name === "callout-tail-0") as LineNode | undefined;
  const gap = inkBoxOf(nodes.find((n) => n.name === "target-gap-label-1") as TextNode);
  if (!tail) return;
  const through = Array.from({ length: 201 }, (_, k) => ({
    x: tail.x1 + ((tail.x2 - tail.x1) * k) / 200,
    y: tail.y1 + ((tail.y2 - tail.y1) * k) / 200,
  })).some((p) => p.x > gap.x0 && p.x < gap.x1 && p.y > gap.y0 && p.y < gap.y1);
  expect(through).toBe(false);
});

it("keeps a band's plate off a total beside its name", () => {
  const { nodes } = buildChart({
    kind: "mekko",
    width: 240,
    height: 180,
    title: "Revenue by region and segment",
    data: {
      categories: ["2022", "2023", "2024", "2025", "2026", "2027", "2028"],
      series: [
        { name: "West", values: [20, 69, 64, 80, 81, 61, 78] },
        { name: "Other", values: [87, 30, 57, 55, 87, 74, 32] },
        { name: "South", values: [24, 74, 42, 88, 85, 89, 89] },
      ],
    },
    style: { fontSize: 14 },
    decorations: { bands: [{ axis: "x", from: 1, to: 70, label: "Forecast period" }] },
    horizontal: true,
    categorySort: "ascending",
  } as ChartConfig);
  const plate = nodes.find((n) => n.name === "band-plate-0") as RectNode | undefined;
  if (!plate) return;
  for (const t of nodes.filter((n): n is TextNode => n.kind === "text" && /^total-/.test(n.name ?? ""))) {
    const ink = inkBoxOf(t);
    const over = plate.x < ink.x1 && ink.x0 < plate.x + plate.w && plate.y < ink.y1 && ink.y0 < plate.y + plate.h;
    expect(over, t.text).toBe(false);
  }
});
