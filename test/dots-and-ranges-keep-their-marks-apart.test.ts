import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth, type SceneNode, type TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const texts = (nodes: SceneNode[], re: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && re.test(n.name ?? ""));

it("a lollipop chart's series names stand apart, in series order", () => {
  const { nodes } = buildChart({
    kind: "clustered",
    width: 480,
    height: 300,
    data: {
      categories: ["Jan", "Feb", "Mar", "Apr", "May", "Jun"],
      series: [
        { name: "Actual", values: [7422, 5099, 7384, 5295, 9496, 9956] },
        { name: "Budget", values: [9339, 6174, 9288, 7536, 5447, 9337] },
      ],
    },
    decorations: { barStyle: "lollipop" },
  });
  const [a, b] = texts(nodes, /^series-label-/).sort((p, q) => p.name!.localeCompare(q.name!));
  expect(b.y - a.y).toBeGreaterThanOrEqual(a.fontSize);
});

it("a range chart draws a measured zero as a dot with its number", () => {
  const { nodes } = buildChart({
    kind: "clustered",
    horizontal: true,
    width: 480,
    height: 300,
    data: {
      categories: ["DACH", "Benelux"],
      series: [
        { name: "2024", values: [0, 6] },
        { name: "2025", values: [5, 0] },
      ],
    },
    decorations: { barStyle: "range" },
  });
  expect(nodes.filter((n) => /^seg-\d+-\d+$/.test(n.name ?? "")).length).toBe(4);
  expect(texts(nodes, /^label-/).map((t) => t.text)).toEqual(expect.arrayContaining(["0"]));
  expect(nodes.filter((n) => /^range-\d+$/.test(n.name ?? "")).length).toBe(2);
});

it("a dot's number does not stand on a number two categories away", () => {
  let seed = 9;
  const next = () => (seed = (seed * 48271) % 2147483647) / 2147483647;
  for (let it = 0; it < 40; it++) {
    const cfg: ChartConfig = {
      kind: "clustered",
      width: 480,
      height: 300,
      data: {
        categories: Array.from({ length: 24 }, (_, i) => String(i + 1)),
        series: [{ name: "A", values: Array.from({ length: 24 }, () => Math.round(1000 + next() * 8000)) }],
      },
      decorations: { barStyle: "dot" },
    };
    const inks = texts(buildChart(cfg).nodes, /^label-/).map((t) => {
      const w = textWidth(t.text, t.fontSize);
      const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
      return { x, w, y: t.y + t.h / 2, name: t.name! };
    });
    for (const [i, a] of inks.entries())
      for (const b of inks.slice(i + 1))
        if (Math.abs(a.y - b.y) < 6 && Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > 3)
          throw new Error(`${a.name} lies on ${b.name} in chart ${it}`);
  }
});

it("a sideways waterfall's gap labels are sized to their rows", () => {
  const n = 24;
  const { nodes } = buildChart({
    kind: "waterfall",
    horizontal: true,
    width: 480,
    height: 220,
    data: {
      categories: Array.from({ length: n }, (_, i) => `Step ${i + 1}`),
      series: [
        { name: "Value", values: Array.from({ length: n }, () => 100) },
        { name: "Target", values: Array.from({ length: n }, (_, i) => 100 * (i + 1) + 60) },
      ],
    },
  });
  const gaps = texts(nodes, /^target-gap-label-/);
  const rows = texts(nodes, /^category-/);
  for (const g of gaps) expect(g.fontSize).toBeLessThanOrEqual(rows[1].y - rows[0].y);
});
