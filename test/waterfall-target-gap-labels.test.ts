import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * On a waterfall with a Target row the hatched gap covered the number of its own bar, and its label stood on that number, on
 * the neighbour's label, or over the top of the chart.
 */
const bridge = (n: number, extra: object = {}): ChartConfig =>
  ({
    kind: "waterfall",
    width: 480,
    height: 300,
    data: {
      categories: Array.from({ length: n }, (_, i) => `C${i}`),
      series: [
        { name: "Change", values: Array.from({ length: n }, (_, i) => (i % 3 === 2 ? -20 : 30 + i)) },
        { name: "Target", values: Array.from({ length: n }, (_, i) => (i % 2 ? 20 * i : 10 * i)) },
      ],
    },
    ...extra,
  }) as ChartConfig;
const untitled = {
  data: {
    categories: ["Start", "A", "B", "C", "End"],
    series: [
      { name: "Rev", values: [100, 20, -30, 40, 20] },
      { name: "Target", values: [100, 110, 100, 120, 130] },
    ],
  },
};

const parts = (cfg: ChartConfig) => {
  const nodes = buildChart(cfg).nodes;
  const texts = nodes.filter(
    (n): n is TextNode => n.kind === "text" && !!n.text && /^(target-gap-label|label)-/.test(n.name ?? ""),
  );
  const gaps = nodes.filter((n): n is RectNode => n.kind === "rect" && /^target-gap-\d+$/.test(n.name ?? ""));
  return { texts, gaps };
};
const meet = (a: ReturnType<typeof inkOf>, b: ReturnType<typeof inkOf>) =>
  a.x0 < b.x1 - 0.5 && b.x0 < a.x1 - 0.5 && a.y0 < b.y1 - 0.5 && b.y0 < a.y1 - 0.5;

describe("the gap between a waterfall and its target", () => {
  it.each([
    ["a gap at the very top", bridge(5, untitled)],
    ["6 columns", bridge(6)],
    ["10 columns", bridge(10)],
    ["14 columns", bridge(14)],
    ["drawn horizontally", bridge(5, { ...untitled, horizontal: true })],
  ])("covers no number, and no two labels meet: %s", (_, cfg) => {
    const { texts, gaps } = parts(cfg);
    expect(gaps.length).toBeGreaterThan(0);
    for (const t of texts) {
      const ink = inkOf(t);
      expect(ink.y0, `${t.text} over the top`).toBeGreaterThanOrEqual(0);
      if (t.name!.startsWith("label"))
        for (const g of gaps)
          expect(meet(ink, { x0: g.x, x1: g.x + g.w, y0: g.y, y1: g.y + g.h }), `${t.text} under ${g.name}`).toBe(
            false,
          );
      for (const u of texts) if (u !== t) expect(meet(ink, inkOf(u)), `${t.text} on ${u.text}`).toBe(false);
    }
  });

  it("stands in its own row on a horizontal chart", () => {
    const { texts, gaps } = parts(bridge(7, { horizontal: true }));
    const labels = texts.filter((t) => t.name!.startsWith("target"));
    expect(labels.length).toBeGreaterThan(3);
    for (const t of labels) {
      const row = gaps.find((g) => g.name === t.name!.replace("-label", ""))!;
      expect(Math.abs(t.y + t.h / 2 - (row.y + row.h / 2)), `${t.text} left its row`).toBeLessThan(2);
    }
  });

  it('says the number alone where "Gap" does not fit over its column', () => {
    const said = (n: number) =>
      parts(bridge(n))
        .texts.filter((t) => t.name!.startsWith("target"))
        .map((t) => t.text);
    expect(said(6).every((t) => t.startsWith("Gap "))).toBe(true);
    expect(said(14)).toContain("-122");
  });
});
