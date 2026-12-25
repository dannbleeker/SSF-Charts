import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * The Target tick is drawn after the layout, at the target's value, and a point label or a column total near that
 * value stood there too: the tick ran through the number ("60" read struck out) on the ordinary actual-versus-target
 * chart. The label is lifted above the tick (beyond it, sideways), as it is above an error whisker.
 */
const cats = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"];
const north = [60, 72, 65, 80, 78, 90];
const chart = (over: Partial<ChartConfig>, series: ChartConfig["data"]["series"]): ChartConfig =>
  ({
    kind: "line",
    width: 520,
    height: 330,
    decorations: { segmentLabels: true },
    data: { categories: cats, series },
    ...over,
  }) as ChartConfig;
const target = (by: number) => ({ name: "Target", values: north.map((v) => v + by) });

const texts = (nodes: SceneNode[], re: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && re.test(n.name ?? ""));
const struck = (nodes: SceneNode[], re: RegExp): string[] =>
  texts(nodes, re)
    .filter((t) =>
      nodes.some((n) => {
        if (n.kind !== "line" || !/^target-\d+$/.test(n.name ?? "")) return false;
        const b = tightBox(t);
        return (
          b.x < Math.max(n.x1, n.x2) &&
          b.x + b.w > Math.min(n.x1, n.x2) &&
          b.y < Math.max(n.y1, n.y2) &&
          b.y + b.h > Math.min(n.y1, n.y2)
        );
      }),
    )
    .map((t) => t.name ?? "");

describe("a Target tick and the labels it stands over", () => {
  for (const horizontal of [false, true]) {
    const way = horizontal ? "sideways" : "upright";

    it(`leaves every point label of a line legible (${way})`, () => {
      const nodes = buildChart(chart({ horizontal }, [{ name: "North", values: north }, target(3)])).nodes;
      expect(struck(nodes, /^label-\d+-\d+$/)).toEqual([]);
      expect(texts(nodes, /^label-\d+-\d+$/)).toHaveLength(6);
    });

    it(`leaves the label of a second line legible when the target stands over it (${way})`, () => {
      const south = { name: "South", values: north.map((v) => v - 20) };
      const nodes = buildChart(chart({ horizontal }, [{ name: "North", values: north }, south, target(-17)])).nodes;
      expect(struck(nodes, /^label-\d+-\d+$/)).toEqual([]);
    });

    it(`leaves a line's labels legible with Error and Target together (${way})`, () => {
      const series = [
        { name: "North", values: north },
        { name: "South", values: north.map((v) => v - 5) },
        { name: "Error", values: [2, 2, 2, 2, 2, 2] },
        target(3),
      ];
      const nodes = buildChart(chart({ horizontal }, series)).nodes;
      expect(struck(nodes, /^label-\d+-\d+$/)).toEqual([]);
    });

    it(`leaves a column total legible (${way})`, () => {
      const south = north.map((v) => v - 20);
      const series = [
        { name: "North", values: north },
        { name: "South", values: south },
        { name: "Target", values: north.map((v, i) => v + south[i] + 3) },
      ];
      const nodes = buildChart(chart({ kind: "stacked", horizontal, decorations: { totals: true } }, series)).nodes;
      expect(texts(nodes, /^total-\d+$/)).toHaveLength(6);
      expect(struck(nodes, /^total-\d+$/)).toEqual([]);
    });
  }

  it("keeps a lifted label over its own point and under another line's label above it", () => {
    const south = { name: "South", values: north.map((v) => v + 14) };
    const nodes = buildChart(chart({}, [{ name: "North", values: north }, south, target(3)])).nodes;
    const ls = texts(nodes, /^label-\d+-\d+$/);
    for (let c = 0; c < 6; c++) {
      const own = tightBox(ls.find((t) => t.name === `label-0-${c}`)!);
      const other = tightBox(ls.find((t) => t.name === `label-1-${c}`)!);
      const marker = nodes.find((n) => n.kind === "rect" && n.name === `marker-0-${c}`)!;
      expect(own.y, `North's label below South's at ${c}`).toBeGreaterThanOrEqual(other.y + other.h - 1);
      expect(
        Math.abs(own.x + own.w / 2 - (marker as { x: number }).x),
        `North's label over its point at ${c}`,
      ).toBeLessThan(6);
    }
  });

  it("leaves a chart without a Target as it was", () => {
    const plain = buildChart(chart({}, [{ name: "North", values: north }])).nodes;
    const label = texts(plain, /^label-0-0$/)[0];
    const marker = plain.find((n) => n.kind === "rect" && n.name === "marker-0-0") as { y: number };
    expect(label.y + label.h).toBeLessThan(marker.y);
  });
});
