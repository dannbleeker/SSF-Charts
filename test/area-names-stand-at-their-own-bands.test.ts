import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { SceneNode } from "../src/core/scene";

/**
 * The names, arrows and callouts of a stacked area read its bands from a rule of their own, which ranked by the values at the
 * category. The slabs keep the order they arrive in, so where two series tied at the end the names stood beside each other's band.
 */
const ends: [string, number[], number[]][] = [
  ["a tie at the end", [9, 8, 5], [1, 2, 5]],
  ["a crossing right before the end", [9, 8, 4.999], [1, 2, 5]],
  ["a series that comes up to zero", [4, 5, 6], [-3, -4, 0]],
  ["a series that comes down to zero", [-4, -5, -6], [3, 4, 0]],
  ["a crossing on the way", [9, 8, 2], [1, 2, 6]],
];
const config = (a: number[], b: number[], more: object): ChartConfig =>
  ({
    kind: "area",
    width: 480,
    height: 300,
    data: {
      categories: ["2024", "2025", "2026"],
      series: [
        { name: "Alpha", values: a },
        { name: "Beta", values: b },
      ],
    },
    decorations: { seriesLabels: true },
    ...more,
  }) as ChartConfig;

const slabAt = (nodes: SceneNode[], si: number, last: boolean) => {
  const all = nodes.filter((n) => n.kind === "rect" && (n.name ?? "").startsWith(`area-${si}-`)) as Extract<
    SceneNode,
    { kind: "rect" }
  >[];
  return all[last ? all.length - 1 : 0];
};

describe("the parts of a stacked area that name a series", () => {
  it.each(
    ends.flatMap(([what, a, b]) =>
      ["ascending", "descending", "reverse", undefined].map((order) => [what, order, a, b] as const),
    ),
  )("follow the drawn band: %s, %s", (_what, segmentOrder, a, b) => {
    for (const [one, two] of [
      [a, b],
      [b, a],
    ]) {
      const { nodes } = buildChart(config(one, two, { segmentOrder }));
      const names = ["Alpha", "Beta"].map(
        (name) => nodes.find((n) => n.kind === "text" && n.text === name) as { y: number },
      );
      const mids = [0, 1].map((si) => slabAt(nodes, si, true)).map((r) => r.y + r.h / 2);
      expect(Math.sign(names[0].y - names[1].y)).toBe(Math.sign(mids[0] - mids[1]));
    }
  });

  it("draws a difference arrow to the series' own band where two tie", () => {
    const { nodes } = buildChart(
      config([9, 8, 5], [1, 2, 5], {
        segmentOrder: "ascending",
        decorations: { difference: { from: 0, to: 2, series: 0 } },
      }),
    );
    const said = nodes.filter((n) => n.kind === "text").map((n) => (n as { text: string }).text);
    expect(
      said.some((t) => /50\s*%/.test(t)),
      said.join("|"),
    ).toBe(false);
  });
});
