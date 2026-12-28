import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const text = (nodes: SceneNode[], name: string) =>
  nodes.find((n): n is TextNode => n.kind === "text" && n.name === name)!;

describe("the caption of a short difference arrow", () => {
  it.each([
    ["clustered", [3000, 100, 60, 3000, 2500], 1, 2],
    ["clustered", [3000, 60, 100, 3000, 2500], 1, 2],
    ["stacked", [100, 60, 3000, 3000, 2500], 0, 1],
    ["clustered", [3000, 2500, 3000, 60, 70], 3, 4],
  ] as const)("stays over the axis and out of the row of names: %s %j", (kind, values, from, to) => {
    const { nodes } = buildChart({
      kind,
      width: 480,
      height: 300,
      data: { categories: ["A", "B", "C", "D", "E"], series: [{ name: "S", values: [...values] }] },
      decorations: { valueAxis: true, totals: true, difference: { from, to } },
    } as unknown as ChartConfig);
    const caption = tightBox(text(nodes, "diff-label"));
    const base = nodes.find((n) => n.name === "baseline");
    expect(caption.y + caption.h).toBeLessThanOrEqual(base?.kind === "line" ? base.y1 : 0);
  });
});
