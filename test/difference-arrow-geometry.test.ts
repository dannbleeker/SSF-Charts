import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { LineNode, SceneNode, TextNode } from "../src/core/scene";

const find = (nodes: SceneNode[], name: string) => nodes.find((n) => n.name === name);
const clustered = (pair: { from: number; to: number }) =>
  buildChart({
    kind: "clustered",
    width: 500,
    height: 300,
    decorations: { difference: pair, valueAxis: true, categoryAxis: true, segmentLabels: true },
    data: { categories: ["a", "b", "c", "d"], series: [{ name: "S", values: [100, 150, 120, 200] }] },
  } as never);

describe("a difference arrow's dashed level lines reach both of its columns", () => {
  it("forward {0 -> 3}: one level line, from the first column to the arrow", () => {
    const s = clustered({ from: 0, to: 3 });
    const lv = find(s.nodes, "diff-level") as LineNode;
    const ln = find(s.nodes, "diff-line") as LineNode;
    expect(find(s.nodes, "diff-level-to")).toBeUndefined();
    expect(lv.x2).toBeGreaterThanOrEqual(ln.x1);
  });

  it("reversed {3 -> 0}: the tip's level line runs back to the column it points at", () => {
    const s = clustered({ from: 3, to: 0 });
    const ln = find(s.nodes, "diff-line") as LineNode;
    const lv = find(s.nodes, "diff-level") as LineNode;
    const to = find(s.nodes, "diff-level-to") as LineNode | undefined;
    expect(to, "a level line at the tip").toBeDefined();
    expect(to!.y1).toBeCloseTo(ln.y2, 6); // at the tip
    expect(lv.y1).toBeCloseTo(ln.y1, 6); // at the start
    const col0 = find(s.nodes, "seg-0-0") as { x: number; w: number };
    const col1 = find(s.nodes, "seg-0-1") as { x: number };
    expect(to!.x1).toBeGreaterThanOrEqual(col0.x + col0.w / 2);
    expect(to!.x1).toBeLessThan(col1.x);
    expect(to!.x2).toBeGreaterThanOrEqual(ln.x1);
  });
});

describe("kinds with no value axis to measure against keep the label, not a zero-length arrow", () => {
  for (const kind of ["stacked100", "mekko"] as const)
    it(kind, () => {
      const c = sampleConfig(kind) as never as Record<string, unknown>;
      const s = buildChart({
        ...c,
        width: 480,
        height: 300,
        decorations: { ...(c.decorations as object), difference: { from: 0, to: 2 } },
      } as never);
      const label = find(s.nodes, "diff-label") as TextNode | undefined;
      expect(label?.text, "the caption stays").toBeTruthy();
      for (const n of ["diff-line", "diff-head", "diff-level", "diff-level-to"])
        expect(find(s.nodes, n), n).toBeUndefined();
    });
});
