import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

/**
 * The difference arrow stands 10pt right of its last category. A chart whose last
 * category reaches the frame's edge (a sparkline has no plot margin) put the
 * arrow, its level line and its head outside the chart; only the caption had a
 * flip for it.
 */
const line = (over: Record<string, unknown>): ChartConfig =>
  ({ ...JSON.parse(JSON.stringify(sampleConfig("line"))), width: 480, height: 300, ...over }) as ChartConfig;
type Geo = { x1?: number; x2?: number; x?: number; name?: string; kind: string };
const arrow = (cfg: ChartConfig) =>
  (buildChart(cfg).nodes as unknown as Geo[]).filter((n) => /^diff-(level|line|head)$/.test(n.name ?? ""));

describe("difference arrow", () => {
  it("E5: a sparkline's arrow, level line and head stay inside the frame", () => {
    const parts = arrow(line({ decorations: { sparkline: true, difference: { from: 0, to: 4 } } }));
    expect(parts.map((p) => p.name).sort()).toEqual(["diff-head", "diff-level", "diff-line"]);
    for (const p of parts)
      for (const v of [p.x, p.x1, p.x2]) if (v !== undefined) expect(v, p.name).toBeLessThanOrEqual(480);
  });
  it("keeps the arrow on its own side of the caption", () => {
    const sc = buildChart(line({ decorations: { sparkline: true, difference: { from: 0, to: 4 } } }));
    const head = (sc.nodes as unknown as Geo[]).find((n) => n.name === "diff-head")!;
    const label = sc.nodes.find((n) => (n as { name?: string }).name === "diff-label") as { x: number; w: number };
    expect(label, "the caption is drawn").toBeTruthy();
    const apart = label.x + label.w <= head.x! + 1 || label.x >= head.x! + 1;
    expect(apart, "the caption is left of the arrow or right of it").toBe(true);
  });
  it("an arrow that already fits is where it was", () => {
    const parts = arrow(line({ decorations: { difference: { from: 0, to: 2 } } }));
    expect(parts).toHaveLength(3);
    const head = parts.find((p) => p.name === "diff-head")!;
    expect(head.x!).toBeLessThan(480 - 5);
  });
});
