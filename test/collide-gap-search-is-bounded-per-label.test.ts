// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";
import { resolveLabelCollisions } from "../src/core/collide";
import { BoxHash } from "../src/core/grid";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import type { SceneNode, TextNode } from "../src/core/scene";

/**
 * THE GAP SEARCH IS BOUNDED PER LABEL, so the collision pass over a pile of labels is linear in the pile.
 *
 * `climbIntoGap` tried a spot beside every settled box near the label and tested each against the same
 * neighbourhood: square in the neighbours per label, cube over a crowd. A 4096 x 16 line chart of +-1e300 values
 * (every label at a non-finite spot, tens of thousands on one place) took 274 s in the collision pass alone.
 * Work is counted as queries to the spatial hash (`BoxHash.some`), which is what a slow pass is made of and
 * does not depend on the machine.
 */
const label = (over: Partial<TextNode>): TextNode => ({
  kind: "text",
  x: 100,
  y: 400,
  w: 40,
  h: 12,
  text: "a",
  fontSize: 10,
  color: "#000",
  align: "center",
  valign: "middle",
  ...over,
});

/** `n` column totals all stacked on one spot, the way a pile of labels from one place arrives. */
const pile = (n: number): SceneNode[] =>
  Array.from({ length: n }, (_, i) => label({ text: String(i), name: `total-${i}` }));

/** How many spatial-hash queries `run` makes. */
function queries(run: () => void): number {
  const spy = vi.spyOn(BoxHash.prototype, "some");
  try {
    run();
    return spy.mock.calls.length;
  } finally {
    spy.mockRestore();
  }
}

/** Per label: its own few tries, one query for its neighbours, and a test for each spot the search may take (64 neighbours, two spots each, and the top). */
const PER_LABEL = 10 + 1 + 129 + 10;

describe("the collision pass does a bounded amount of work per label", () => {
  it("a pile of labels on one spot costs at most a fixed number of queries each", () => {
    for (const n of [500, 1000]) {
      const q = queries(() => resolveLabelCollisions(pile(n), 600));
      expect(q, `${n} piled labels`).toBeLessThanOrEqual(n * PER_LABEL);
    }
  });

  it("doubling the pile at most about doubles the work", () => {
    const small = queries(() => resolveLabelCollisions(pile(500), 600));
    const big = queries(() => resolveLabelCollisions(pile(1000), 600));
    expect(big / small).toBeLessThan(2.5);
  });

  it("a label with a gap above it, among fewer neighbours than the bound, still finds the gap", () => {
    // A row of fixed labels with one hole the stepped climb steps over, as in the case the search exists for.
    const fixed = (y: number, x = 100) => label({ y, x, text: "f", name: "segment-label-0-0" });
    const nodes: SceneNode[] = [fixed(388), fixed(360), label({ y: 388, text: "t", name: "total-0" })];
    const total = nodes[2] as TextNode;
    resolveLabelCollisions(nodes, 600);
    const box = (n: TextNode) => ({ y: n.y, h: n.h });
    for (const o of [nodes[0], nodes[1]] as TextNode[])
      expect(total.y + total.h <= o.y || total.y >= o.y + o.h || total.x + total.w <= o.x).toBe(true);
    expect(box(total).y).toBeGreaterThanOrEqual(0);
  });
});

describe("a chart whose labels pile onto one spot is not cubic", () => {
  const huge = (i: number, k: number) => ((i + k) % 2 ? 1e300 : -1e300);
  const mk = (C: number, S: number): ChartConfig => {
    const base = sampleConfig("line") as ChartConfig;
    return {
      ...base,
      decorations: { ...base.decorations, segmentLabels: true, difference: { from: 0, to: 3 } },
      data: {
        categories: Array.from({ length: C }, (_, i) => "c" + i),
        series: Array.from({ length: S }, (_, k) => ({
          name: "s" + k,
          values: Array.from({ length: C }, (_, i) => huge(i, k)),
        })),
      },
    } as ChartConfig;
  };

  it("queries to the spatial hash grow in step with the chart, not with its square", () => {
    const a = queries(() => buildChart(mk(512, 4)));
    const b = queries(() => buildChart(mk(1024, 4)));
    expect(b / a).toBeLessThan(2.6);
  }, 120_000);
});
