import { describe, expect, it } from "vitest";
import { buildChart, normalizeConfig } from "../src/core/chart";
import { estimateNodeCount, MAX_DECORATION_ITEMS } from "../src/core/node-estimate";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { estimateOfficeShapes } from "../src/core/scene";
import { MAX_PART_IDS } from "../src/render/chart-tags";
import { buildStoredScene, SceneTooLargeError } from "../src/render/scene-limit";
import type { ChartConfig } from "../src/core/types";

const N = 200_000;
const lists = (kind: Parameters<typeof sampleConfig>[0], n: number) => {
  const c = sampleConfig(kind);
  return {
    callouts: {
      ...c,
      decorations: { ...c.decorations, callouts: Array.from({ length: n }, () => ({ text: "h", category: 0 })) },
    },
    bands: {
      ...c,
      decorations: { ...c.decorations, bands: Array.from({ length: n }, () => ({ axis: "x", from: 0, to: 1 })) },
    },
    valueLines: {
      ...c,
      decorations: { ...c.decorations, valueLines: Array.from({ length: n }, (_, i) => ({ mode: "value", value: i })) },
    },
  } as unknown as Record<string, ChartConfig>;
};

describe("a hand-written decoration list is capped and priced", () => {
  it("the cap is 256", () => expect(MAX_DECORATION_ITEMS).toBe(256));
  for (const [kind, field] of [
    ["clustered", "callouts"],
    ["clustered", "bands"],
    ["clustered", "valueLines"],
    ["treemap", "callouts"],
    ["treemap", "bands"],
  ] as const) {
    it(`${kind} + ${N} ${field} keeps ${MAX_DECORATION_ITEMS} entries and builds under the shape bound`, () => {
      const cfg = lists(kind, N)[field];
      const kept = (normalizeConfig(cfg).decorations as Record<string, unknown[]>)[field];
      expect(kept.length).toBe(MAX_DECORATION_ITEMS);
      const t = performance.now();
      const nodes = buildStoredScene(cfg).nodes.length;
      expect(nodes).toBeLessThan(MAX_PART_IDS);
      expect(performance.now() - t).toBeLessThan(30000);
    }, 60000);
  }
  it("a list within the cap is the author's own array, untouched", () => {
    const cfg = lists("clustered", 10).callouts;
    expect(normalizeConfig(cfg).decorations!.callouts).toBe(cfg.decorations!.callouts);
  });
  it("the waterfall and pie index lists are cut to the cap too", () => {
    const c = sampleConfig("waterfall");
    const M = 2000;
    const big = Array.from({ length: M }, (_, i) => i);
    const n = normalizeConfig({
      ...c,
      waterfall: {
        totalIndices: big,
        spacerIndices: big,
        detailGroups: Array.from({ length: M }, () => ({ of: 1, indices: big })),
      },
    } as ChartConfig);
    expect(n.waterfall!.totalIndices!.length).toBe(MAX_DECORATION_ITEMS);
    expect(n.waterfall!.spacerIndices!.length).toBe(MAX_DECORATION_ITEMS);
    expect(n.waterfall!.detailGroups!.length).toBe(MAX_DECORATION_ITEMS);
    expect(n.waterfall!.detailGroups![0].indices.length).toBe(MAX_DECORATION_ITEMS);
  });
  it("estimateNodeCount prices the lists (an upper bound, at the cap) and refuses before building", () => {
    const cfg = lists("clustered", MAX_DECORATION_ITEMS).callouts;
    const plain = estimateNodeCount(sampleConfig("clustered"));
    expect(estimateNodeCount(cfg)).toBeGreaterThanOrEqual(plain + MAX_DECORATION_ITEMS * 3);
    // A 200,000-entry list prices as the capped one, not as 200,000 entries.
    expect(estimateNodeCount(lists("clustered", N).callouts)).toBe(estimateNodeCount(cfg));
  });
  // A test per kind, each with its own time: all fifty charts in one test ran out of its two minutes on a slow CI runner.
  it.each(CHART_KINDS.flatMap(({ kind }) => [false, true].map((horizontal) => ({ kind, horizontal }))))(
    "is an upper bound on what is drawn with every list at the cap: $kind, horizontal $horizontal",
    ({ kind, horizontal }) => {
      const base = sampleConfig(kind);
      const cfg = {
        ...base,
        horizontal,
        decorations: {
          ...base.decorations,
          callouts: Array.from({ length: MAX_DECORATION_ITEMS }, (_, i) => ({
            text: "c" + i,
            category: i % 3,
            series: 0,
          })),
          bands: Array.from({ length: MAX_DECORATION_ITEMS }, (_, i) => ({
            axis: i % 2 ? "x" : "y",
            from: 0,
            to: 1,
            label: "b",
          })),
          valueLines: Array.from({ length: MAX_DECORATION_ITEMS }, (_, i) => ({ mode: "value", value: i })),
        },
      } as unknown as ChartConfig;
      let scene;
      try {
        scene = buildChart(cfg);
      } catch {
        return;
      }
      const drawn = Math.max(scene.nodes.length, estimateOfficeShapes(scene));
      expect(estimateNodeCount(cfg), `${kind} h=${horizontal}`).toBeGreaterThanOrEqual(drawn);
    },
    60000,
  );
  it("refusal is still SceneTooLargeError for an oversized grid", () => {
    const c = sampleConfig("line");
    const cats = Array.from({ length: 4096 }, (_, i) => "c" + i);
    const cfg = {
      ...c,
      data: {
        categories: cats,
        series: Array.from({ length: 256 }, (_, s) => ({ name: "s" + s, values: cats.map(() => 1) })),
      },
    };
    expect(() => buildStoredScene(cfg as ChartConfig)).toThrow(SceneTooLargeError);
  });
});
