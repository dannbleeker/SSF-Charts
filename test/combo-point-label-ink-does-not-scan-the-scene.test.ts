// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { FillIndex } from "../src/core/layout/combo-fill-index";
import type { ChartConfig } from "../src/core/types";
import type { SceneNode } from "../src/core/scene";

/**
 * A LINE'S POINT LABEL FINDS THE FILL UNDER IT FROM AN INDEX, not by walking every node of the scene.
 *
 * `inkOverFill` tested every node against every point label: a combo of 175 lines of 32 points (7199 square)
 * took 5.8 s, 350 took 13 s, 700 took 34 s, nearly all of it there. Work is counted as name tests on nodes (the
 * regular expression that picks out a column segment or marker), which does not depend on the machine.
 */
const combo = (C: number, S: number): ChartConfig => {
  const base = sampleConfig("combo") as ChartConfig;
  return {
    ...base,
    width: 7199,
    height: 7199,
    data: {
      categories: Array.from({ length: C }, (_, i) => "c" + i),
      series: Array.from({ length: S }, (_, k) => ({
        name: "s" + k,
        ...(k % 2 ? { type: "line" as const } : {}),
        values: Array.from({ length: C }, (_, i) => ((i * 7919 + k * 104729) % 1000) + 1),
      })),
    },
  } as ChartConfig;
};

/** How many nodes the fill pattern is tested against while `run` builds. */
function fillNameTests(run: () => unknown): number {
  const test = RegExp.prototype.test;
  let count = 0;
  const spy = vi.spyOn(RegExp.prototype, "test").mockImplementation(function (this: RegExp, s: string) {
    if (this.source === "^(seg|combo-marker)-") count++;
    return test.call(this, s);
  });
  try {
    run();
    return count;
  } finally {
    spy.mockRestore();
  }
}

describe("the point labels' ink is looked up, not searched for", () => {
  it("60 categories x 32 series: a few passes over the nodes per line, not one per point", () => {
    const lines = 16;
    let nodes = 0;
    const c = fillNameTests(() => (nodes = buildChart(combo(60, 32)).nodes.length));
    expect(c).toBeLessThan(4 * lines * nodes);
  });
});

const rect = (name: string, x: number, y: number, w: number, h: number, fill: string): SceneNode =>
  ({ kind: "rect", name, x, y, w, h, fill }) as SceneNode;

describe("FillIndex", () => {
  it("answers with the topmost (last drawn) fill containing the point, edges included", () => {
    const nodes = [rect("seg-0-0", 0, 0, 100, 100, "#111111"), rect("seg-0-1", 50, 50, 100, 100, "#222222")];
    const idx = new FillIndex(nodes);
    expect(idx.fillAt(10, 10)).toBe("#111111");
    expect(idx.fillAt(75, 75)).toBe("#222222");
    expect(idx.fillAt(100, 100)).toBe("#222222");
    expect(idx.fillAt(150, 150)).toBe("#222222");
    expect(idx.fillAt(151, 150)).toBeNull();
  });

  it("sees a node pushed after it was built, and ignores nodes that are not fills", () => {
    const nodes: SceneNode[] = [rect("seg-0-0", 0, 0, 100, 100, "#111111"), rect("plot", 0, 0, 500, 500, "#999999")];
    const idx = new FillIndex(nodes);
    expect(idx.fillAt(200, 200)).toBeNull();
    nodes.push(rect("combo-marker-0-0", 195, 195, 10, 10, "#333333"));
    expect(idx.fillAt(200, 200)).toBe("#333333");
    expect(idx.fillAt(50, 50)).toBe("#111111");
  });

  it("finds a fill far wider than the cell by scanning it", () => {
    const nodes: SceneNode[] = Array.from({ length: 50 }, (_, i) => rect(`seg-${i}`, i * 20, 0, 10, 10, "#111111"));
    const idx = new FillIndex(nodes);
    nodes.push(rect("seg-wide", 0, 20, 1e6, 10, "#444444"));
    expect(idx.fillAt(5e5, 25)).toBe("#444444");
  });
});
