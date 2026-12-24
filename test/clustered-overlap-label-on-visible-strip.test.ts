import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { SceneNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * With `overlap` above 0 the next bar of a cluster lies over its neighbour, and a
 * back series' value label was centred on the whole bar: half of it stood under
 * the next bar ("42" read "4"). It is centred on the strip that shows, and goes by
 * the "does not fit" rule where the strip is too narrow for it.
 */

const find = <K extends SceneNode["kind"]>(nodes: SceneNode[], kind: K, name: string) =>
  nodes.find((n): n is Extract<SceneNode, { kind: K }> => n.kind === kind && n.name === name);

const chart = (overlap: number, horizontal = false): ChartConfig => {
  const cfg = sampleConfig("clustered");
  cfg.width = 480;
  cfg.height = 300;
  cfg.overlap = overlap;
  cfg.horizontal = horizontal;
  cfg.decorations = { ...cfg.decorations, segmentLabels: true };
  return cfg;
};

describe("a back bar's value label stands on the strip of it that shows", () => {
  it("upright: centred on the strip, clear of the front bar", () => {
    const bad: string[] = [];
    for (const overlap of [20, 45, 60]) {
      const { nodes } = buildChart(chart(overlap));
      for (let c = 0; c < 4; c++) {
        const back = find(nodes, "rect", `seg-0-${c}`);
        const front = find(nodes, "rect", `seg-1-${c}`);
        const label = find(nodes, "text", `label-0-${c}`);
        if (!back || !front) throw new Error("bars missing");
        if (!label) continue; // dropped: allowed where it does not fit
        const centre = label.x + label.w / 2;
        const strip = [back.x, Math.min(back.x + back.w, front.x)];
        if (Math.abs(centre - (strip[0] + strip[1]) / 2) > 0.01) bad.push(`overlap ${overlap} c${c}: not centred`);
      }
    }
    expect(bad).toEqual([]);
  });

  it("the showcase scene's labels (45%) are all drawn, each wholly on its strip", () => {
    const { nodes } = buildChart(chart(45));
    for (let c = 0; c < 4; c++) {
      const back = find(nodes, "rect", `seg-0-${c}`)!;
      const front = find(nodes, "rect", `seg-1-${c}`)!;
      const label = find(nodes, "text", `label-0-${c}`);
      expect(label, `label-0-${c}`).toBeDefined();
      const ink = label!.text.length * 5; // a loose floor for the ink width of two digits at this size
      expect(label!.x + label!.w / 2 + ink / 2).toBeLessThanOrEqual(front.x + 0.5);
      expect(label!.x + label!.w / 2 - ink / 2).toBeGreaterThanOrEqual(back.x - 0.5);
    }
  });

  it("the front bar keeps its label on the whole bar", () => {
    const { nodes } = buildChart(chart(45));
    const front = find(nodes, "rect", "seg-1-0")!;
    const label = find(nodes, "text", "label-1-0")!;
    expect(label.x + label.w / 2).toBeCloseTo(front.x + front.w / 2, 5);
  });

  it("a strip too narrow for the number drops the label, the front bar's stays", () => {
    const { nodes } = buildChart(chart(92));
    expect(find(nodes, "text", "label-0-0")).toBeUndefined();
    expect(find(nodes, "text", "label-1-0")).toBeDefined();
  });

  it("no overlap and a negative one are untouched: centred on the whole bar", () => {
    for (const overlap of [0, -25]) {
      const { nodes } = buildChart(chart(overlap));
      const back = find(nodes, "rect", "seg-0-1")!;
      const label = find(nodes, "text", "label-0-1")!;
      expect(label.x + label.w / 2).toBeCloseTo(back.x + back.w / 2, 5);
    }
  });

  it("sideways: centred on the strip of the row that shows", () => {
    const { nodes } = buildChart(chart(45, true));
    const back = find(nodes, "rect", "seg-0-0")!;
    const front = find(nodes, "rect", "seg-1-0")!;
    const label = find(nodes, "text", "label-0-0");
    if (!label) return;
    const strip = [back.y, Math.min(back.y + back.h, front.y)];
    expect(label.y + label.h / 2).toBeCloseTo((strip[0] + strip[1]) / 2, 1);
  });
});
