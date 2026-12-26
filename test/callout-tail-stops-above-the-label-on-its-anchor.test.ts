import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { segmentHitsBox, tightBox, trimCalloutTails } from "../src/core/collide";
import type { LineNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { sampleConfig } from "../src/core/samples";
import { inkOf } from "./helpers/label-ink";

/**
 * A callout's tail runs to the top of its column, and on a stack, a cluster, a combo or a waterfall the column's own total
 * (or value label) stands over that point: the tail was drawn through "74". It now ends just short of that label, wherever
 * `clearCallouts` put the bubble (that pass lets the last 3 pt of a tail touch a label).
 */

/** Whether the segment crosses the ink box (a slab test, to the box shrunk by `shrink`). */
function crosses(t: LineNode, k: { x0: number; y0: number; x1: number; y1: number }, shrink = 0.25): boolean {
  const steps = 400;
  for (let i = 0; i <= steps; i++) {
    const x = t.x1 + ((t.x2 - t.x1) * i) / steps;
    const y = t.y1 + ((t.y2 - t.y1) * i) / steps;
    if (x > k.x0 + shrink && x < k.x1 - shrink && y > k.y0 + shrink && y < k.y1 - shrink) return true;
  }
  return false;
}

describe("a callout's tail stops above the label that sits over its anchor", () => {
  it("the reported stack: '74' is not struck through", () => {
    const cfg: any = { ...sampleConfig("stacked"), width: 640, height: 400 };
    const nodes = buildChart({
      ...cfg,
      decorations: { ...cfg.decorations, totals: true, callouts: [{ text: "Peak season", category: 0 }] },
    }).nodes;
    const tail = nodes.find((n) => n.name === "callout-tail-0") as LineNode;
    const total = nodes.find((n) => n.name === "total-0") as TextNode;
    expect(total.text).toBe("74");
    expect(crosses(tail, inkOf(total))).toBe(false);
    // It still points at the column: it ends within a few points of the label.
    expect(inkOf(total).y0 - tail.y2).toBeLessThan(4);
    expect(inkOf(total).y0 - tail.y2).toBeGreaterThanOrEqual(0);
  });

  it("holds for every kind with a label over the anchor, at every size, bubble position and anchor", () => {
    const bad: string[] = [];
    let seen = 0;
    for (const kind of ["stacked", "clustered", "combo", "waterfall", "line"] as const)
      for (const [width, height] of [
        [320, 200],
        [480, 300],
        [640, 400],
        [960, 540],
      ])
        for (const category of [0, 1, 2, 3])
          for (const nudge of [{}, { dx: 17, dy: -45 }, { dy: 40 }])
            for (const totals of [false, true]) {
              const cfg: any = { ...sampleConfig(kind), width, height };
              const callouts = [
                { text: "Peak season", category, ...nudge },
                { text: "+8% vs PY", category: category + 1 },
              ];
              const nodes = buildChart({ ...cfg, decorations: { ...cfg.decorations, totals, callouts } }).nodes;
              const labels = nodes.filter(
                (n): n is TextNode => n.kind === "text" && !!n.text && !/^callout-/.test(n.name ?? ""),
              );
              for (const tail of nodes.filter((n): n is LineNode => /^callout-tail-\d$/.test(n.name ?? ""))) {
                seen++;
                for (const t of labels) {
                  const k = inkOf(t);
                  // A label the anchor is on or right beside is the one over it.
                  const over = tail.x2 > k.x0 - 6 && tail.x2 < k.x1 + 6 && tail.y2 > k.y0 - 6 && tail.y2 < k.y1 + 6;
                  if (over && crosses(tail, k))
                    bad.push(
                      `${kind} ${width}x${height} c${category} ${JSON.stringify(nudge)} ${totals} ${tail.name} x ${t.name}`,
                    );
                }
              }
            }
    expect(seen).toBeGreaterThan(500);
    expect(bad).toEqual([]);
  });

  describe("trimCalloutTails", () => {
    const text = (x: number, y: number): TextNode => ({
      kind: "text",
      x,
      y,
      w: 20,
      h: 12,
      text: "74",
      fontSize: 10,
      color: "#000",
      align: "center",
      valign: "middle",
      name: "total-0",
    });
    const tail = (x1: number, y1: number, x2: number, y2: number): LineNode => ({
      kind: "line",
      x1,
      y1,
      x2,
      y2,
      stroke: "#000",
      strokeWidth: 0.75,
      name: "callout-tail-0",
    });
    const run = (nodes: SceneNode[]) => {
      trimCalloutTails(nodes);
      return nodes.find((n) => n.name === "callout-tail-0") as LineNode;
    };

    it("ends a tail from above at the label's top edge", () => {
      const t = run([text(60, 100), tail(70, 40, 70, 108)]);
      expect(t.y2).toBeLessThan(100);
      expect(t.y2).toBeGreaterThan(95);
      expect(t.x2).toBe(70);
    });
    it("leaves a tail that stops short of the label, and one that starts inside it", () => {
      expect(run([text(60, 100), tail(70, 40, 70, 90)]).y2).toBe(90);
      expect(run([text(60, 100), tail(70, 104, 70, 130)]).y2).toBe(130);
    });
    it("leaves a tail that crosses a label far from its anchor", () => {
      expect(run([text(60, 60), tail(70, 40, 70, 150)]).y2).toBe(150);
    });
  });

  it("a waterfall step's number that stands over the mean line stops the tail too", () => {
    const { nodes } = buildChart({
      kind: "waterfall",
      data: {
        categories: ["2020", "2021", "2022", "2023", "2024"],
        series: [{ name: "Bridge", values: [500, 120, -80, 60, 600] }],
      },
      decorations: {
        segmentLabels: true,
        totals: true,
        callouts: [{ text: "Price rise", category: 2 }],
        valueLines: [{ mode: "mean" }],
      },
      style: { fontSize: 12 },
      width: 480,
      height: 300,
    } as ChartConfig);
    const tail = nodes.find((n) => n.name === "callout-tail-0");
    const step = nodes.find((n) => n.kind === "text" && /80$/.test(n.text));
    if (tail?.kind !== "line" || step?.kind !== "text") throw new Error("not drawn");
    const b = tightBox(step);
    expect(segmentHitsBox(tail.x1, tail.y1, tail.x2, tail.y2, b)).toBe(false);
    expect(b.y - tail.y2).toBeLessThan(5);
  });
});
