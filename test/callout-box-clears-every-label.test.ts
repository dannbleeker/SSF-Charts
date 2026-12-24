import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { LineNode, RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { sampleConfig } from "../src/core/samples";
import { inkOf, textsOf } from "./helpers/label-ink";

/**
 * A callout's BOX is opaque, so it is the box, not the sentence, that may not cover a column total or a data
 * label. A mekko's totals run along the plot's ceiling, where every bubble hangs (it publishes no `valueToY`):
 * "Online grows fastest" sat over the total beside its column and "65" read "5". A line's bubble landed on a
 * neighbouring point's label, a stack's or a cluster's on a total or a segment label. One rule for every kind:
 * the bubble takes the nearest spot, sideways, up or down, that covers no label.
 */
const cats = ["Retail", "Online", "Wholesale", "Export", "Other"];
const data = {
  categories: cats,
  series: [
    { name: "2024", values: [40, 30, 20, 10, 25] },
    { name: "2025", values: [45, 35, 25, 15, 22] },
  ],
};
const chart = (
  kind: string,
  width: number,
  height: number,
  category: number,
  series: number | undefined,
  decorations: object,
  text = "Online grows fastest",
): ChartConfig =>
  ({
    kind,
    width,
    height,
    data,
    decorations: { ...decorations, callouts: [{ text, category, ...(series === undefined ? {} : { series }) }] },
  }) as unknown as ChartConfig;

/** The labels the callout's box covers (more than a point squared of ink), by name. */
function covered(cfg: ChartConfig): string[] {
  const scene = buildChart(cfg);
  const box = scene.nodes.find((n) => n.name === "callout-box-0") as RectNode | undefined;
  if (!box) return [];
  return textsOf(scene)
    .filter((t: TextNode) => !/^callout-/.test(t.name ?? ""))
    .filter((t) => {
      const k = inkOf(t);
      const w = Math.min(box.x + box.w, k.x1) - Math.max(box.x, k.x0);
      const h = Math.min(box.y + box.h, k.y1) - Math.max(box.y, k.y0);
      return w > 1 && h > 1;
    })
    .map((t) => t.name ?? "");
}

describe("a callout's box covers no total and no data label", () => {
  it("the reported mekko: 480x300, a callout on the second column", () => {
    const cfg = {
      kind: "mekko",
      width: 480,
      height: 300,
      data: {
        categories: ["Retail", "Online", "Wholesale", "Export"],
        series: [
          { name: "2024", values: [40, 30, 20, 10] },
          { name: "2025", values: [45, 35, 25, 15] },
        ],
      },
      decorations: { segmentLabels: true, callouts: [{ text: "Online grows fastest", category: 1 }] },
    } as unknown as ChartConfig;
    expect(covered(cfg)).toEqual([]);
  });

  it("holds for a mekko, a line, a stack, a cluster and a combo across sizes, anchors, series and label options", () => {
    const bad: string[] = [];
    for (const kind of ["mekko", "line", "stacked", "clustered", "combo"])
      for (const [w, h] of [
        [320, 200],
        [480, 300],
        [640, 400],
        [960, 540],
      ])
        for (const category of [0, 1, 4])
          for (const series of [undefined, 0, 1])
            for (const decorations of [{}, { totals: true }, { segmentLabels: true, totals: true }])
              for (const text of ["Online grows fastest", "A rather long callout label"]) {
                const hit = covered(chart(kind, w, h, category, series, decorations, text));
                if (hit.length)
                  bad.push(`${kind} ${w}x${h} at=${category} s=${series} ${JSON.stringify(decorations)}: ${hit}`);
              }
    expect(bad).toEqual([]);
  });

  it("moves the whole bubble together: box, sentence and the tail's start", () => {
    const scene = buildChart(chart("mekko", 480, 300, 1, undefined, { segmentLabels: true }));
    const text = scene.nodes.find((n) => n.name === "callout-text-0") as TextNode;
    const box = scene.nodes.find((n) => n.name === "callout-box-0") as RectNode;
    const tail = scene.nodes.find((n) => n.name === "callout-tail-0") as { x1: number; y1: number };
    expect([box.x, box.y]).toEqual([text.x, text.y]);
    expect(tail.x1).toBeCloseTo(box.x + box.w / 2, 5);
    // The tail starts on an edge of the box.
    expect([box.y + 1, box.y + box.h - 1]).toContain(tail.y1);
  });

  it("stays on the canvas and under the title, where it has to cover something", () => {
    const bad: string[] = [];
    for (const kind of ["mekko", "line", "stacked", "clustered"])
      for (const [w, h] of [
        [200, 150],
        [240, 160],
        [320, 200],
      ]) {
        const scene = buildChart({ ...chart(kind, w, h, 1, undefined, { totals: true }), title: "Revenue" });
        const box = scene.nodes.find((n) => n.name === "callout-box-0") as RectNode | undefined;
        if (!box) continue;
        if (box.x < 0 || box.y < 12 || box.x + box.w > w || box.y + box.h > h) bad.push(`${kind} ${w}x${h}`);
      }
    expect(bad).toEqual([]);
  });

  it("stays beside its anchor: the tail never runs across the chart", () => {
    // "Peak" on the sample mekko at 960x540 was sent to the far corner, 915 pt away: every nearer spot had its tail graze a total.
    const far: string[] = [];
    let seen = 0;
    for (const kind of ["mekko", "line", "stacked", "stacked100", "clustered", "combo", "waterfall"] as const)
      for (const [width, height] of [
        [320, 200],
        [480, 300],
        [640, 400],
        [960, 540],
      ])
        for (const category of [0, 1, 2])
          for (const text of ["Peak", "+8%", "Online grows fastest"])
            for (const nudge of [{}, { dx: 17, dy: -45 }]) {
              const cfg = { ...sampleConfig(kind), width, height, footnote: "Source: Company data" };
              const all = [
                { text, category, ...nudge },
                { text: "+8% vs PY", category: category + 1 },
              ];
              for (const callouts of [all.slice(0, 1), all]) {
                const nodes = buildChart({ ...cfg, decorations: { ...cfg.decorations, callouts } }).nodes;
                const box = nodes.find((n) => n.name === "callout-box-0") as RectNode | undefined;
                const tail = nodes.find((n) => n.name === "callout-tail-0") as LineNode | undefined;
                if (!box || !tail) continue;
                seen++;
                const len = Math.hypot(tail.x2 - tail.x1, tail.y2 - tail.y1);
                if (len > 2 * (box.w + box.h))
                  far.push(`${kind} ${width}x${height} ${category} ${text} ${callouts.length}: ${len.toFixed(0)}`);
              }
            }
    expect(seen).toBeGreaterThan(300);
    expect(far).toEqual([]);
  });
});
