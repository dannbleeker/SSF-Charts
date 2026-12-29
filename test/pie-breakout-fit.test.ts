import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import { lineMeetsBox } from "../src/core/layout/line-labels";
import { sampleConfig } from "../src/core/samples";
import { textWidth, type LineNode, type SceneNode, type TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * The breakout (bar-of-pie) bar. Its height was `min(r * 1.9, frame - fs * 2)`,
 * which goes negative on a small frame at a large font, and its x was a fixed
 * 64% of the width plus a bar `fs * 2.8` wide, which leaves the frame on a narrow
 * one. And "Other" is labelled outside, to its right, with nothing to stop it
 * running onto that bar. A bar that cannot fit is left out with its labels and
 * connectors; "Other" stays, and says what it is.
 */
const pie = (over: Record<string, unknown>): ChartConfig =>
  ({ ...JSON.parse(JSON.stringify(sampleConfig("pie"))), ...over }) as ChartConfig;
const named = (nodes: SceneNode[], re: RegExp) => nodes.filter((n) => re.test((n as { name?: string }).name ?? ""));

describe("breakout bar", () => {
  it("the outside 'Other' label stops short of the bar", () => {
    const values = [40, 30, 20, 5, 3, 2];
    const cfg = pie({
      width: 480,
      height: 300,
      pie: { breakout: [4, 5] },
      decorations: { segmentLabels: true },
      data: { categories: values.map((_, i) => `C${i + 1}`), series: [{ name: "S", values }] },
    });
    const nodes = buildChart(cfg).nodes;
    const lab = named(nodes, /^label-other$/)[0] as TextNode;
    const seg = named(nodes, /^breakout-seg-/)[0] as { x: number };
    expect(lab, "Other is still labelled").toBeTruthy();
    expect(lab.x + textWidth(lab.text, lab.fontSize)).toBeLessThanOrEqual(seg.x);
  });

  it("E10: a 80pt-wide pie at 20pt text draws no bar outside the frame", () => {
    const sc = buildChart(
      pie({
        width: 80,
        data: { categories: ["A"], series: [{ name: "S", values: [1] }] },
        style: { fontSize: 20 },
        pie: { breakout: [0] },
      }),
    );
    expect(named(sc.nodes, /^breakout-/)).toEqual([]);
  });

  it("F8: a 120x60 pie at 24pt with a title has no bar of negative height", () => {
    const sc = buildChart(
      pie({
        width: 120,
        height: 60,
        title: "Mix",
        style: { fontSize: 24 },
        pie: { breakout: [3, 0, 5, 4] },
        data: {
          categories: ["a", "b", "c", "d", "e", "f"],
          series: [{ name: "S", values: [2, 100, 0.3, 6.54, 8.54, 1000] }],
        },
      }),
    );
    expect(named(sc.nodes, /^breakout-/)).toEqual([]);
    for (const n of sc.nodes) if (n.kind === "rect") expect(n.h).toBeGreaterThanOrEqual(0);
  });

  it("an ordinary bar is still drawn, whole and inside the frame", () => {
    const sc = buildChart(
      pie({
        width: 480,
        height: 300,
        pie: { breakout: [4, 5] },
        data: { categories: ["a", "b", "c", "d", "e", "f"], series: [{ name: "S", values: [40, 30, 20, 5, 3, 2] }] },
      }),
    );
    const segs = named(sc.nodes, /^breakout-seg-/) as unknown as { x: number; y: number; w: number; h: number }[];
    expect(segs.length).toBeGreaterThan(0);
    for (const s of segs) {
      expect(s.h).toBeGreaterThan(0);
      expect(s.x + s.w).toBeLessThanOrEqual(480);
      expect(s.y + s.h).toBeLessThanOrEqual(300);
    }
    expect(named(sc.nodes, /^breakout-conn-/)).toHaveLength(2);
  });
});

/** The box of the letters without the air above and below them, which a leader may graze. */
const letters = (t: TextNode) => {
  const b = tightBox(t);
  return { ...b, y: b.y + 2, h: b.h - 4 };
};

describe("a leader beside a breakout", () => {
  it("runs through no other slice's name when its own is moved off the connector", () => {
    const names = ["Sverige", "Sjælland og Lolland-Falster", "Online store", "Østrig", "Spanien", "Holland"];
    names.push("Storbritannien", "Frankrig", "BB", "Italien");
    const values = [102.7, 60.7, 38.9, 22.3, 15.7, 10.3, 6.6, 4.5, 2.8, 1.6];
    for (const [width, height] of [
      [960, 540],
      [640, 360],
      [480, 300],
      [320, 200],
    ])
      for (let turn = 0; turn < values.length; turn++) {
        const { nodes } = buildChart(
          pie({
            width,
            height,
            title: "Mix",
            pie: { breakout: [4, 8] },
            decorations: { segmentLabels: true },
            data: {
              categories: names,
              series: [{ name: "S", values: values.map((_, i) => values[(i + turn) % values.length]) }],
            },
          }),
        );
        const texts = named(nodes, /^label-/) as TextNode[];
        for (const line of named(nodes, /^leader-/) as LineNode[])
          expect(
            texts
              .filter((t) => t.name !== line.name!.replace("leader", "label") && lineMeetsBox(line, letters(t)))
              .map((t) => t.text),
            `${line.name} at ${width}x${height}, turned ${turn}`,
          ).toEqual([]);
      }
  });
});

it("a breakout label whose name is too long loses the end of the name, never the number", () => {
  for (const [width, height] of [
    [360, 240],
    [320, 240],
    [240, 180],
  ]) {
    const { nodes } = buildChart({
      kind: "pie",
      width,
      height,
      pie: { breakout: [2, 3, 4] },
      data: {
        categories: [
          "Core",
          "Cloud",
          "Professional services and consulting",
          "Subscription and maintenance revenue",
          "Licensing, royalties and other income",
        ],
        series: [{ name: "Share", values: [40, 30, 15, 10, 5] }],
      },
    });
    const labels = nodes.filter((n) => /^breakout-label-/.test(n.name ?? ""));
    expect(labels.length, `${width}x${height}`).toBeGreaterThan(0);
    for (const l of labels) expect(l.kind === "text" && l.text, `${width}x${height}`).toMatch(/\d+%$/);
  }
});
