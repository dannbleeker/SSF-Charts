import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { SceneNode, TextNode } from "../src/core/scene";
import { tightBox } from "../src/core/collide";

// A band's name is decoration: secondary text that labels a stripe of the
// background. It used to be drawn wherever the band started, straight through the
// data label of the first category (stacked sample, 480x300, y band 7-22,
// "Target zone" over label-0-0). It now shrinks to clear the data, and is left
// out where it cannot; nothing else moves.
const texts = (nodes: SceneNode[]) => nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
const hit = (a: TextNode, b: TextNode) => {
  const p = tightBox(a);
  const q = tightBox(b);
  return p.x < q.x + q.w && p.x + p.w > q.x && p.y < q.y + q.h && p.y + p.h > q.y;
};
const withBand = (kind: "stacked" | "clustered", from: number, w = 480, h = 300) => {
  const c = sampleConfig(kind) as never as Record<string, unknown> & { decorations?: object };
  return {
    ...c,
    width: w,
    height: h,
    decorations: {
      ...c.decorations,
      segmentLabels: true,
      bands: [{ axis: "y", from, to: from + 15, label: "Target zone" }],
    },
  } as never;
};
const overlapsWithBand = (cfg: never) => {
  const t = texts(buildChart(cfg).nodes);
  const bands = t.filter((x) => /^band-label/.test(x.name ?? ""));
  return bands.flatMap((b) =>
    t.filter((o) => o !== b && !/^band-label/.test(o.name ?? "") && hit(b, o)).map((o) => `${b.name}x${o.name}`),
  );
};

describe("a band's name never sits on data text", () => {
  it("the stacked sample at 480x300 with a 7-22 band (the report)", () => {
    expect(overlapsWithBand(withBand("stacked", 7))).toEqual([]);
  });

  it("holds across band positions, kinds and frames", () => {
    const bad: string[] = [];
    for (const kind of ["stacked", "clustered"] as const)
      for (const [w, h] of [
        [480, 300],
        [960, 540],
        [320, 240],
      ])
        for (let from = 0; from < 100; from += 7) {
          const o = overlapsWithBand(withBand(kind, from, w, h));
          if (o.length) bad.push(`${kind} ${w}x${h} from ${from}: ${o.join(",")}`);
        }
    expect(bad).toEqual([]);
  });

  it("leaves the label alone, full size, where nothing is in its way", () => {
    const sc = buildChart({
      kind: "clustered",
      width: 960,
      height: 540,
      data: { categories: ["a", "b"], series: [{ name: "S", values: [10, 90] }] },
      decorations: { bands: [{ axis: "y", from: 40, to: 60, label: "Target zone" }] },
    } as never);
    const lab = texts(sc.nodes).find((t) => t.name === "band-label-0");
    expect(lab?.text).toBe("Target zone");
    expect(lab?.fontSize).toBeCloseTo(9, 5);
  });
});
