import { describe, it, expect } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { EllipseNode, LineNode, SceneNode } from "../src/core/scene";
import { keyOverlap, pickKeyCorner, type KeyFootprint, type KeyObstacles } from "../src/core/layout/scatter-key";

/**
 * The bubble size key goes where no bubble is.
 *
 * `sizeLegendNodes` pinned the key's two reference rings to the top right of the
 * plot and never looked at the points, so a big bubble up there was drawn
 * under it: a ring across the bubble, and the bubble's label gone behind it.
 */
const NAMES = ["Norge", "Holland", "Polen", "Sverige", "Finland", "Tyskland", "UK"];
const bubble = (
  x: number[],
  y: number[],
  size: number[],
  extra: Partial<ChartConfig> = {},
  extraRows: { name: string; values: number[] }[] = [],
  width = 720,
  height = 405,
): ChartConfig =>
  ({
    kind: "bubble",
    width,
    height,
    title: "Markeder",
    data: {
      categories: NAMES.slice(0, size.length),
      series: [{ name: "X", values: x }, { name: "Y", values: y }, { name: "Size", values: size }, ...extraRows],
    },
    ...extra,
  }) as ChartConfig;

const ellipses = (nodes: SceneNode[]) => nodes.filter((n): n is EllipseNode => n.kind === "ellipse");
const keyRings = (nodes: SceneNode[]) => ellipses(nodes).filter((n) => /^size-legend-\d$/.test(n.name ?? ""));
const dataBubbles = (nodes: SceneNode[]) =>
  ellipses(nodes).filter((n) => !/^size-legend/.test(n.name ?? "") && n.rx > 3);

/** Points of depth by which the key's rings lie into data bubbles: the independent check, not the layout's own. */
const bubbleDepth = (nodes: SceneNode[]): number => {
  let sum = 0;
  for (const k of keyRings(nodes))
    for (const d of dataBubbles(nodes)) sum += Math.max(0, k.rx + d.rx - Math.hypot(k.cx - d.cx, k.cy - d.cy) - 1);
  return sum;
};

/** The finder's chart: Tyskland and UK are big and sit at the top right. */
const topRight = () => bubble([4, 4.5, 5.2, 5, 5.5, 5.9, 6], [20, 19, 20.5, 21, 22, 21.5, 22], [3, 8, 6, 2, 4, 5, 7]);

describe("the size key keeps off the bubbles", () => {
  it("does not lie over a big bubble in the top right", () => {
    const nodes = buildChart(topRight()).nodes;
    expect(keyRings(nodes).length, "the key was dropped").toBe(2);
    expect(bubbleDepth(nodes), "the key's rings cross a data bubble").toBe(0);
  });

  it("leaves the label of the bubble it used to hide", () => {
    const labels = buildChart(topRight()).nodes.filter((n) => n.kind === "text" && /^label-/.test(n.name ?? ""));
    expect(labels.length, "a point label is missing").toBe(7);
  });

  it("keeps both rings and their numbers inside the plot's chart frame", () => {
    const s = buildChart(topRight());
    for (const n of s.nodes.filter((n) => /^size-legend/.test(n.name ?? ""))) {
      const b =
        n.kind === "ellipse"
          ? { x0: n.cx - n.rx, x1: n.cx + n.rx, y0: n.cy - n.ry, y1: n.cy + n.ry }
          : n.kind === "text"
            ? { x0: n.x, x1: n.x + n.w, y0: n.y, y1: n.y + n.h }
            : null;
      expect(b, n.name).not.toBeNull();
      expect(b!.x0, n.name).toBeGreaterThanOrEqual(0);
      expect(b!.x1, n.name).toBeLessThanOrEqual(720);
      expect(b!.y0, n.name).toBeGreaterThanOrEqual(0);
      expect(b!.y1, n.name).toBeLessThanOrEqual(405);
    }
  });

  it("keeps off a trendline too", () => {
    // Bubbles on a diagonal, small enough to leave the corners to the trendline,
    // which runs up into the top right and is what the key lay across.
    const x = [1, 2, 3, 4, 5, 6, 7];
    const cfg = bubble(x, x, [1, 1, 1, 1, 1, 1, 1], {}, [{ name: "Trend", values: x }]);
    const nodes = buildChart(cfg).nodes;
    const trend = nodes.filter(
      (n): n is LineNode => n.kind === "line" && /^trend/.test(n.name ?? "") && !/stats/.test(n.name ?? ""),
    );
    expect(trend.length, "no trendline was drawn").toBeGreaterThan(0);
    for (const ring of keyRings(nodes))
      for (const t of trend) {
        const dx = t.x2 - t.x1;
        const dy = t.y2 - t.y1;
        const u = Math.min(1, Math.max(0, ((ring.cx - t.x1) * dx + (ring.cy - t.y1) * dy) / (dx * dx + dy * dy)));
        const d = Math.hypot(ring.cx - (t.x1 + u * dx), ring.cy - (t.y1 + u * dy));
        expect(d, `${ring.name} lies across ${t.name}`).toBeGreaterThanOrEqual(ring.rx - 0.75);
      }
  });

  it("goes where least is under it when every corner is taken", () => {
    // Four big bubbles, one in each corner of the plot, the top right the biggest:
    // no corner is free, and the key must not choose the worst of them.
    const cfg = bubble([1, 1, 7, 7, 4], [1, 7, 1, 7, 4], [50, 50, 50, 100, 5]);
    const nodes = buildChart(cfg).nodes;
    expect(keyRings(nodes).length).toBe(2);
    const ring = keyRings(nodes)[0];
    const big = dataBubbles(nodes).sort((x, y) => y.rx - x.rx)[0];
    // The biggest bubble is the one the key must not be across.
    expect(Math.hypot(ring.cx - big.cx, ring.cy - big.cy), "the key sits on the biggest bubble").toBeGreaterThan(
      ring.rx + big.rx - 1,
    );
  });
});

describe("what it leaves alone", () => {
  it("keeps the top right when it is free", () => {
    // Bubbles low and to the left: nothing is in the corner, so the key stays
    // where every bubble chart has always had it.
    const cfg = bubble([1, 2, 3, 2, 1, 3, 2], [1, 2, 1, 3, 3, 2, 1], [3, 8, 6, 2, 4, 5, 7]);
    const nodes = buildChart(cfg).nodes;
    const [big] = keyRings(nodes);
    expect(big.cx, "the key left the right-hand side").toBeGreaterThan(720 / 2);
    expect(big.cy, "the key left the top").toBeLessThan(405 / 2);
    expect(bubbleDepth(nodes)).toBe(0);
  });
});

describe("pickKeyCorner and keyOverlap", () => {
  const ring = (cx: number, cy: number, r = 10) => ({ cx, cy, r });
  const key = (cx: number, cy: number): KeyFootprint => ({
    circles: [ring(cx, cy)],
    numbers: [{ x: cx - 8, y: cy - 24, w: 16, h: 10 }],
  });
  const none: KeyObstacles = { circles: [], segments: [], boxes: [] };

  it("takes the first corner that is clear", () => {
    const keys = [key(100, 20), key(20, 20), key(100, 80)];
    expect(pickKeyCorner(keys, none)).toBe(0);
    expect(pickKeyCorner(keys, { ...none, circles: [ring(100, 20, 15)] })).toBe(1);
    expect(pickKeyCorner(keys, { ...none, circles: [ring(100, 20, 15), ring(20, 20, 15)] })).toBe(2);
  });

  it("takes the corner with least under it when none is clear, the earliest on a tie", () => {
    const keys = [key(100, 20), key(20, 20), key(100, 80)];
    const ob = { ...none, circles: [ring(100, 20, 30), ring(20, 20, 14), ring(100, 80, 25)] };
    expect(pickKeyCorner(keys, ob)).toBe(1);
    expect(pickKeyCorner([key(100, 20), key(100, 20)], { ...none, circles: [ring(100, 20, 30)] })).toBe(0);
  });

  it("does not count two strokes that touch", () => {
    // Rings 20pt across at 100 and a bubble of radius 10.4 at 120: 0.4pt of depth.
    expect(keyOverlap(key(100, 20), { ...none, circles: [ring(120, 20, 10.4)] })).toBe(0);
    expect(keyOverlap(key(100, 20), { ...none, circles: [ring(118, 20, 10)] })).toBeGreaterThan(0);
  });

  it("counts a trendline, a text box and a number's box", () => {
    // A long line through a small number, between any two of a handful of points along it.
    const number = { circles: [], numbers: [{ x: 93, y: 40, w: 17, h: 14 }] };
    expect(keyOverlap(number, { ...none, segments: [{ x1: 0, y1: 0, x2: 480, y2: 240 }] })).toBeGreaterThan(0);
    expect(keyOverlap(key(100, 20), { ...none, segments: [{ x1: 80, y1: 20, x2: 140, y2: 20 }] })).toBeGreaterThan(0);
    expect(keyOverlap(key(100, 20), { ...none, boxes: [{ x: 95, y: 20, w: 30, h: 10 }] })).toBeGreaterThan(0);
    expect(keyOverlap(key(100, 20), { ...none, segments: [{ x1: 90, y1: -3, x2: 110, y2: -3 }] })).toBeGreaterThan(0);
    expect(keyOverlap(key(100, 20), { ...none, segments: [{ x1: 0, y1: 100, x2: 200, y2: 100 }] })).toBe(0);
  });
});

describe("what the move may cost", () => {
  it("never names fewer points than with the key in its usual corner, at any size", () => {
    // Before the key looked at the points, the sample drew this many names at these sizes; the first version of the
    // move cost one at 120x90, 160x120 and 200x150, where the only free corner held a bubble's name. One more each at the
    // two smallest since a name may stand half beside its bubble.
    const named = (w: number, h: number, fontSize: number) => {
      const base = sampleConfig("bubble");
      const nodes = buildChart({ ...base, width: w, height: h, style: { ...base.style, fontSize } }).nodes;
      return nodes.filter((n) => /^label-\d+$/.test(n.name ?? "")).length;
    };
    expect([named(120, 90, 10), named(160, 120, 14), named(200, 150, 10), named(200, 150, 18)]).toEqual([4, 4, 7, 3]);
  });
});

it("the key's half ring keeps its half: 15 and 7.5, not 8", () => {
  const nodes = buildChart(bubble([1, 2, 3], [3, 1, 2], [12, 5, 3])).nodes;
  const key = nodes.flatMap((n) => (n.kind === "text" && n.name?.startsWith("size-legend-label") ? [+n.text] : []));
  expect(key).toEqual([15, 7.5]);
});

it("the size key is left out where its circles are too small for their numbers", () => {
  for (const [width, height, unit] of [
    [300, 200, 1e6],
    [240, 160, 1e4],
    [480, 300, 1],
  ]) {
    const cfg = sampleConfig("bubble");
    const size = cfg.data.series.find((s) => s.name === "Size")!;
    size.values = size.values.map((v) => (v == null ? v : v * unit));
    const names = buildChart({ ...cfg, width, height }).nodes.map((n) => n.name ?? "");
    const has = (re: RegExp) => names.some((n) => re.test(n));
    expect(has(/^size-legend-\d/)).toBe(has(/^size-legend-label/));
  }
});
