import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, Scene, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf, sharedInk, textsOf } from "./helpers/label-ink";

/**
 * The bands are drawn BEHIND the data, and a band's name stands where its stripe starts: a clustered chart with a
 * band over the middle values drew "Tar" and lost the rest under the first column. A name a data mark covers takes
 * a place along its stripe the data leaves free (the gap over a low column); where the data covers the whole stripe
 * (a 100% stack) it is drawn in front, on a plate in the stripe's own colour.
 */
const cats = ["2021", "2022", "2023", "2024", "2025"];
const single = (kind: string, extra: Partial<ChartConfig> = {}, dec: object = {}): ChartConfig =>
  ({
    kind,
    width: 480,
    height: 300,
    data: { categories: cats, series: [{ name: "Actual", values: [90, 95, 48, 60, 81] }] },
    decorations: { labels: true, bands: [{ axis: "y", from: 60, to: 80, label: "Target zone" }], ...dec },
    ...extra,
  }) as ChartConfig;
const stack = (kind: string, extra: Partial<ChartConfig> = {}, dec: object = {}): ChartConfig =>
  ({
    kind,
    width: 480,
    height: 300,
    data: {
      categories: cats,
      series: [
        { name: "A", values: [34, 40, 47, 56, 60] },
        { name: "B", values: [22, 26, 31, 35, 38] },
        { name: "C", values: [18, 17, 19, 22, 21] },
      ],
    },
    decorations: { bands: [{ axis: "x", from: 2.5, to: 4.5, label: "Forecast period" }], ...dec },
    ...extra,
  }) as ChartConfig;
const violin = (extra: Partial<ChartConfig> = {}): ChartConfig => {
  let sd = 3;
  const r = () => (sd = (sd * 1664525 + 1013904223) >>> 0) / 4294967296;
  const names = ["North", "South", "East", "West", "Central"];
  const series = Array.from({ length: 30 }, (_, s) => ({
    name: `s${s}`,
    values: names.map((_, c) => Math.round(40 + c * 10 + r() * 40)),
  }));
  return {
    kind: "violin",
    width: 480,
    height: 300,
    data: { categories: names, series },
    decorations: { labels: true, bands: [{ axis: "y", from: 30, to: 60, label: "Target range" }] },
    ...extra,
  } as ChartConfig;
};

const inPolygon = (pts: { x: number; y: number }[], x: number, y: number) => {
  let inside = false;
  for (let i = 0, j = pts.length - 1; i < pts.length; j = i++) {
    const a = pts[i];
    const b = pts[j];
    if (a.y > y !== b.y > y && x < ((b.x - a.x) * (y - a.y)) / (b.y - a.y) + a.x) inside = !inside;
  }
  return inside;
};

/** Whether a mark drawn at `at` in the scene covers the point. */
const covers = (n: SceneNode, x: number, y: number) =>
  (n.kind === "rect" && n.w > 0 && n.h > 0 && x > n.x && x < n.x + n.w && y > n.y && y < n.y + n.h) ||
  (n.kind === "polygon" && !!n.fill && (n.fillOpacity ?? 1) >= 0.5 && inPolygon(n.points, x, y));

/** How many sample points of the name's ink (less a brush of 0.6 pt at its edge) a mark drawn AFTER the name covers (a plated name is the last thing drawn). */
function coveredPoints(scene: Scene, label: TextNode): number {
  const ink = inkOf(label);
  const labelAt = scene.nodes.indexOf(label);
  let hits = 0;
  for (let i = 0; i <= 8; i++)
    for (let j = 0; j <= 3; j++) {
      const x = ink.x0 + 0.6 + ((ink.x1 - ink.x0 - 1.2) * i) / 8;
      const y = ink.y0 + 0.6 + ((ink.y1 - ink.y0 - 1.2) * j) / 3;
      scene.nodes.forEach((n, at) => {
        if (at > labelAt && !/^band-/.test(n.name ?? "") && covers(n, x, y)) hits++;
      });
    }
  return hits;
}

const labelOf = (scene: Scene) => scene.nodes.find((n) => n.name === "band-label-0") as TextNode | undefined;

describe("a band's name is not hidden by the data it sits behind", () => {
  it('takes the gap over a low column on the clustered chart that showed "Tar"', () => {
    const scene = buildChart(single("clustered"));
    const label = labelOf(scene)!;
    const stripe = scene.nodes.find((n) => n.name === "band-0") as RectNode;
    expect(label.text).toBe("Target zone");
    expect(coveredPoints(scene, label)).toBe(0);
    expect(label.x).toBeGreaterThan(stripe.x + 3);
    expect(inkOf(label).x1).toBeLessThan(stripe.x + stripe.w);
    expect(scene.nodes.some((n) => /^band-plate-/.test(n.name ?? ""))).toBe(false);
  });

  it.each([
    ["area", single("area")],
    ["area with an x band", single("area", {}, { bands: [{ axis: "x", from: 0.5, to: 2.5, label: "Pilot markets" }] })],
    [
      "clustered with an x band",
      single("clustered", {}, { bands: [{ axis: "x", from: 0.5, to: 2.5, label: "Pilot markets" }] }),
    ],
    ["sideways clustered", single("clustered", { horizontal: true })],
    [
      "sideways clustered with an x band",
      single("clustered", { horizontal: true }, { bands: [{ axis: "x", from: 0.5, to: 2.5, label: "Pilot markets" }] }),
    ],
    ["violin", violin()],
    ["sideways violin", violin({ horizontal: true })],
    ["waterfall", single("waterfall")],
    [
      "sideways 100% stack",
      stack(
        "stacked100",
        { horizontal: true },
        { bands: [{ axis: "x", from: 1.5, to: 3.5, label: "Forecast period" }] },
      ),
    ],
  ])("%s: the name is clear of every mark", (_what, config) => {
    for (const [w, h] of [
      [480, 300],
      [240, 160],
    ]) {
      const scene = buildChart({ ...config, width: w, height: h });
      const label = labelOf(scene);
      if (!label) continue;
      expect(coveredPoints(scene, label), `${w}x${h}`).toBe(0);
    }
  });

  it.each([
    ["100% stack", stack("stacked100")],
    ["Mekko", stack("mekko", {}, { bands: [{ axis: "x", from: 0.5, to: 2.5, label: "Forecast period" }] })],
  ])("%s: where the data covers the whole stripe the name is drawn in front, on a plate", (_what, config) => {
    const scene = buildChart(config);
    const label = labelOf(scene)!;
    const stripe = scene.nodes.find((n) => n.name === "band-0") as RectNode;
    const plate = scene.nodes.find((n) => n.name === "band-plate-0") as RectNode;
    expect(plate).toBeDefined();
    expect(plate.fill).toBe(stripe.fill);
    // Last in the draw order: the plate, then the name over it.
    expect(scene.nodes.slice(-2)).toEqual([plate, label]);
    const ink = inkOf(label);
    expect(plate.x).toBeLessThanOrEqual(ink.x0);
    expect(plate.x + plate.w).toBeGreaterThanOrEqual(ink.x1);
    expect(plate.y).toBeLessThanOrEqual(ink.y0);
    expect(plate.y + plate.h).toBeGreaterThanOrEqual(ink.y1);
    // At the top of its stripe, clear of every other text.
    expect(label.y).toBeLessThan(stripe.y + 3 * label.fontSize);
    for (const t of textsOf(scene)) if (t !== label) expect(sharedInk(label, t), `${t.name}`).toBeLessThanOrEqual(1);
  });

  it("a name nothing covers stays where it was, with no plate", () => {
    const scene = buildChart(single("clustered", {}, { bands: [{ axis: "y", from: 96, to: 110, label: "Stretch" }] }));
    const label = labelOf(scene)!;
    const stripe = scene.nodes.find((n) => n.name === "band-0") as RectNode;
    expect(label.x).toBeCloseTo(stripe.x + 3, 6);
    expect(label.y).toBeCloseTo(stripe.y + 1, 6);
    expect(scene.nodes.some((n) => /^band-plate-/.test(n.name ?? ""))).toBe(false);
  });

  it("a scene of two thousand marks is settled in good time", () => {
    const n = 2000;
    const config = {
      kind: "area",
      width: 960,
      height: 400,
      data: {
        categories: Array.from({ length: n }, (_, i) => `c${i}`),
        series: [{ name: "S", values: Array.from({ length: n }, (_, i) => 50 + 40 * Math.sin(i / 40)) }],
      },
      decorations: { bands: [{ axis: "y", from: 60, to: 80, label: "Target zone" }] },
    } as ChartConfig;
    const t0 = Date.now();
    buildChart(config);
    expect(Date.now() - t0).toBeLessThan(15000);
  });
});
