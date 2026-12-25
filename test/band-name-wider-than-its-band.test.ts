import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, Scene, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf, sharedInk, textsOf } from "./helpers/label-ink";

/**
 * A band over one category with a longer name is ordinary use. The name's box is cut to the band, so the settle
 * pass never saw how wide the name really was: "period" ran through the difference caption, a plate ended after
 * "Promotion wi", and the last letter of "Price increase" was behind the next column. A name wider than its band
 * may spill over the band's edge, but it is whole, clear of text and arrows, inside the canvas, and on a plate as
 * wide as itself where data covers any of it.
 */
const cats = ["C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8"];
const stacked = (from: number, label: string, extra: Partial<ChartConfig> = {}): ChartConfig =>
  ({
    kind: "stacked100",
    width: 400,
    height: 260,
    data: {
      categories: cats,
      series: [
        { name: "Online", values: [30, 38, 42, 48, 50, 52, 55, 58] },
        { name: "Stores", values: [70, 62, 58, 52, 50, 48, 45, 42] },
      ],
    },
    decorations: {
      labels: true,
      totals: true,
      difference: { from: 0, to: 7 },
      bands: [{ axis: "x", from, to: from, label }],
    },
    ...extra,
  }) as ChartConfig;
const clustered = (extra: Partial<ChartConfig> = {}): ChartConfig =>
  ({
    kind: "clustered",
    width: 400,
    height: 260,
    data: {
      categories: cats,
      series: [
        { name: "Online", values: [88, 92, 95, 99, 97, 94, 91, 90] },
        { name: "Stores", values: [60, 64, 62, 66, 70, 72, 69, 71] },
      ],
    },
    decorations: { labels: true, bands: [{ axis: "x", from: 2, to: 2, label: "Price increase" }] },
    ...extra,
  }) as ChartConfig;

const covers = (scene: Scene, after: number, x: number, y: number) =>
  scene.nodes.some(
    (n, at) =>
      at > after &&
      n.kind === "rect" &&
      !/^band-/.test(n.name ?? "") &&
      x > n.x &&
      x < n.x + n.w &&
      y > n.y &&
      y < n.y + n.h,
  );

/** The name is whole, inside the canvas, clear of every text, and either not under a mark or on a plate that holds all of it. */
function expectReadable(scene: Scene, w: number, what: string) {
  const label = scene.nodes.find((n) => n.name === "band-label-0") as TextNode | undefined;
  if (!label) return; // left out is allowed; shown means readable
  const ink = inkOf(label);
  expect(ink.x0, `${what} left`).toBeGreaterThanOrEqual(-0.5);
  expect(ink.x1, `${what} right`).toBeLessThanOrEqual(w + 0.5);
  for (const t of textsOf(scene))
    if (t !== label) expect(sharedInk(label, t), `${what} ${t.name}`).toBeLessThanOrEqual(1);
  const plate = scene.nodes.find((n) => n.name === "band-plate-0") as RectNode | undefined;
  const at = scene.nodes.indexOf(label);
  if (plate) {
    expect(plate.x, `${what} plate left`).toBeLessThanOrEqual(ink.x0);
    expect(plate.x + plate.w, `${what} plate right`).toBeGreaterThanOrEqual(ink.x1);
    expect(scene.nodes.indexOf(plate), `${what} plate under name`).toBe(at - 1);
    expect(at, `${what} name last`).toBe(scene.nodes.length - 1);
  } else {
    for (let i = 0; i <= 8; i++)
      for (let j = 0; j <= 3; j++)
        expect(
          covers(
            scene,
            at,
            ink.x0 + 0.6 + ((ink.x1 - ink.x0 - 1.2) * i) / 8,
            ink.y0 + 0.6 + ((ink.y1 - ink.y0 - 1.2) * j) / 3,
          ),
          `${what} covered`,
        ).toBe(false);
  }
}

describe("a band's name wider than its band stays whole", () => {
  it.each([
    ["Forecast period on the last category", stacked(7, "Forecast period")],
    ["Promotion window", stacked(3, "Promotion window")],
    ["Price increase on clustered columns", clustered()],
    ["sideways Promotion window", stacked(3, "Promotion window", { horizontal: true })],
    ["sideways Price increase", clustered({ horizontal: true })],
  ])("%s", (what, config) => {
    for (const [w, h] of [
      [400, 260],
      [240, 160],
      [320, 200],
    ])
      expectReadable(buildChart({ ...config, width: w, height: h }), w, `${what} ${w}x${h}`);
  });

  it("a plate is as wide as the name it holds and keeps inside its stripe's height", () => {
    const scene = buildChart(stacked(3, "Promotion window"));
    const label = scene.nodes.find((n) => n.name === "band-label-0") as TextNode;
    const plate = scene.nodes.find((n) => n.name === "band-plate-0") as RectNode;
    const stripe = scene.nodes.find((n) => n.name === "band-0") as RectNode;
    expect(plate).toBeDefined();
    expect(plate.x + plate.w).toBeGreaterThanOrEqual(inkOf(label).x1);
    expect(plate.y).toBeGreaterThanOrEqual(stripe.y);
    expect(plate.y + plate.h).toBeLessThanOrEqual(stripe.y + stripe.h + 1e-9);
  });

  it("a band colour with transparency gives a plate that hides what is under it", () => {
    for (const color of ["rgba(120,120,120,0.2)", "#78787833", "transparent"]) {
      const config = stacked(3, "Promotion window");
      config.decorations = {
        ...config.decorations,
        bands: [{ axis: "x", from: 3, to: 3, label: "Promotion window", color }],
      };
      const plate = buildChart(config).nodes.find((n) => n.name === "band-plate-0") as RectNode;
      expect(plate, color).toBeDefined();
      expect(plate.fill, color).toMatch(/^#[0-9a-f]{6}$/i);
    }
  });

  it("a chart of hundreds of bands is settled in good time", () => {
    const n = 800;
    const bands = Array.from({ length: 256 }, (_, i) => ({
      axis: "y",
      from: i % 3,
      to: 100 - (i % 3),
      label: `Band ${i}`,
    }));
    const config = {
      kind: "area",
      width: 1600,
      height: 700,
      data: {
        categories: Array.from({ length: n }, (_, i) => `c${i}`),
        series: [{ name: "S", values: Array.from({ length: n }, (_, i) => 50 + 40 * Math.sin(i / 40)) }],
      },
      decorations: { bands },
    } as ChartConfig;
    const t0 = process.cpuUsage();
    buildChart(config);
    const used = process.cpuUsage(t0);
    expect((used.user + used.system) / 1000).toBeLessThan(2000);
  });

  it("a treemap and a sunburst draw no band, as every other kind without an axis", () => {
    for (const kind of ["treemap", "sunburst"]) {
      const scene = buildChart({
        kind,
        width: 480,
        height: 300,
        data: { categories: ["A | x", "A | y", "B | x", "B | y"], series: [{ name: "S", values: [4, 3, 2, 1] }] },
        decorations: { bands: [{ axis: "x", from: 0.5, to: 2.5, label: "Band" }] },
      } as ChartConfig);
      expect(
        scene.nodes.some((n) => /^band-/.test(n.name ?? "")),
        kind,
      ).toBe(false);
    }
  });
});
