import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * A band's name ("Forecast") held its place: a column total whose spot it stood on was pushed far above its
 * column and ended against the growth arrow's text, and a growth arrow was drawn through the name. The totals,
 * the arrows and their text come first; the name takes the first clear place along the top of its band.
 */
const cfg = (bands: boolean, width: number, height: number): ChartConfig =>
  ({
    kind: "stacked",
    width,
    height,
    title: "Revenue by segment, EUR m",
    data: {
      categories: ["2021", "2022", "2023", "2024", "2025"],
      series: [
        { name: "Enterprise", values: [34, 40, 47, 56, 60] },
        { name: "SMB", values: [22, 26, 31, 35, 38] },
        { name: "Consumer", values: [18, 17, 19, 22, 21] },
      ],
    },
    decorations: {
      totals: true,
      cagr: { from: 0, to: 4 },
      valueLines: [{ mode: "mean" }],
      callouts: [{ text: "Price rise", category: 2 }],
      ...(bands ? { bands: [{ axis: "x", from: 2.5, to: 3.5, label: "Forecast" }] } : {}),
    },
  }) as ChartConfig;

const node = (cfg: ChartConfig, name: string) => buildChart(cfg).nodes.find((n) => n.name === name);

describe("a band's name gives way to the totals and the arrows", () => {
  it("the totals stand where they do without the band", () => {
    for (const name of ["total-3", "total-4"]) {
      const a = node(cfg(true, 240, 160), name) as TextNode;
      const b = node(cfg(false, 240, 160), name) as TextNode;
      expect(a.y, name).toBeCloseTo(b.y, 6);
    }
  });

  it.each([
    [280, 180],
    [400, 200],
    [360, 200],
    [300, 200],
  ])("the name is clear of the growth arrow, and still in its band, at %ix%i", (w, h) => {
    const scene = buildChart(cfg(true, w, h));
    const name = scene.nodes.find((n) => n.name === "band-label-0") as TextNode;
    expect(name).toBeDefined();
    const ink = inkOf(name);
    const arrow = scene.nodes.find((n) => n.name === "cagr-line") as LineNode;
    for (let k = 0; k <= 200; k++) {
      const x = arrow.x1 + ((arrow.x2 - arrow.x1) * k) / 200;
      const y = arrow.y1 + ((arrow.y2 - arrow.y1) * k) / 200;
      expect(x > ink.x0 && x < ink.x1 && y > ink.y0 && y < ink.y1, `arrow at ${k}/200`).toBe(false);
    }
    const band = scene.nodes.find((n) => n.name === "band-0") as { x: number; w: number; y: number; h: number };
    expect(ink.x0).toBeGreaterThanOrEqual(band.x);
    expect(ink.x1).toBeLessThanOrEqual(band.x + band.w);
    expect(ink.y0).toBeGreaterThanOrEqual(band.y);
  });

  it("a name with no room between the arrow and the totals is left out", () => {
    expect(node(cfg(true, 240, 160), "band-label-0")).toBeUndefined();
    expect(node(cfg(true, 240, 160), "total-3")).toBeDefined();
  });

  it("a name that is clear stays at the top left of its band", () => {
    const scene = buildChart({
      ...cfg(true, 480, 300),
      decorations: { bands: [{ axis: "x", from: 2.5, to: 3.5, label: "Forecast" }] },
    } as ChartConfig);
    const name = scene.nodes.find((n) => n.name === "band-label-0") as TextNode;
    const band = scene.nodes.find((n) => n.name === "band-0") as { x: number; y: number };
    expect(name.x).toBeCloseTo(band.x + 3, 6);
    expect(name.y).toBeCloseTo(band.y + 1, 6);
  });
});
