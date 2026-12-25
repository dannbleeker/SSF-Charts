import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { placeLabels } from "../src/core/labels";
import { sampleConfig } from "../src/core/samples";
import { spreadAlongAxis } from "../src/core/spread";
import type { ChartConfig } from "../src/core/types";

/**
 * A config at the size caps comes from other people's decks and links. Three passes grew with the square of its size: 256 callouts
 * over 4096 categories took 17 s, labels or a spread over 4096 points on one spot 8 s each, with the pane frozen. The limits here
 * leave room for a busy machine; each case took several times its limit before.
 */
const seconds = (run: () => void) => {
  const start = performance.now();
  run();
  return (performance.now() - start) / 1000;
};

describe("work at the size caps is bounded", () => {
  it("256 callouts over 4096 categories", () => {
    const cfg = sampleConfig("stacked");
    const n = 4096;
    cfg.data = {
      categories: Array.from({ length: n }, (_, i) => `C${i}`),
      series: [
        { name: "A", values: Array.from({ length: n }, (_, i) => 10 + (i % 7)) },
        { name: "B", values: Array.from({ length: n }, (_, i) => 5 + (i % 5)) },
      ],
    };
    cfg.decorations = {
      ...cfg.decorations,
      callouts: Array.from({ length: 256 }, (_, i) => ({ category: i * 16, text: `Note ${i}` })),
    };
    expect(seconds(() => buildChart(cfg))).toBeLessThan(9);
  }, 120000);

  it("256 series with every label, line and callout on", () => {
    const n = 256;
    const every = Array.from({ length: n }, (_, i) => i);
    const cfg = sampleConfig("line");
    cfg.data = {
      categories: every.map((i) => `C${i}`),
      series: every.map((j) => ({ name: `S${j}`, values: every.map((i) => ((i * 37 + j * 91) % 101) - 10) })),
    };
    cfg.decorations = {
      segmentLabels: true,
      seriesLabels: true,
      valueLines: every.map((i) => ({ mode: "value" as const, value: i / 3 })),
      callouts: every.map((i) => ({ category: i, text: `Note ${i}` })),
    };
    expect(seconds(() => buildChart(cfg))).toBeLessThan(12);
  }, 240000);

  it("256 callouts, lines and bands and a grand total over 25,000 shapes, in one chart and in 48 panels", () => {
    const every = Array.from({ length: 256 }, (_, i) => i);
    const build = (kind: "clustered" | "line", cats: number, series: number, multiples?: ChartConfig["multiples"]) =>
      buildChart({
        ...sampleConfig(kind),
        multiples,
        data: {
          categories: every.slice(0, cats).map((i) => `C${i}`),
          series: every.slice(0, series).map((j) => ({
            name: `S${j}`,
            values: every.slice(0, cats).map((i) => ((i * 37 + j * 91) % 101) - 10),
          })),
        },
        decorations: {
          segmentLabels: true,
          totals: true,
          grandTotal: true,
          barStyle: "range",
          callouts: every.map((i) => ({ category: Math.floor((i * cats) / 256), text: `Note ${i}` })),
          valueLines: every.map((i) => ({ mode: "value", value: i / 3, label: `v${i}` })),
          bands: every.map((i) => ({ axis: i % 2 ? "x" : "y", from: i / 3, to: i / 3 + 1, label: `band${i}` })),
        },
      });
    expect(seconds(() => build("clustered", 128, 96))).toBeLessThan(4);
    expect(seconds(() => build("line", 256, 48, { columns: 4 }))).toBeLessThan(5);
  }, 240000);

  it("labels of 30,000 points on one spot", () => {
    const requests = Array.from({ length: 30000 }, () => ({ cx: 50, cy: 50, r: 3, w: 20, h: 10 }));
    const markers = requests.map((r) => ({ x: r.cx - 3, y: r.cy - 3, w: 6, h: 6 }));
    let placed = 0;
    const bounds = { x: 0, y: 0, w: 400, h: 300 };
    expect(seconds(() => (placed = placeLabels(requests, bounds, markers).length))).toBeLessThan(9);
    expect(placed, "the first labels still find their places").toBeGreaterThan(1);
  }, 240000);

  it("a spread of 8,192 points on one spot, which still moves them apart within the cap", () => {
    const items = Array.from({ length: 8192 }, () => ({ m: 100, c: 50, r: 4 }));
    let moved: number[] = [];
    expect(seconds(() => (moved = spreadAlongAxis(items, { limit: 6, min: 0, max: 200 })))).toBeLessThan(9);
    expect(moved.some((d) => d !== 0)).toBe(true);
    expect(moved.every((d) => Math.abs(d) <= 6)).toBe(true);
  }, 240000);
});
