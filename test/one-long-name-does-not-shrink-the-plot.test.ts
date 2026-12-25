import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { SceneNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * The room beside a plot was sized from the widest name, uncapped: at 480x300 one 44-character category left the radar
 * web a dot, and a 36-character slice left the semi gauge at its 20pt floor. The name is bounded and cut or shrunk to
 * the room it has, as the heatmap's row names are; a short name draws as before.
 */
const LONG = "Customer onboarding experience and retention rate overall";
const cats = (name: string) => [name, "Data", "Talent", "Process", "Tech", "Culture"];

const spoke = (nodes: SceneNode[]) => {
  const l = nodes.find((n) => n.kind === "line" && n.name === "spoke-0");
  if (l?.kind !== "line") throw new Error("no spoke");
  return Math.hypot(l.x2 - l.x1, l.y2 - l.y1);
};
const wedgeR = (nodes: SceneNode[]) =>
  Math.max(...nodes.map((n) => (n.kind === "wedge" && /^(slice|group)-/.test(n.name ?? "") ? n.r : 0)));
const cell = (nodes: SceneNode[]) => {
  const c = nodes.find((n) => n.kind === "rect" && /^waffle-cell-/.test(n.name ?? ""));
  if (c?.kind !== "rect") throw new Error("no cell");
  return c.w;
};

const radar = (name: string): ChartConfig => ({
  kind: "radar",
  width: 480,
  height: 300,
  data: { categories: cats(name), series: [{ name: "Today", values: [3, 2, 3, 2, 4, 3] }] },
});
const gauge = (name: string): ChartConfig =>
  ({
    kind: "doughnut",
    width: 480,
    height: 300,
    pie: { semi: true },
    data: { categories: [name, "Rest"], series: [{ name: "s", values: [70, 30] }] },
  }) as ChartConfig;
const sunburst = (name: string): ChartConfig => ({
  kind: "sunburst",
  width: 480,
  height: 300,
  data: { categories: [`Group | ${name}`, "Group | B", "Other | C"], series: [{ name: "s", values: [30, 20, 50] }] },
});
const waffle = (name: string): ChartConfig => ({
  kind: "waffle",
  width: 480,
  height: 300,
  data: { categories: [name, "Rest"], series: [{ name: "s", values: [70, 30] }] },
});

describe("one long name beside a plot", () => {
  it("leaves the radar web at more than half the size a short name gives", () => {
    const short = spoke(buildChart(radar("Customer")).nodes);
    expect(spoke(buildChart(radar(LONG)).nodes)).toBeGreaterThan(short * 0.5);
  });

  it("cuts the radar's long name, and keeps it whole when it is short", () => {
    const label = (name: string) =>
      buildChart(radar(name)).nodes.find((n) => n.kind === "text" && n.name === "category-0");
    const cut = label(LONG);
    expect(cut?.kind === "text" && cut.text.endsWith("…")).toBe(true);
    const whole = label("Customer");
    expect(whole?.kind === "text" && whole.text).toBe("Customer");
  });

  it("leaves the semi gauge's arc at more than half the size a short name gives", () => {
    const short = wedgeR(buildChart(gauge("Customer")).nodes);
    expect(wedgeR(buildChart(gauge(LONG.slice(0, 36))).nodes)).toBeGreaterThan(short * 0.5);
  });

  it("leaves the sunburst ring at more than half the size a short name gives", () => {
    const short = wedgeR(buildChart(sunburst("Customer")).nodes);
    expect(wedgeR(buildChart(sunburst(LONG)).nodes)).toBeGreaterThan(short * 0.5);
  });

  it("leaves the waffle grid at more than half the size a short name gives", () => {
    const short = cell(buildChart(waffle("Customer")).nodes);
    expect(cell(buildChart(waffle(LONG)).nodes)).toBeGreaterThan(short * 0.5);
  });
});
