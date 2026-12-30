import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";
import { textWidth } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { nudgeAxes } from "../src/taskpane/nudge-names";

const day = 20000;
const gantt = (
  categories: string[],
  series: { name: string; values: (number | null)[] }[],
  width = 480,
  height = 240,
): ChartConfig => ({
  kind: "gantt",
  width,
  height,
  data: { categories, dates: true, series },
});
const tasks = (extra: { name: string; values: (number | null)[] }[], width = 480, height = 240) =>
  gantt(
    ["Design", "Build", "Test"],
    [
      { name: "Start", values: [day, day + 60, day + 120] },
      { name: "End", values: [day + 60, day + 120, day + 180] },
      ...extra,
    ],
    width,
    height,
  );
const texts = (cfg: ChartConfig, prefix: string) =>
  buildChart(cfg).nodes.filter((n): n is TextNode => n.kind === "text" && !!n.name?.startsWith(prefix));

describe("a gantt bracket's name", () => {
  it.each(["Testing", "User testing", "Go-live"])("is written in full beside a short span (%s)", (label) => {
    const span = label === "Go-live" ? 1 : 7;
    const cfg = tasks([{ name: `Bracket: ${label}`, values: [day + 90, day + 90 + span, null] }]);
    expect(texts(cfg, "bracket-label-").map((t) => t.text)).toEqual([label]);
  });

  it("keeps off its neighbour in the same row", () => {
    const cfg = tasks([
      { name: "Bracket: Preparation work", values: [day + 60, day + 70, null] },
      { name: "Bracket: Handover to operations", values: [day + 71, day + 81, null] },
    ]);
    const [a, b] = texts(cfg, "bracket-label-");
    const ink = (t: TextNode) => textWidth(t.text, t.fontSize, true) / 2;
    expect(a.x + a.w / 2 + ink(a)).toBeLessThanOrEqual(b.x + b.w / 2 - ink(b) + 0.01);
  });

  it("is left out with its bracket when the chart is too low for another row", () => {
    const rows = Array.from({ length: 16 }, (_, i) => ({ name: `Bracket: B${i}`, values: [day, day + 100, null] }));
    const scene = buildChart(tasks(rows, 480, 300));
    for (const n of scene.nodes) if (n.kind === "line") expect(Math.max(n.y1, n.y2)).toBeLessThanOrEqual(300);
    expect(texts(tasks(rows, 480, 300), "bracket-label-").length).toBeLessThan(6);
    expect(texts(tasks(rows.slice(0, 4), 480, 100), "bracket-label-")).toHaveLength(1);
  });
});

describe("a gantt's columns", () => {
  it("keep each heading over its own column", () => {
    const cfg = tasks(
      [
        { name: "Column Budget 2026 (EUR k)", values: [120, 80, 10] },
        { name: "Column Actual 2026 (EUR k)", values: [130, 70, 9] },
      ],
      640,
      200,
    );
    for (const head of texts(cfg, "col-head-"))
      expect(textWidth(head.text, head.fontSize, true)).toBeLessThanOrEqual(head.w + 0.01);
  });

  const sectioned = (width: number, name: string, figures: number[]) =>
    gantt(
      [name, ">Design", ">Build"],
      [
        { name: "Start", values: [null, day, day + 14] },
        { name: "End", values: [null, day + 14, day + 45] },
        { name: "Column Budget", values: figures },
      ],
      width,
    );

  it("never stand as a heading with no figures under it", () => {
    for (let width = 160; width <= 480; width += 10) {
      const cfg = sectioned(width, "Phase", [1200001, 1, 2]);
      const heads = texts(cfg, "col-head-").length;
      expect(texts(cfg, "col-0-").length, `width ${width}`).toBe(heads * 3);
    }
  });

  it("give a section's name the room its shrunk figure leaves", () => {
    const [name] = texts(sectioned(480, "Preparation and design work", [3000000, 1234567890123, 40000]), "category-0");
    expect(name.text).toBe("Preparation and design work");
  });

  it("carry their nudges through a row edit", () => {
    expect(nudgeAxes("gantt", "col-0-1")).toEqual([null, "category"]);
    expect(nudgeAxes("gantt", "col-head-0")).toEqual([null]);
    expect(nudgeAxes("gantt", "bracket-label-1")).toEqual([null]);
  });
});
