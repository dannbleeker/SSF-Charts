import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";
import type { TextNode } from "../src/core/scene";

/** The period labels of a bump chart sat on the first row's line and markers (labels centred at y 30, marker top 33). */
const bump = (title: string | undefined, width: number, height: number): ChartConfig =>
  ({
    kind: "line",
    title,
    width,
    height,
    decorations: { bump: true, labels: true },
    data: {
      categories: ["2021", "2022", "2023", "2024", "2025"],
      series: [
        { name: "Acme", values: [1, 1, 2, 3, 2] },
        { name: "Globex", values: [2, 3, 1, 1, 1] },
        { name: "Initech", values: [3, 2, 3, 2, 3] },
      ],
    },
  }) as ChartConfig;

describe("bump chart period labels", () => {
  it.each([
    ["Market share rank", 320, 220],
    [undefined, 320, 220],
    ["Market share rank", 480, 300],
  ])("stand clear above the first row's markers (%s %ix%i)", (title, w, h) => {
    const scene = buildChart(bump(title, w, h));
    const markers = scene.nodes.filter((n) => /^bump-marker-/.test(n.name ?? ""));
    const top = Math.min(
      ...markers.map((m) => (m.kind === "ellipse" ? m.cy - m.ry : m.kind === "rect" ? m.y : Infinity)),
    );
    for (const t of scene.nodes.filter((n): n is TextNode => n.kind === "text" && /^period-/.test(n.name ?? "")))
      expect(inkOf(t).y1, t.text).toBeLessThan(top - 1);
  });
});
