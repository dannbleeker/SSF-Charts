/** Numbers that were cut at the edge, struck by a line or covered by another number, on the charts whose own pass did not know them. */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf, sharedInk } from "./helpers/label-ink";

const nodes = (cfg: object) => buildChart({ width: 480, height: 300, ...cfg } as ChartConfig).nodes;
const texts = (all: ReturnType<typeof nodes>, name: RegExp) =>
  all.filter((n): n is TextNode => n.kind === "text" && name.test(n.name ?? ""));
const rows = (categories: string[], ...series: [string, number[], object?][]) => ({
  categories,
  series: series.map(([name, values, more]) => ({ name, values, ...more })),
});
describe("a number in the way gives way", () => {
  it("a line's first and last label stand on the chart whole", () => {
    const labels = texts(
      nodes({
        kind: "line",
        data: rows(
          ["2022", "2023", "2024", "2025", "2026", "2027"],
          ["Online sales", [410, 430, 420, 450, 440, 460]],
          ["Retail stores", [300, 310, 290, 330, 320, 340]],
        ),
        decorations: { labelContent: ["series", "value"], seriesLabels: false },
      }),
      /^label-/,
    );
    expect(labels).toHaveLength(12);
    for (const t of labels) {
      expect(t.text).toMatch(/\d$/);
      expect(inkOf(t).x0).toBeGreaterThanOrEqual(-0.5);
      expect(inkOf(t).x1).toBeLessThanOrEqual(480.5);
    }
  });

  it("the grand total stands clear of a growth arrow under a set maximum", () => {
    for (const kind of ["clustered", "stacked"]) {
      const all = nodes({
        kind,
        data: rows(["1", "2", "3", "4", "5", "6"], ["S", [392499, 356766, 584160, 887759, 667750, 549281]]),
        decorations: { cagr: { from: 0, to: 5 }, grandTotal: true },
        scale: { max: 1200000 },
      });
      const [grand] = texts(all, /^grand-total$/).map(inkOf);
      const head = all.find((n) => n.kind === "arrowhead" && n.name === "cagr-head") as { x: number; y: number };
      expect(grand).toBeDefined();
      const over = head.x > grand.x0 && head.x < grand.x1 && head.y > grand.y0 && head.y < grand.y1;
      expect(over).toBe(false);
    }
  });

  it("a mean line does not run through a combo's or a box plot's number", () => {
    const combo = rows(
      ["N", "S", "E", "W", "M"],
      ["A", [80, 40, 62, 30, 75]],
      ["L", [58, 61, 57, 60, 59], { type: "line" }],
    );
    const box = rows(
      ["A", "B", "C"],
      ["Min", [20, 30, 25]],
      ["Q1", [40, 45, 42]],
      ["Median", [56, 57, 55]],
      ["Q3", [70, 75, 72]],
      ["Max", [90, 95, 92]],
    );
    for (const [kind, data, value] of [
      ["combo", combo, 60],
      ["boxplot", box, 57.4],
    ] as const) {
      const all = nodes({ kind, data, decorations: { valueLines: [{ mode: "value", value }] } });
      const line = all.find((n) => n.kind === "line" && n.name === "value-line-0") as { y1: number };
      const struck = texts(all, /^(combo|median)-label-/).filter((t) => {
        const b = inkOf(t);
        return line.y1 > b.y0 + 0.5 && line.y1 < b.y1 - 0.5;
      });
      expect(struck.map((t) => t.text)).toEqual([]);
    }
  });

  it("on a sideways line chart, no number stands on another or under the chart", () => {
    const decorations = { labelContent: ["series", "value"] };
    const at = { kind: "line", height: 200, horizontal: true };
    const a = nodes({
      ...at,
      title: "Sales by year",
      data: rows(["1", "2", "3"], ["Retail", [25, 16, 15]], ["Online", [2, 9, 24]], ["Error", [8, 5, 6]]),
      decorations,
    });
    const labels = texts(a, /^label-/);
    expect(labels.filter((p, i) => labels.some((q, j) => j > i && sharedInk(p, q) > 1)).map((t) => t.text)).toEqual([]);
    const b = nodes({
      ...at,
      data: rows(
        ["1", "2", "3"],
        ["Retail", [27, 7, 11]],
        ["Online", [13, 14, 13]],
        ["Target", [11, 24, 14]],
        ["Error", [4, 3, 4]],
      ),
    });
    for (const t of texts(b, /^label-/)) expect(inkOf(t).y1).toBeLessThanOrEqual(200.5);
  });

  it.each(CHART_KINDS.map((k) => k.kind))("%s starts without an axis end that fits its own numbers only", (kind) => {
    expect(sampleConfig(kind).scale).toBeUndefined();
  });
});
