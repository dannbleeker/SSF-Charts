import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { formatNumber, resolveAxisFormat, resolveFormat } from "../src/core/format";
import type { TextNode } from "../src/core/scene";

/** Data that is all zero (or empty) has no fraction to show: a heatmap of zeros printed "0.00" in every cell. */
describe("auto decimals of data that is all zero", () => {
  it("resolves to none for zeros, negative zero and an empty list", () => {
    for (const values of [[0, 0, 0], [-0], [], [Number.NaN]]) expect(resolveFormat(values).decimals).toBe(0);
  });

  it("prints a heatmap of zeros as 0", () => {
    const scene = buildChart({
      kind: "heatmap",
      width: 480,
      height: 300,
      decorations: { segmentLabels: true },
      data: {
        categories: ["Q1", "Q2", "Q3"],
        series: [
          { name: "North", values: [0, 0, 0] },
          { name: "South", values: [0, 0, 0] },
        ],
      },
    });
    const cells = scene.nodes.filter((n): n is TextNode => n.kind === "text" && /^cell-label-/.test(n.name ?? ""));
    expect(cells).toHaveLength(6);
    expect(cells.map((c) => c.text)).toEqual(Array(6).fill("0"));
  });

  it("leaves data with a value as it was", () => {
    expect(resolveFormat([0, 0.5]).decimals).toBe(2);
    expect(resolveFormat([0, 4.5]).decimals).toBe(1);
    expect(formatNumber(0, resolveFormat([0, 12]))).toBe("0");
  });
});

/** The axis of data that is all zero is the fallback 0..1: its ticks read "0" and "1", as the labels beside them do. */
describe("the value axis of data that is all zero", () => {
  const texts = (kind: string, extra: object = {}) =>
    buildChart({
      kind,
      width: 480,
      height: 300,
      decorations: { labels: true, valueAxis: true },
      data: {
        categories: ["A", "B", "C"],
        series: [
          { name: "S", values: [0, 0, 0] },
          { name: "T", values: [0, 0, 0] },
        ],
      },
      ...extra,
    } as never).nodes.flatMap((n) => (n.kind === "text" ? [n.text] : []));

  it("prints whole ticks without a decimal", () => {
    for (const kind of ["clustered", "stacked", "line"]) {
      const t = texts(kind);
      expect(t, kind).toContain("1");
      expect(t, kind).not.toContain("1.0");
      expect(t, kind).not.toContain("0.0");
    }
  });

  it("leaves a step that has a fraction its decimals", () => {
    expect(texts("clustered", { scale: { min: 0, max: 0.5 } })).toContain("0.20");
    expect(texts("scatter")).toContain("0.5");
    expect(resolveAxisFormat([0, 0.5, 1]).decimals).toBe(1);
    expect(resolveAxisFormat([0, 1]).decimals).toBe(0);
    expect(resolveAxisFormat([0, 1, 2, 3]).decimals).toBe(0);
  });
});
