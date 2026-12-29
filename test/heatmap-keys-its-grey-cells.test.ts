import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** A blank heatmap cell is drawn grey, as the tile map's "no data" tile is; the tile map's key ("no data") is now the heatmap's too. */
const cats = ["Jan", "Feb", "Mar", "Apr", "May"];
const heat = (rows: (number | null)[][], over: Partial<ChartConfig> = {}): ChartConfig => ({
  kind: "heatmap",
  width: 480,
  height: 300,
  data: { categories: cats, series: rows.map((values, i) => ({ name: `Row ${i + 1}`, values })) },
  ...over,
});
const key = (cfg: ChartConfig) => {
  const nodes = buildChart(cfg).nodes;
  const label = nodes.find((n): n is TextNode => n.kind === "text" && n.name === "legend-nodata-label");
  return { swatch: nodes.some((n) => n.kind === "rect" && n.name === "legend-nodata"), label: label?.text };
};

describe("the heatmap's key for blank cells", () => {
  it("is drawn beside the colour scale when a cell is blank", () => {
    expect(
      key(
        heat([
          [3, null, 5, 7, 2],
          [4, 6, 2, 1, 8],
        ]),
      ),
    ).toEqual({ swatch: true, label: "no data" });
  });

  it("is left out when every cell has a value", () => {
    expect(
      key(
        heat([
          [3, 1, 5, 7, 2],
          [4, 6, 2, 1, 8],
        ]),
      ).swatch,
    ).toBe(false);
  });

  it("is drawn beside the single swatch of data that is all one value", () => {
    expect(
      key(
        heat([
          [3, null, 3, 3, 3],
          [3, 3, 3, 3, 3],
        ]),
      ),
    ).toEqual({ swatch: true, label: "no data" });
  });

  it("is drawn after the calendar's Less/More strip", () => {
    const days = Array.from({ length: 30 }, (_, i) => new Date(Date.UTC(2026, 0, 1 + i)).toISOString().slice(0, 10));
    const values = days.map((_, i) => (i % 7 === 3 ? null : i % 11));
    const cfg: ChartConfig = {
      kind: "heatmap",
      heatmap: { calendar: true },
      width: 480,
      height: 260,
      data: { categories: days, series: [{ name: "Commits", values }] },
    };
    expect(key(cfg)).toEqual({ swatch: true, label: "no data" });
    // A done / not done calendar: one value, so no strip, and its grey days still say what they are.
    const done = values.map((v) => (v == null ? null : 1));
    cfg.data = { categories: days, series: [{ name: "Done", values: done }] };
    expect(key(cfg)).toEqual({ swatch: true, label: "no data" });
  });

  it("has its grey cell on the map with sized cells too, where a blank had no size and looked like a zero", () => {
    const nodes = buildChart(heat([[3, null, 0, 7, 2]], { heatmap: { sizeEncode: true } })).nodes;
    const side = (c: number) => nodes.flatMap((n) => (n.kind === "rect" && n.name === `cell-0-${c}` ? [n.w] : []))[0];
    expect(side(1)).toBe(side(3));
    expect(side(2)).toBe(0);
  });

  it("is dropped, not squeezed, where the frame has no room for it", () => {
    const nodes = buildChart(heat([[3, null, 5, 7, 2]], { width: 80, height: 60 })).nodes;
    for (const n of nodes)
      if (n.kind === "rect" || n.kind === "text")
        if (n.name?.startsWith("legend-nodata")) expect(n.x + n.w).toBeLessThanOrEqual(80);
  });
});

it("the key of a map with no value at all has the colour of its cells", () => {
  const { nodes } = buildChart({
    kind: "heatmap",
    width: 480,
    height: 300,
    data: { categories: ["Q1", "Q2"], series: ["North", "South"].map((name) => ({ name, values: [null, null] })) },
  });
  const key = nodes.find((n) => n.name === "legend-swatch");
  const cells = nodes.filter((n) => n.kind === "rect" && /^cell-/.test(n.name ?? ""));
  expect(cells).toHaveLength(4);
  for (const cell of cells) expect(cell.kind === "rect" && cell.fill).toBe(key?.kind === "rect" && key.fill);
});
