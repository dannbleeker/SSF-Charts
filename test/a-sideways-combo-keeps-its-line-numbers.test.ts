import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

const texts = (cfg: ChartConfig, name: RegExp) =>
  buildChart(cfg)
    .nodes.filter((n): n is TextNode => n.kind === "text" && name.test(n.name ?? ""))
    .map((n) => n.text);

describe("a combo's line numbers", () => {
  it("are not moved sideways onto a column's number or total, and so dropped", () => {
    const cfg: ChartConfig = {
      kind: "combo",
      width: 640,
      height: 400,
      horizontal: true,
      decorations: { segmentLabels: true, totals: true },
      data: {
        categories: ["C0", "C1", "C2"],
        series: [
          { name: "A", values: [12294, 50444, 18571] },
          { name: "B", values: [37771, 22981, -23122] },
          { name: "Margin", type: "line", values: [64215, 87399, -4100] },
        ],
      },
    };
    expect(texts(cfg, /^combo-label-/)).toEqual(["64,215", "87,399", "-4,100"]);
  });

  it("add no empty decade to a logarithmic axis", () => {
    const cfg: ChartConfig = {
      kind: "combo",
      width: 480,
      height: 300,
      logScale: true,
      combo: { columns: "clustered" },
      decorations: { segmentLabels: true, valueAxis: true },
      data: {
        categories: ["a", "b", "c"],
        series: [
          { name: "Col", values: [10, 20, 30] },
          { name: "Line", type: "line", values: [100, 900, 9500] },
        ],
      },
    };
    const ticks = texts(cfg, /^value-axis$/);
    expect(ticks[ticks.length - 1]).toBe("10,000");
  });
});
