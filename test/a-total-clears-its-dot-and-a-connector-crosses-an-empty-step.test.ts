import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { EllipseNode, LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

describe("a column total on a dot chart", () => {
  it.each(["dot", "range", "lollipop"] as const)("stands clear over the top %s mark", (barStyle) => {
    const cfg = sampleConfig("clustered");
    Object.assign(cfg, { width: 360, height: 240 });
    cfg.data = { categories: ["a", "b"], series: [{ name: "S", values: [40, 60] }] };
    cfg.decorations = { segmentLabels: true, totals: true, barStyle };
    const nodes = buildChart(cfg).nodes;
    const total = nodes.find((n): n is TextNode => n.kind === "text" && n.name === "total-1")!;
    const dot = nodes.find((n): n is EllipseNode => n.kind === "ellipse" && n.name === "seg-0-1")!;
    expect(total.y + total.h).toBeLessThanOrEqual(dot.cy - dot.ry);
  });
});

describe("a waterfall's dashed connector", () => {
  it.each([0, null])("runs on across a step of %s", (step) => {
    const nodes = buildChart({
      kind: "waterfall",
      width: 480,
      height: 300,
      data: {
        categories: ["Start", "Price", "FX", "Cost", "Net"],
        series: [{ name: "v", values: [100, 20, step, -30, "e"] }],
      },
    } as unknown as ChartConfig).nodes;
    const names = nodes.filter((n): n is LineNode => n.kind === "line").map((n) => n.name);
    expect(names).toContain("empty-bridge-2");
  });
});
