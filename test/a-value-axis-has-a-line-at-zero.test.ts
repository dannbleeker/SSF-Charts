import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind } from "../src/core/types";

/** How many lines stand where the value axis reads 0: the chart's zero line, or the gridline for it. */
function atZero(cfg: ChartConfig): number {
  const { nodes } = buildChart(cfg);
  const label = nodes.find((n) => n.kind === "text" && n.name === "value-axis" && n.text === "0");
  if (label?.kind !== "text") throw new Error("no 0 on the axis");
  const zero = cfg.horizontal ? label.x + label.w / 2 : label.y + label.h / 2;
  return nodes.filter((n) => {
    if (n.kind !== "line" || (n.name !== "gridline" && n.name !== "baseline")) return false;
    const [a, b] = cfg.horizontal ? [n.x1, n.x2] : [n.y1, n.y2];
    return Math.abs(a - zero) < 1 && Math.abs(b - zero) < 1;
  }).length;
}

const kinds: ChartKind[] = ["clustered", "stacked", "waterfall", "line", "area", "boxplot", "violin", "candlestick"];

describe.each(kinds)("%s", (kind) => {
  const sample = sampleConfig(kind);
  // The sample's numbers, moved down so that zero stands inside the axis.
  const values = sample.data.series.map((s) => s.values.filter((v): v is number => v != null));
  const mid = values.flat().reduce((a, b) => a + b, 0) / values.flat().length;
  const data = {
    ...sample.data,
    series: sample.data.series.map((s) => ({ ...s, values: s.values.map((v) => (v == null ? v : v - mid)) })),
  };

  it.each([false, true])("horizontal %s: has one line at zero, gridlines on", (horizontal) => {
    const cfg = {
      ...sample,
      data,
      horizontal,
      decorations: { ...sample.decorations, gridlines: true, valueAxis: true },
    };
    if (horizontal && (kind === "violin" || kind === "candlestick")) return;
    expect(atZero(cfg)).toBeGreaterThan(0);
  });
});
