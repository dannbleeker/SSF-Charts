import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * A line chart's point labels step out of the way of its error bars. Each one asked every other label where it stood,
 * so a chart near the size limit took minutes. The cost must grow with the number of labels, not with its square.
 */
const chart = (points: number, error: boolean): ChartConfig => ({
  kind: "line",
  width: 720,
  height: 400,
  decorations: { segmentLabels: true },
  data: {
    categories: Array.from({ length: points }, (_, i) => "c" + i),
    series: [
      ...Array.from({ length: 20 }, (_, s) => ({
        name: "S" + s,
        values: Array.from({ length: points }, (_, i) => 10 + ((i * 7 + s * 13) % 90)),
      })),
      ...(error ? [{ name: "Error", values: Array.from({ length: points }, (_, i) => 1 + (i % 4)) }] : []),
    ],
  },
});
const ms = (cfg: ChartConfig) => {
  const t = performance.now();
  buildChart(cfg);
  return performance.now() - t;
};

describe("point labels and error bars on a very long line chart", () => {
  it("cost a small multiple of the same chart without error bars", () => {
    ms(chart(300, true));
    const plain = Math.min(ms(chart(2000, false)), ms(chart(2000, false)));
    const withBars = Math.min(ms(chart(2000, true)), ms(chart(2000, true)));
    expect(withBars, `${Math.round(withBars)} ms against ${Math.round(plain)} ms`).toBeLessThan(plain * 5 + 500);
  }, 120_000);
});
