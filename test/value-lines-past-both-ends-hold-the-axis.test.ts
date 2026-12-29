import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * A line past one end widened that end, and the other was worked out again from the data, in the wider axis' step: it could shrink
 * under a line that had fitted, which then stood on the axis' foot at another value.
 */
const cfg = (kind: string, values: number[], lines: number[]) =>
  ({
    kind,
    width: 480,
    height: 320,
    data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
    decorations: { valueAxis: true, valueLines: lines.map((value) => ({ mode: "value", value })) },
  }) as ChartConfig;

/** The value each line stands at, by the axis' own ticks. */
function stands(c: ChartConfig): number[] {
  const nodes = buildChart(c).nodes;
  const ticks = nodes.flatMap((n) =>
    n.kind === "text" && n.name === "value-axis" ? [{ v: Number(n.text.replace("−", "-")), y: n.y + n.h / 2 }] : [],
  );
  const [a, b] = [ticks[0], ticks[ticks.length - 1]];
  return nodes.flatMap((n) =>
    n.kind === "line" && /^value-line-?\d*$/.test(n.name ?? "")
      ? [a.v + ((n.y1 - a.y) / (b.y - a.y)) * (b.v - a.v)]
      : [],
  );
}

describe("value lines past the data at both ends", () => {
  it.each(["stacked", "clustered", "line", "area", "combo", "waterfall"])("%s", (kind) => {
    for (const [values, lines] of [
      [
        [-43, 33, 15],
        [-58, 61],
      ],
      [
        [42, -36],
        [59, -51],
      ],
      [
        [-43, 33, 15],
        [-46, 610],
      ],
    ]) {
      const at = stands(cfg(kind, values, lines));
      expect(at).toHaveLength(2);
      lines.forEach((v, i) => expect(Math.abs(at[i] - v), `${v} stands at ${at[i]}`).toBeLessThan(2));
    }
  });
});
