/**
 * Decimals do not add up to zero in a computer: 1.1 + 2.2 - 3.3 is 4.4e-16. That was printed as "0.000000000000", and a growth from
 * it as "+900,719,925,474,099,000%".
 */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

const texts = (cfg: Partial<ChartConfig>, ...rows: number[][]) =>
  buildChart({
    width: 480,
    height: 300,
    ...cfg,
    data: {
      categories: rows[0].map((_, i) => "C" + i),
      series: rows.map((values, i) => ({ name: "S" + i, values })),
    },
  } as ChartConfig).nodes.flatMap((n) => (n.kind === "text" ? [`${n.name}=${n.text}`] : []));
const all = (list: string[]) => list.join("\n");
const LEFT = 0.1 + 0.2 - 0.3;

describe("what a sum leaves behind is zero", () => {
  it("in a waterfall that comes back to it", () => {
    const row = [1.1, 2.2, -3.3, 4];
    const said = all(
      texts(
        { kind: "waterfall", decorations: { difference: { from: 2, to: 3, percent: true }, cagr: { from: 2, to: 3 } } },
        row,
      ),
    );
    expect(said).toContain("=+4.0");
    expect(said).toContain("CAGR n/a");
    // After a level a thousand times the last step.
    expect(all(texts({ kind: "waterfall", waterfall: { totalIndices: [3] } }, [1000.1, -999.8, -0.3, 0]))).not.toMatch(
      /0\.0000/,
    );
  });

  it("between two equal totals", () => {
    const said = texts(
      { kind: "stacked", decorations: { difference: { from: 0, to: 1, percent: false } } },
      [1.1, 3.3],
      [2.2, 0],
    );
    expect(said.filter((t) => t.startsWith("diff-label")).join()).toMatch(/=[+]?0\.0$/);
  });

  it("in a mean, a variance and a cell that holds a sum", () => {
    expect(
      all(texts({ kind: "clustered", decorations: { valueLines: [{ mode: "mean" }] } }, [0.1, 0.2, -0.3])),
    ).not.toMatch(/0\.000/);
    const pct = { variance: { actual: 0, reference: 1, mode: "percent" } } as ChartConfig["decorations"];
    expect(all(texts({ kind: "clustered", decorations: pct }, [4, 5], [1.1 + 2.2 - 3.3, 5]))).not.toMatch(/\d,\d{3},/);
    const labels = texts({ kind: "clustered" }, [5, 7, LEFT]);
    expect(labels.some((t) => t.endsWith("=5"))).toBe(true);
  });

  it.each(CHART_KINDS.map((k) => k.kind))("%s prints no string of zeros", (kind) => {
    for (const rows of [
      [[5, 7, LEFT]],
      [
        [1.1, 4, 5],
        [2.2, 4, 5],
        [-3.3, 4, 5],
      ],
    ])
      expect(all(texts({ kind, decorations: { totals: true, segmentLabels: true } }, ...rows))).not.toMatch(
        /0\.0000|\d,\d{3},\d{3},\d{3}/,
      );
  });

  it("CONTROL: a small number of its own stays one", () => {
    expect(all(texts({ kind: "clustered" }, [0.00004, 0.00002]))).toMatch(/0\.00004/);
  });
});
