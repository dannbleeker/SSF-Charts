import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { formatNumber, resolveAxisFormat, resolveFormat } from "../src/core/format";
import type { ChartConfig } from "../src/core/types";

/** Automatic decimals gave one decimal to any chart under ten, so 3, 6 and 8 incidents read "3.0", "6.0" and "8.0". */
const texts = (cfg: Partial<ChartConfig>): string[] =>
  buildChart({ width: 480, height: 300, ...cfg } as ChartConfig).nodes.flatMap((n) =>
    n.kind === "text" ? [n.text] : [],
  );
const clustered = (values: number[], more: Partial<ChartConfig> = {}): Partial<ChartConfig> => ({
  kind: "clustered",
  data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "Incidents", values }] },
  decorations: { segmentLabels: true, valueAxis: true },
  ...more,
});

describe("automatic decimals", () => {
  it("are none where every value is whole, on the labels and on the axis", () => {
    const seen = texts(clustered([3, 6, 8]));
    expect(seen).toEqual(expect.arrayContaining(["3", "6", "8"]));
    expect(seen.filter((t) => /\.0$/.test(t))).toEqual([]);
    expect(resolveAxisFormat([0, 2, 4]).decimals).toBe(0);
  });

  it("stay one for all of them where one value has a fraction", () => {
    expect(texts(clustered([3, 6.5, 8]))).toEqual(expect.arrayContaining(["3.0", "6.5", "8.0"]));
  });

  it("take a sum of fractions that comes out whole for whole", () => {
    expect(resolveFormat([0.1 + 0.2 + 2.7]).decimals).toBe(0);
    expect(resolveFormat([3.0001]).decimals).toBe(1);
    expect(formatNumber(3)).toBe("3");
    expect(formatNumber(3.5)).toBe("3.5");
  });

  it("are left alone where the author wrote them", () => {
    expect(texts(clustered([3, 6, 8], { numberFormat: { decimals: 1 } }))).toContain("3.0");
  });

  it("keep the decimal of a mean of whole values", () => {
    const cfg = clustered([3, 6, 8]);
    expect(texts({ ...cfg, decorations: { ...cfg.decorations, valueLines: [{ mode: "mean" }] } }).join("|")).toMatch(
      /5\.7/,
    );
  });

  it("are the same in every panel, one of whole values beside one of fractions", () => {
    const seen = texts({
      kind: "clustered",
      multiples: { columns: 2 },
      data: {
        categories: ["A", "B"],
        series: [
          { name: "One", values: [3, 5] },
          { name: "Two", values: [2.5, 8] },
        ],
      },
      decorations: { segmentLabels: true },
    });
    expect(seen).toEqual(expect.arrayContaining(["3.0", "5.0", "2.5", "8.0"]));
  });
});
