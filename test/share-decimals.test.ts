import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { shareDecimals } from "../src/core/format";
import { sampleConfig } from "../src/core/samples";
import type { TextNode } from "../src/core/scene";

/**
 * A drawn slice must never read as zero. "Under half a percent gets one decimal"
 * left a share under 0.05% printing "0.0%": a slice of one in a hundred thousand
 * was labelled as if it did not exist.
 */
const labels = (
  kind: "pie" | "doughnut" | "gauge" | "waffle",
  values: number[],
  extra: Record<string, unknown> = {},
) => {
  const base: any = sampleConfig(kind === "gauge" ? "doughnut" : kind);
  const cfg: any = {
    ...base,
    ...extra,
    width: 480,
    height: 300,
    pie: kind === "gauge" ? { semi: true } : base.pie,
    decorations: { ...(base.decorations ?? {}), segmentLabels: true },
    data: { categories: values.map((_, i) => `C${i + 1}`), series: [{ name: "S", values }] },
  };
  return (buildChart(cfg).nodes as TextNode[]).filter((n) => n.kind === "text").map((n) => n.text);
};

describe("shareDecimals", () => {
  it("adds decimals until a nonzero digit shows", () => {
    expect(shareDecimals(0.0003)).toBe(2); // 0.03%
    expect(shareDecimals(0.00001)).toBe(3); // 0.001%
    expect(shareDecimals(0.00003)).toBe(3); // 0.003%
  });
  it("adds decimals until a part of the whole no longer reads as all of it", () => {
    expect(shareDecimals(0.997)).toBe(1); // 99.7%
    expect(shareDecimals(0.9997)).toBe(2); // 99.97%
    expect(shareDecimals(0.994)).toBe(0);
    expect(shareDecimals(1), "all of it").toBe(0);
    expect(shareDecimals(1 - 1e-12), "all of it, but for the arithmetic").toBe(0);
    const drawn = labels("pie", [997, 3], { decorations: undefined });
    expect(drawn.join(" ")).not.toMatch(/\b100%/);
  });
  it("leaves a share of 0.05% or more where it was", () => {
    expect(shareDecimals(0.0005)).toBe(1);
    expect(shareDecimals(0.003)).toBe(1);
    expect(shareDecimals(0.006)).toBe(0);
    expect(shareDecimals(0.4, 2)).toBe(2);
    expect(shareDecimals(0)).toBe(0);
  });
  it("is capped at three decimals", () => {
    expect(shareDecimals(1e-12)).toBe(3);
  });
});

describe("a tiny drawn share is not labelled zero", () => {
  for (const kind of ["pie", "doughnut", "gauge"] as const) {
    it(`${kind}: one in a hundred thousand`, () => {
      const t = labels(kind, [1, 100000]).filter((x) => /C1/.test(x));
      expect(t.length, "the label is drawn").toBeGreaterThan(0);
      expect(t.join("|")).not.toMatch(/(^|[^\d.])0(\.0+)?%/);
      expect(t.join("|")).toMatch(/0\.001%/);
    });
  }
  it("waffle: the legend share", () => {
    const t = labels("waffle", [1, 100000]).filter((x) => /C1/.test(x));
    expect(t.join("|")).toMatch(/0\.001%/);
  });
});
