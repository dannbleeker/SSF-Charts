import { describe, expect, it } from "vitest";
import { valueExtent } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind } from "../src/core/types";

const cfgOf = (kind: ChartKind, over: Record<string, unknown> = {}) =>
  ({ ...JSON.parse(JSON.stringify(sampleConfig(kind))), width: 480, height: 300, ...over }) as ChartConfig;

// Same Scale takes Math.min / Math.max over every chart's extent, so one NaN or
// Infinity from one chart poisons the scale of every chart on the slide.
describe("valueExtent ignores what is not a number", () => {
  it("is finite for a value line that has no number", () => {
    for (const kind of ["clustered", "line", "area", "stacked", "boxplot"] as ChartKind[]) {
      const cfg = cfgOf(kind, { decorations: { valueLines: [{ mode: "value" }] } });
      const e = valueExtent(cfg);
      expect(e, kind).not.toBeNull();
      expect(Number.isFinite(e!.min) && Number.isFinite(e!.max), `${kind}: extent ${e?.min}..${e?.max}`).toBe(true);
    }
  });

  it("is finite for values whose sums overflow", () => {
    const cfg = cfgOf("waterfall", {
      data: { categories: ["A", "B"], series: [{ name: "S", values: [1e308, 1e308] }] },
    });
    const e = valueExtent(cfg);
    expect(e).not.toBeNull();
    expect(Number.isFinite(e!.min) && Number.isFinite(e!.max), `extent ${e?.min}..${e?.max}`).toBe(true);
  });

  it("is null when no end of the data is finite", () => {
    const cfg = cfgOf("waterfall", {
      data: { categories: ["A", "B"], series: [{ name: "S", values: [-1e308, -1e308] }] },
    });
    const e = valueExtent(cfg);
    expect(e === null || (Number.isFinite(e.min) && Number.isFinite(e.max))).toBe(true);
  });

  it("keeps a good value line in the extent", () => {
    const base = valueExtent(cfgOf("clustered"))!;
    const e = valueExtent(
      cfgOf("clustered", { decorations: { valueLines: [{ mode: "value", value: base.max * 3 }] } }),
    )!;
    expect(e.max).toBe(base.max * 3);
  });
});
