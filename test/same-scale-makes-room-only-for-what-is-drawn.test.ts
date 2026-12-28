import { expect, it } from "vitest";
import { buildChart, valueExtent } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

/**
 * Same scale works out how far a chart reaches beside the drawing, not from it, so the two can part: a sideways chart made room
 * for value lines it does not draw. Every kind, upright and sideways, alone and in panels, is asked both questions here.
 */
const names = (cfg: ChartConfig) => buildChart(cfg).nodes.map((n) => n.name ?? "");
/** Marks of `cfg` that `base` does not have, its axis aside. */
const drawsMore = (cfg: ChartConfig, base: ChartConfig) => {
  const had = new Set(names(base));
  return names(cfg).some((name) => !had.has(name) && !/gridline|axis|tick/.test(name));
};

it.each(CHART_KINDS.map((k) => k.kind))("%s", (kind) => {
  for (const horizontal of [false, true])
    for (const multiples of [undefined, {}]) {
      const base = { ...sampleConfig(kind), horizontal, multiples } as ChartConfig;
      const reach = valueExtent(base)?.max;
      if (!reach) continue;
      const far = reach * 3;
      const { categories, series } = base.data;
      const row = (name: string): ChartConfig => ({
        ...base,
        data: { ...base.data, series: [...series, { name, values: categories.map(() => far) }] },
      });
      const valueLines = [{ mode: "value" as const, value: far }];
      const added = {
        "value line": { ...base, decorations: { ...base.decorations, valueLines } },
        Error: row("Error"),
        Target: row("Target"),
      };
      for (const [what, cfg] of Object.entries(added))
        expect(
          valueExtent(cfg)!.max > reach * 1.5,
          `${horizontal ? "sideways, " : ""}${multiples ? "panels, " : ""}${what}: makes room / is drawn`,
        ).toBe(drawsMore(cfg, base));
    }
});
