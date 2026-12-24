import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { resolveFormat } from "../src/core/format";
import type { ChartConfig } from "../src/core/types";

/**
 * Small multiples read "auto" decimals once for the whole chart. Each panel read its own data, so a panel of 10, 12, 14
 * printed whole numbers beside a panel of 5, 7, 6 printed "5.0", "7.0": two precisions on one chart whose scale is
 * shared. A chart drawn whole has one; an authored count is the author's and stays.
 */

const multiples = (kind: string, numberFormat?: ChartConfig["numberFormat"]): ChartConfig =>
  ({
    kind,
    width: 480,
    height: 260,
    multiples: { columns: 2 },
    data: {
      categories: ["Q1", "Q2", "Q3"],
      series: [
        { name: "Big", values: [10, 12, 14] },
        { name: "Small", values: [5, 7, 6] },
      ],
    },
    decorations: { segmentLabels: true },
    numberFormat,
  }) as unknown as ChartConfig;

const labels = (cfg: ChartConfig, panel: number) =>
  buildChart(cfg)
    .nodes.filter((n) => n.kind === "text" && new RegExp(`^p${panel}-label-0-\\d$`).test(n.name ?? ""))
    .map((n) => (n as { text: string }).text);

describe("small multiples and the automatic decimals", () => {
  it.each(["clustered", "stacked"])("print one precision in every panel (%s)", (kind) => {
    expect(labels(multiples(kind), 0)).toEqual(["10", "12", "14"]);
    expect(labels(multiples(kind), 1)).toEqual(["5", "7", "6"]);
  });

  it("keeps an authored count as written", () => {
    expect(labels(multiples("clustered", { decimals: 1 }), 0)).toEqual(["10.0", "12.0", "14.0"]);
    expect(labels(multiples("clustered", { decimals: 1 }), 1)).toEqual(["5.0", "7.0", "6.0"]);
  });

  it("reads the larger magnitude where the other panel is the small one", () => {
    const cfg = multiples("clustered");
    cfg.data.series[1].values = [2.4, 3.6, 3.1];
    expect(labels(cfg, 0)).toEqual(["10", "12", "14"]);
    expect(labels(cfg, 1)).toEqual(["2", "4", "3"]);
  });

  it("leaves a table of sparklines, whose rows are unlike units, to its own rows", () => {
    const cfg = multiples("line");
    cfg.decorations = { sparkline: true } as ChartConfig["decorations"];
    cfg.data.series[1].values = [2.4, 3.6, 3.1];
    const texts = buildChart(cfg)
      .nodes.filter((n) => n.kind === "text" && /^p1-/.test(n.name ?? ""))
      .map((n) => (n as { text: string }).text);
    expect(
      texts.some((t) => /^\d\.\d$/.test(t)),
      texts.join(" "),
    ).toBe(true);
  });

  it("does not leak into the format a layout hands on", () => {
    expect(resolveFormat([5], { decimals: "auto", autoFrom: 20 })).not.toHaveProperty("autoFrom");
    expect(resolveFormat([5], { decimals: "auto", autoFrom: 20 }).decimals).toBe(0);
  });
});
