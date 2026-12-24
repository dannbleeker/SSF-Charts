import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * A sideways range (or dot, or lollipop) with one measured cell in a row prints its
 * value beside the mark, and the total standing right after it said the same
 * number again: "40 40", once per panel of small multiples, as each panel has one
 * series. A total that only repeats that label is not drawn.
 */

const chart = (over: Partial<ChartConfig>, series = 2, deco: Record<string, unknown> = {}): ChartConfig =>
  ({
    kind: "clustered",
    width: 480,
    height: 240,
    horizontal: true,
    data: {
      categories: ["A", "B"],
      series: [
        { name: "S", values: [40, 25] },
        { name: "T", values: [30, 20] },
      ].slice(0, series),
    },
    decorations: { totals: true, segmentLabels: true, barStyle: "range", ...deco },
    ...over,
  }) as ChartConfig;

const names = (cfg: ChartConfig, re: RegExp) =>
  buildChart(cfg)
    .nodes.filter((n) => n.kind === "text" && re.test(n.name ?? ""))
    .map((n) => (n as { text: string }).text);

describe("a sideways range total that only repeats its label", () => {
  it("small multiples: each panel prints its value once", () => {
    const cfg = chart({ multiples: { columns: 2 } });
    expect(names(cfg, /label-0-\d$/)).toEqual(["40", "25", "30", "20"]);
    expect(names(cfg, /total-\d$/)).toEqual([]);
  });

  it("one series, any dot style: no repeating total", () => {
    for (const barStyle of ["range", "dot", "lollipop"])
      expect(names(chart({}, 1, { barStyle }), /(^|-)total-\d$/), barStyle).toEqual([]);
  });

  it("a total that says more than the label stays: two series, or a label with the series name", () => {
    expect(names(chart({}, 2), /^total-\d$/)).toEqual(["70", "45"]);
    expect(names(chart({}, 1, { labelContent: ["series", "value"] }), /^total-\d$/)).toEqual(["40", "25"]);
  });

  it("bars and upright charts keep their totals", () => {
    expect(names(chart({}, 1, { barStyle: "bar" }), /^total-\d$/)).toEqual(["40", "25"]);
    expect(names(chart({ horizontal: false }, 1), /^total-\d$/)).toEqual(["40", "25"]);
  });
});
