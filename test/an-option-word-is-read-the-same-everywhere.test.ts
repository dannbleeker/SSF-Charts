import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { plainParts } from "../src/core/config-parts";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

/**
 * An option that is one of a few words, or a switch, was compared by each layout for itself, and a misspelled one landed in the branch
 * that was left over: "Tukey" drew min-max whiskers, "bars" drew dots, "false" was on. One word that says nothing is the default.
 */
type Rec = Record<string, unknown>;
const WORDS: [part: string, option: string, right: string][] = [
  ["", "segmentOrder", "reverse"],
  ["", "categorySort", "descending"],
  ["", "map", "eu"],
  ["decorations", "tightLabelPriority", "line"],
  ["decorations", "valueAxis", "datamarks"],
  ["decorations", "tickMode", "data"],
  ["decorations", "gridShape", "circle"],
  ["decorations", "marginals", "both"],
  ["decorations", "barStyle", "lollipop"],
  ["decorations", "stepped", "after"],
  ["boxplot", "whiskers", "minmax"],
  ["boxplot", "quartileMethod", "inclusive"],
  ["heatmap", "mode", "diverging"],
  ["heatmap", "totals", "both"],
  ["heatmap", "symbols", "sign"],
  ["tilemap", "shape", "hex"],
  ["tilemap", "glyph", "bars"],
  ["scatter", "spread", "x"],
  ["gantt", "lanes", "owner"],
  ["combo", "columns", "clustered"],
  ["combo", "lineAxes", "independent"],
];
const SWITCHES: [string, string][] = [
  ["", "horizontal"],
  ["", "secondaryAxis"],
  ["", "logScale"],
  ["", "pareto"],
  ["decorations", "totals"],
  ["decorations", "valueAxis"],
  ["decorations", "segmentLabels"],
  ["decorations", "smooth"],
  ["numberFormat", "forceSign"],
  ["numberFormat", "grouping"],
  ["pie", "semi"],
  ["boxplot", "notch"],
  ["heatmap", "calendar"],
  ["radar", "perSpoke"],
  ["gantt", "workdays"],
];
const withOption = (cfg: ChartConfig, part: string, option: string, ...value: unknown[]): ChartConfig => {
  const out = { ...(cfg as unknown as Rec) };
  const rec: Rec = part ? { ...(out[part] as Rec | undefined) } : out;
  if (value.length) rec[option] = value[0];
  else delete rec[option];
  if (part) out[part] = rec;
  return out as unknown as ChartConfig;
};
const drawn = (cfg: ChartConfig) => JSON.stringify(buildChart(cfg).nodes);

describe("an option that is a word or a switch", () => {
  it.each(CHART_KINDS.map((k) => k.kind))(
    "%s: is the default when it says nothing, and the word when it is spelled in capitals",
    (kind) => {
      const cfg = sampleConfig(kind);
      for (const [part, option, right] of WORDS) {
        const left = drawn(withOption(cfg, part, option));
        for (const wrong of ["bars and all", 7, "x".repeat(100)])
          if (option !== "valueAxis" || typeof wrong === "string")
            expect(drawn(withOption(cfg, part, option, wrong)), `${option}: ${wrong}`).toBe(left);
        expect(drawn(withOption(cfg, part, option, ` ${right.toUpperCase()} `)), `${option}: ${right}`).toBe(
          drawn(withOption(cfg, part, option, right)),
        );
      }
      for (const [part, option] of SWITCHES)
        for (const on of [true, false])
          expect(drawn(withOption(cfg, part, option, on ? "True" : "false")), `${option}: ${on}`).toBe(
            drawn(withOption(cfg, part, option, on)),
          );
    },
  );

  it("reads a series' type, scenario and pattern the same way, and gives a config back as it is when all are fine", () => {
    const cfg = sampleConfig("combo");
    expect(plainParts(cfg)).toBe(cfg);
    const [a, ...rest] = cfg.data.series;
    const odd = { ...a, type: "Line", scenario: "py", pattern: "stripes" } as unknown as typeof a;
    const read = plainParts({ ...cfg, data: { ...cfg.data, series: [odd, ...rest] } }).data.series[0];
    expect(read).toEqual({ ...a, type: "line", scenario: "PY" });
  });
});
