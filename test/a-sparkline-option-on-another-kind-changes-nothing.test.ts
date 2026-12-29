import { expect, it } from "vitest";
import { buildChart, valueExtent } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";

/**
 * `decorations.sparkline` stays with a chart whose kind is changed. Small multiples of columns then drew each panel on a scale of its own,
 * and 90 stood as tall as 900: the layouts asked for the kind, the shared scale asked for the option alone.
 */
it.each(CHART_KINDS.map((k) => k.kind).filter((k) => k !== "line" && k !== "area"))("%s", (kind) => {
  for (const multiples of [undefined, {}]) {
    const cfg = { ...sampleConfig(kind), multiples };
    const flagged = { ...cfg, decorations: { ...cfg.decorations, sparkline: true } };
    expect(buildChart(flagged).nodes).toEqual(buildChart(cfg).nodes);
    expect(valueExtent(flagged)).toEqual(valueExtent(cfg));
  }
});
