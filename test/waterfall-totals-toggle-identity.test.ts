import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sceneToSvg } from "../src/render/svg";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

/**
 * A fresh waterfall's "Column totals" box reads ticked (the pane shows
 * `totals ?? segmentLabels`) while `totals` is absent. Unticking and reticking
 * writes `totals: true`. Same box state, so it must be the same scene: it used to
 * reserve a headroom band the fresh chart did not, and shifted the bars about 6pt.
 */
function svg(totals: boolean | undefined, horizontal: boolean): string {
  const cfg: ChartConfig = { ...sampleConfig("waterfall"), horizontal: horizontal || undefined };
  const { totals: _drop, ...rest } = cfg.decorations ?? ({} as NonNullable<ChartConfig["decorations"]>);
  cfg.decorations = { ...rest, segmentLabels: true, ...(totals === undefined ? {} : { totals }) };
  return sceneToSvg(buildChart(cfg));
}

describe("waterfall: Column totals off then on", () => {
  for (const horizontal of [false, true]) {
    it(`${horizontal ? "sideways" : "upright"}: totals undefined and totals true are the same scene`, () => {
      expect(svg(true, horizontal)).toBe(svg(undefined, horizontal));
    });
  }
});
