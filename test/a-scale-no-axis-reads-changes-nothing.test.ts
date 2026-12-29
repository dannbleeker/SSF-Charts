import { expect, it } from "vitest";
import { buildChart, SCALE_KINDS } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

/** `scale` on a 100% chart or a Marimekko pins nothing, and the chart was still laid out as one whose height is compared with others. */
const DECOR = { cagr: { from: 0, to: 2 }, difference: { from: 0, to: 2 }, totals: true };
const others = CHART_KINDS.map((k) => k.kind).filter((k) => !SCALE_KINDS.includes(k));

it.each(others)("a scale on a %s", (kind) => {
  const cfg = { ...sampleConfig(kind), valueAxisTitle: "DKK million\nfixed prices\nexcl. VAT", decorations: DECOR };
  expect(buildChart({ ...cfg, scale: { min: 5, max: 150 } }).nodes).toEqual(
    buildChart({ ...cfg, scale: undefined }).nodes,
  );
});

it.each(["stacked100", "mekko"] as const)("a scale on a combo over %s columns", (columns) => {
  const cfg: ChartConfig = { ...sampleConfig("combo"), combo: { columns }, decorations: DECOR };
  expect(buildChart({ ...cfg, scale: { min: 5, max: 150 } }).nodes).toEqual(
    buildChart({ ...cfg, scale: undefined }).nodes,
  );
});
