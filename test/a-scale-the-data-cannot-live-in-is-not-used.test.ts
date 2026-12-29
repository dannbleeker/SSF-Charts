import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

/**
 * A minimum over every value, left in its box when the data was replaced, drew a radar with every value on the outer ring: its own
 * scale lacked the rule of the other axes, that a scale the data cannot live in gives way to the data's own.
 */
const KINDS = [
  "stacked",
  "clustered",
  "waterfall",
  "line",
  "area",
  "combo",
  "boxplot",
  "radar",
  "violin",
  "candlestick",
];
const EXTRA: [string, Partial<ChartConfig>][] = [
  ["radar as bars", { kind: "radar", radar: { bars: true } }],
  ["stacked radar", { kind: "radar", radar: { stacked: true } }],
  ["slope", { kind: "line", decorations: { slope: true } }],
  ["sparkline", { kind: "line", decorations: { sparkline: true } }],
];
const CASES = [...KINDS.map((k): [string, Partial<ChartConfig>] => [k, { kind: k as ChartConfig["kind"] }]), ...EXTRA];

describe("a scale the data cannot live in", () => {
  for (const [name, over] of CASES)
    for (const scale of [{ min: 1e6 }, { max: -1e6 }, { min: -5, max: -5 }])
      it(`${name}, ${JSON.stringify(scale)}`, () => {
        const cfg = { ...sampleConfig(over.kind!), ...over };
        const own = buildChart({ ...cfg, scale: undefined });
        expect(buildChart({ ...cfg, scale }).nodes).toEqual(own.nodes);
      });

  it("a scale it can live in is still used", () => {
    for (const radar of [undefined, { bars: true }]) {
      const cfg = { ...sampleConfig("radar"), radar };
      expect(buildChart({ ...cfg, scale: { max: 50 } }).nodes).not.toEqual(
        buildChart({ ...cfg, scale: undefined }).nodes,
      );
    }
  });
});
