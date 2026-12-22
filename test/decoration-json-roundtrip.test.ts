import { describe, expect, it } from "vitest";
import { buildChart, normalizeConfig } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind } from "../src/core/types";

const cfgOf = (kind: ChartKind, over: Record<string, unknown> = {}) =>
  ({ ...JSON.parse(JSON.stringify(sampleConfig(kind))), width: 480, height: 300, ...over }) as ChartConfig;

// Shape tags store the config as JSON, where Infinity and NaN become null, so the
// chart re-drawn from a tag must equal the one that was drawn live.
describe("a decoration number JSON cannot hold draws the same chart before and after the round trip", () => {
  const same = (over: Record<string, unknown>) => {
    const base = cfgOf("clustered", over);
    const live = JSON.stringify(buildChart(base).nodes);
    const stored = JSON.stringify(buildChart(JSON.parse(JSON.stringify(base))).nodes);
    expect(live === stored).toBe(true);
  };
  it("callout dx = Infinity", () => same({ decorations: { callouts: [{ text: "x", category: 0, dx: Infinity }] } }));
  it("callout dy = NaN", () => same({ decorations: { callouts: [{ text: "x", category: 0, dy: NaN }] } }));
  it("value line value = Infinity", () => same({ decorations: { valueLines: [{ mode: "value", value: Infinity }] } }));
  it("band from/to = Infinity", () => same({ decorations: { bands: [{ axis: "y", from: 5, to: Infinity }] } }));
  it("normalizeConfig drops the nudge and keeps the rest of the callout", () => {
    const n = normalizeConfig(
      cfgOf("clustered", { decorations: { callouts: [{ text: "x", category: 0, dx: Infinity, dy: 3 }] } }),
    );
    expect(n.decorations!.callouts![0]).toEqual({ text: "x", category: 0, dy: 3 });
  });
  it("leaves a valid decoration list as the very same array", () => {
    const cfg = cfgOf("clustered", {
      decorations: {
        callouts: [{ text: "x", category: 0, dx: 4 }],
        valueLines: [{ mode: "mean" }, { mode: "value", value: 3 }],
      },
    });
    const n = normalizeConfig(cfg);
    expect(n.decorations!.callouts).toBe(cfg.decorations!.callouts);
    expect(n.decorations!.valueLines).toBe(cfg.decorations!.valueLines);
  });
});
