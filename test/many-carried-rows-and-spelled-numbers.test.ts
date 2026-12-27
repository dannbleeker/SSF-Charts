import { describe, expect, it } from "vitest";
import { buildChart, valueExtent } from "../src/core/chart";
import { shareDecimals } from "../src/core/format";
import type { ChartConfig } from "../src/core/types";

const build = (cfg: unknown) => buildChart(cfg as ChartConfig);
const row = (name: string, values: (number | null)[]) => ({ name, values });

describe("small multiples with many Error rows", () => {
  it("are measured in about a second at the caps, not in twenty", () => {
    const cfg = {
      kind: "clustered",
      width: 480,
      height: 300,
      multiples: { columns: 4 },
      data: {
        categories: Array.from({ length: 4096 }, (_, i) => `c${i}`),
        series: [
          ...Array.from({ length: 56 }, (_, i) => row(`s${i}`, [i + 1])),
          ...Array.from({ length: 200 }, () => row("Error", [])),
        ],
      },
    } as unknown as ChartConfig;
    const start = performance.now();
    expect(valueExtent(cfg)).toMatchObject({ min: 0, max: 56 });
    // About 1 s on its own, and 20 s before.
    expect(performance.now() - start).toBeLessThan(8000);
  }, 60000);

  it("draw what the first rows say, as with one of each", () => {
    const cfg = (extra: ReturnType<typeof row>[]) => ({
      kind: "line",
      width: 480,
      height: 300,
      multiples: {},
      data: { categories: ["a", "b"], series: [row("A", [10, 20]), row("B", [12, 9]), ...extra] },
    });
    const once = [
      row("Error+", [3, null]),
      row("Error-", [null, 4]),
      row("Target", [15, 18]),
      row("Band low", [5, 6]),
      row("Band high", [25, 26]),
    ];
    const again = [row("Error +", [9, null]), row("Band  Low", [1, 1]), row("band high", [99, 99])];
    expect(build(cfg([...once, ...again])).nodes).toEqual(build(cfg(once)).nodes);
  });
});

describe("band rows on an area chart, which draws nothing for them", () => {
  const bands = [row("Band low", [40, 40]), row("Band high", [90, 90])];
  it.each([undefined, {}])("do not stretch its axis (multiples %o)", (multiples) => {
    const cfg = (extra: ReturnType<typeof row>[]) =>
      ({
        kind: "area",
        width: 480,
        height: 300,
        multiples,
        data: { categories: ["a", "b"], series: [row("A", [10, 20]), row("B", [10, 20]), ...extra] },
      }) as unknown as ChartConfig;
    expect(valueExtent(cfg(bands))).toEqual(valueExtent(cfg([])));
    expect(build(cfg(bands)).nodes).toEqual(build(cfg([])).nodes);
  });
});

describe("a number written as text in a decoration", () => {
  const nodes = (decorations: object) =>
    build({
      kind: "clustered",
      width: 480,
      height: 300,
      data: { categories: ["a", "b"], series: [row("A", [10, 60])] },
      decorations,
    }).nodes;
  const line = (value: unknown) => ({ valueLines: [{ mode: "value", value }] });
  const band = (from: unknown) => ({ bands: [{ axis: "y", from, to: 55 }] });
  const callout = (dy: unknown) => ({ callouts: [{ text: "x", category: 0, dy }] });

  it("is read as that number", () => {
    expect(nodes(line("50"))).toEqual(nodes(line(50)));
    expect(nodes({ valueLine: { mode: "value", value: "50" } })).toEqual(
      nodes({ valueLine: { mode: "value", value: 50 } }),
    );
    expect(nodes(band("50"))).toEqual(nodes(band(50)));
    expect(nodes(callout("20"))).toEqual(nodes(callout(20)));
  });

  it.each(["abc", true, {}])("anything else (%o) is no number: no line, no band, no nudge", (odd) => {
    expect(nodes(line(odd))).toEqual(nodes({}));
    expect(nodes(band(odd))).toEqual(nodes({}));
    expect(nodes(callout(odd))).toEqual(nodes(callout(undefined)));
  });
});

describe("negative decimals", () => {
  it("draw a Pareto chart, rounded to whole percents", () => {
    expect(shareDecimals(0.4, -1)).toBe(0);
    const cfg = {
      kind: "clustered",
      pareto: true,
      width: 480,
      height: 300,
      numberFormat: { decimals: -1 },
      data: { categories: ["a", "b"], series: [row("A", [30, 60])] },
    };
    expect(build(cfg).nodes.length).toBeGreaterThan(0);
  });
});
