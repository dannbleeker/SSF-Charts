import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { niceTicks, tickStepFloor } from "../src/core/format";

/**
 * An author who fixes `numberFormat.decimals` has said how precise the axis reads.
 * The tick step used to ignore that and follow the range alone, so decimals: 0 on
 * y = 0.5 .. 2.5 drew gridlines every 0.5 labelled "1, 1, 2, 2, 3", and a
 * clustered chart of 0.2 .. 1.1 labelled "0, 1, 1, 2". Auto decimals widen to the
 * step (`resolveAxisFormat`); authored ones cannot, so the step is what yields.
 */

const AXES = /^(value-axis|y-axis|x-axis|secondary-axis)$/;
const axisGroup = (name: string): string | null => {
  if (AXES.test(name)) return name;
  const tick = /^tick-.*?(?:-([lr]))?$/.exec(name);
  return tick ? `tick-${tick[1] ?? ""}` : null;
};

/** The labels of each axis of a scene, by axis. */
function axes(scene: { nodes: any[] }): Map<string, string[]> {
  const out = new Map<string, string[]>();
  for (const n of scene.nodes) {
    if (n.kind !== "text") continue;
    const g = axisGroup(n.name ?? "");
    if (g) out.set(g, [...(out.get(g) ?? []), n.text]);
  }
  return out;
}

type Make = (v: number[], extra: any) => any;
const cats = (v: number[]) => v.map((_, i) => String.fromCharCode(97 + i));
const plain =
  (kind: string): Make =>
  (v, extra) => ({
    kind,
    width: 600,
    height: 400,
    ...extra,
    decorations: { valueAxis: true, categoryAxis: true },
    data: { categories: cats(v), series: [{ name: "S", values: v }] },
  });
const KINDS: Record<string, Make> = {
  clustered: plain("clustered"),
  stacked: plain("stacked"),
  line: plain("line"),
  area: plain("area"),
  waterfall: plain("waterfall"),
  horizontal: (v, e) => plain("clustered")(v, { ...e, horizontal: true }),
  scatter: (v, extra) => ({
    kind: "scatter",
    width: 600,
    height: 400,
    ...extra,
    decorations: { valueAxis: true, categoryAxis: true },
    data: {
      categories: cats(v),
      series: [
        { name: "X", values: v.map((_, i) => v[0] + i * (v[v.length - 1] - v[0]) * 0.31) },
        { name: "Y", values: v },
      ],
    },
  }),
  bubble: (v, extra) => ({
    kind: "bubble",
    width: 600,
    height: 400,
    ...extra,
    decorations: { valueAxis: true, categoryAxis: true },
    data: {
      categories: cats(v),
      series: [
        { name: "X", values: v.map((_, i) => v[0] + i * (v[v.length - 1] - v[0]) * 0.31) },
        { name: "Y", values: v },
        { name: "Size", values: v.map((_, i) => 3 + i) },
      ],
    },
  }),
  combo: (v, extra) => ({
    kind: "combo",
    width: 600,
    height: 400,
    ...extra,
    decorations: { valueAxis: true, categoryAxis: true },
    data: {
      categories: cats(v),
      series: [
        { name: "A", values: v },
        { name: "L", values: v.map((x) => x * 0.6), type: "line" },
      ],
    },
  }),
  secondary: (v, extra) => KINDS.combo(v, { ...extra, secondaryAxis: true }),
  radar: plain("radar"),
  butterfly: (v, extra) => ({
    kind: "butterfly",
    width: 600,
    height: 400,
    ...extra,
    decorations: { valueAxis: true, categoryAxis: true },
    data: {
      categories: cats(v),
      series: [
        { name: "L", values: v },
        { name: "R", values: v.map((x) => x * 0.8) },
      ],
    },
  }),
};

const LOS = [0, 0.2, 0.5, 1, 5, 10, 100, 1000];
const SPANS = [0.3, 0.7, 0.9, 1.5, 2.5, 4, 8, 15];

describe("an axis with authored decimals prints no duplicate tick labels", () => {
  it("the cases the finder reported", () => {
    const sc = KINDS.scatter([0.5, 1, 1.5, 2.5], { numberFormat: { decimals: 0 } });
    const labels = axes(buildChart(sc)).get("y-axis")!;
    expect(new Set(labels).size).toBe(labels.length);
    const col = plain("clustered")([0.2, 0.5, 0.9, 1.1], { numberFormat: { decimals: 0 } });
    const cl = axes(buildChart(col)).get("value-axis")!;
    expect(new Set(cl).size, JSON.stringify(cl)).toBe(cl.length);
  });

  for (const [name, make] of Object.entries(KINDS)) {
    it(`${name}: decimals 0..3 over many ranges`, () => {
      const bad: string[] = [];
      let drawn = 0;
      for (const decimals of [0, 1, 2, 3]) {
        for (const lo of LOS) {
          for (const span of SPANS) {
            for (const scale of [1, 0.01]) {
              const hi = (lo + span) * scale;
              const v = [lo * scale, lo * scale + (hi - lo * scale) * 0.3, lo * scale + (hi - lo * scale) * 0.6, hi];
              const scene = buildChart(make(v, { numberFormat: { decimals } }));
              for (const [axis, labels] of axes(scene)) {
                if (axis === "x-axis" && !["scatter", "bubble"].includes(name)) continue;
                drawn += labels.length;
                if (new Set(labels).size !== labels.length)
                  bad.push(`${name} d=${decimals} ${JSON.stringify(v)} ${axis}: ${labels.join(" ")}`);
              }
            }
          }
        }
      }
      expect(drawn, "the sweep drew no tick labels at all").toBeGreaterThan(0);
      expect(bad.slice(0, 5), `${bad.length} duplicate axes`).toEqual([]);
    });
  }
});

describe("niceTicks with a minimum step", () => {
  it("never steps finer than the floor, and leaves a coarser step alone", () => {
    expect(niceTicks(0.5, 2.5, 5, 1)).toEqual([0, 1, 2, 3]);
    expect(niceTicks(0, 100, 5, 1)).toEqual(niceTicks(0, 100, 5));
    expect(niceTicks(0, 1, 5, 0.01)).toEqual(niceTicks(0, 1, 5));
  });

  it("is asked only when decimals are authored", () => {
    expect(tickStepFloor({ decimals: 0 })).toBe(1);
    expect(tickStepFloor({ decimals: 2 })).toBeCloseTo(0.01);
    expect(tickStepFloor({ decimals: "auto" })).toBeUndefined();
    expect(tickStepFloor(undefined)).toBeUndefined();
  });
});
