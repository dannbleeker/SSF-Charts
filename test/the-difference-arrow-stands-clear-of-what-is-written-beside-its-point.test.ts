/**
 * Where the difference arrow stands was read off the point alone, and what the layout writes beside that point was decided elsewhere:
 * the arrow of a sparkline, a small slope or a bump chart went through the last value or the line's name.
 */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

const YEARS = ["2021", "2022", "2023", "2024", "2025", "2026"];
const revenue = { name: "Revenue", values: [40, 55, 48, 70, 86] };
const cost = { name: "Operating cost", values: [30, 35, 38, 44, 50] };
const ends = (s: typeof revenue) => ({ ...s, values: [s.values[0], s.values[4]] });
const chart = (
  series: ChartConfig["data"]["series"],
  decorations: ChartConfig["decorations"],
  over: Partial<ChartConfig> = {},
): ChartConfig => {
  const n = series[0].values.length;
  const difference = { from: 0, to: n - 1 };
  const data = { categories: YEARS.slice(0, n), series };
  return { kind: "line", width: 420, height: 260, data, decorations: { difference, ...decorations }, ...over };
};
const small = { width: 240, height: 160 };
const cases: Record<string, ChartConfig> = {
  "a sparkline": chart([revenue], { sparkline: true }, { width: 240, height: 100 }),
  "a wide sparkline": chart([revenue], { sparkline: true }, { width: 900, height: 500 }),
  "a sparkline of long values": chart([{ name: "A", values: [4000, 5000, 4800, 7000, 45200] }], { sparkline: true }),
  "a table of sparklines": chart([revenue, cost], { sparkline: true }, { multiples: { columns: 1 } }),
  "two lines with numbers": chart(
    [
      { name: "A", values: [900, 1000, 1200, 1400, 1600] },
      { name: "B", values: [800, 900, 1000, 1300, 1550] },
    ],
    { segmentLabels: true, seriesLabels: true },
  ),
  "a small slope": chart([ends(revenue), ends(cost)], { slope: true }, small),
  "a slope": chart([ends(revenue), ends(cost)], { slope: true }),
  "a small bump chart": chart([revenue, cost], { bump: true }, small),
  "a bump chart": chart([revenue, cost], { bump: true }),
  "a small fall, less than the head is long": chart(
    [{ name: "Revenue", values: [11000, 11500, 12000, 12500, 12450] }],
    { segmentLabels: true, difference: { from: 3, to: 4 } },
    { width: 480, height: 300 },
  ),
};
for (const [what, cfg] of Object.entries(cases))
  it(`${what}: the arrow goes through nothing that is written`, () => {
    const { nodes } = buildChart(cfg);
    // The shaft, and the head as the line it covers.
    const arrows = nodes.flatMap((n) =>
      n.kind === "line" && n.name?.endsWith("diff-line")
        ? [n]
        : n.kind === "arrowhead" && n.name?.endsWith("diff-head")
          ? [{ x1: n.x, y1: n.y, y2: n.y - Math.sign(n.angle) * 1.8 * n.size }]
          : [],
    );
    expect(arrows.length).toBeGreaterThan(0);
    for (const a of arrows)
      for (const t of nodes) {
        if (t.kind !== "text" || !t.text.trim()) continue;
        const ink = inkOf(t);
        const struck = a.x1 > ink.x0 && a.x1 < ink.x1 && Math.max(a.y1, a.y2) > ink.y0 && Math.min(a.y1, a.y2) < ink.y1;
        expect(struck, t.text).toBe(false);
      }
  });

it("the dashed level of a last point starts past the number written beside it", () => {
  const cfg = chart([revenue], { sparkline: true, difference: { from: 4, to: 0 } }, { width: 240, height: 80 });
  const { nodes } = buildChart(cfg);
  const level = nodes.find((n) => n.name === "diff-level");
  const end = nodes.find((n) => n.name === "spark-end-0");
  if (level?.kind !== "line" || end?.kind !== "text") throw new Error("no level or no end value");
  expect(level.x1).toBeGreaterThanOrEqual(inkOf(end).x1);
});

it("a sparkline with no room beside its last value is drawn without the arrow, and one with room has it", () => {
  const one = [{ name: "Alpha", values: [10, 14, 13, 22] }];
  const drawn = (width: number) =>
    buildChart(chart(one, { sparkline: true }, { width, height: 36 })).nodes.some((n) => n.name === "diff-line");
  expect([drawn(95), drawn(240)]).toEqual([false, true]);
});

it("the caption stays off a small sparkline's name", () => {
  const one = [{ name: "Alpha", values: [10, 14, 13, 22] }];
  for (let width = 80; width <= 130; width += 5) {
    const { nodes } = buildChart(chart(one, { sparkline: true }, { width, height: 36 }));
    const name = nodes.find((n) => n.name === "spark-label");
    const caption = nodes.find((n) => n.name === "diff-label");
    if (name?.kind !== "text" || caption?.kind !== "text") continue;
    expect(inkOf(caption).x0, `${width} wide`).toBeGreaterThanOrEqual(inkOf(name).x1);
  }
});

/** Where a chart's marks stand, without the difference decoration's own nodes. */
const marks = (cfg: ChartConfig) =>
  JSON.stringify(buildChart(cfg).nodes.filter((n) => !n.name?.startsWith("diff-") && n.kind !== "text"));

for (const { kind } of CHART_KINDS)
  for (const look of kind === "line" ? ["", "sparkline", "slope", "bump"] : [""])
    it(`${look || kind}: a difference arrow that is not drawn takes no room`, () => {
      const base = sampleConfig(kind);
      const series = base.data.series.map((s, i) => ({
        ...s,
        values: i && kind === "line" ? s.values : [null, ...s.values.slice(1)],
      }));
      const decorations = { ...base.decorations, ...(look ? { [look]: true } : {}), difference: undefined };
      const cfg: ChartConfig = { ...base, data: { ...base.data, series }, decorations };
      const difference = { from: 0, to: base.data.categories.length - 1 };
      const asked: ChartConfig = { ...cfg, decorations: { ...decorations, difference } };
      if (buildChart(asked).nodes.some((n) => n.name?.startsWith("diff-"))) return;
      expect(marks(asked)).toBe(marks(cfg));
    });

describe("on a scale the charts are compared by", () => {
  /** The height of one column, by its name in the chart. */
  const height = (cfg: ChartConfig, name: string) => {
    const bar = buildChart(cfg).nodes.find((n) => n.name === name);
    if (bar?.kind !== "rect") throw new Error(`no column ${name}`);
    return bar.h;
  };
  const difference = { difference: { from: 0, to: 2 } };
  it("equal values stay equally high where one chart's arrow is not drawn", () => {
    const pinned = (values: (number | null)[]): ChartConfig => ({
      ...chart([{ name: "S", values } as never], difference, { kind: "clustered", width: 300 }),
      scale: { min: 0, max: 200 },
    });
    expect(height(pinned([null, 120, 140]), "seg-0-2")).toBeCloseTo(height(pinned([100, 120, 140]), "seg-0-2"), 6);
  });

  it("and in every panel of small multiples", () => {
    const series = [
      { name: "Core", values: [100, 120, 140] },
      { name: "New", values: [null, 60, 100] },
    ];
    const panels = chart(series as never, difference, { kind: "clustered", width: 600, multiples: {} });
    expect(height(panels, "p1-seg-0-2")).toBeCloseTo(height(panels, "p0-seg-0-0"), 6);
  });
});

it("in a small table of sparklines neither the arrow nor its caption stands on a value or a name", () => {
  const rows = [
    { name: "A", values: [10, 14, 12, 18, 16, 22] },
    { name: "B", values: [20, 17, 18, 15, 16, 12] },
    { name: "C", values: [5, 9, 7, 8, 6, 7] },
  ];
  const struck: string[] = [];
  let arrows = 0;
  for (const [width, height] of [
    [120, 70],
    [160, 70],
    [200, 70],
    [200, 90],
    [300, 150],
  ]) {
    const cfg = chart(
      rows,
      { sparkline: true, difference: { from: 0, to: 5 } },
      { width, height, multiples: { columns: 1 } },
    );
    const { nodes } = buildChart(cfg);
    const texts = nodes.filter((n) => n.kind === "text" && !!n.text);
    for (const n of texts)
      if (/diff-label$/.test(n.name ?? "") && n.kind === "text") {
        arrows++;
        const c = inkOf(n);
        for (const o of texts) {
          if (o === n || o.kind !== "text") continue;
          const b = inkOf(o);
          if (c.x0 < b.x1 && b.x0 < c.x1 && c.y0 < b.y1 && b.y0 < c.y1)
            struck.push(`${width}x${height} ${n.text} on ${o.text}`);
        }
      }
  }
  expect(arrows).toBeGreaterThan(0);
  expect(struck).toEqual([]);
});
