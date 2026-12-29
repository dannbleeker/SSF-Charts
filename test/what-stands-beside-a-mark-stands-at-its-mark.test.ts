/**
 * A layout publishes how wide each category's column is, and one of POINTS published the room each point has. The difference arrow
 * read that as the mark: on a line of 24 months its arrow stood on the month AFTER the one it measures, its dashed level began half a
 * slot off the point, and `Target` ticks of neighbouring points ran into one line.
 */
import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind } from "../src/core/types";

const months = (kind: ChartKind, n: number, over: Partial<ChartConfig> = {}): ChartConfig => ({
  kind,
  width: 480,
  height: 300,
  data: {
    categories: Array.from({ length: n }, (_, i) => `M${i + 1}`),
    series: [{ name: "S", values: Array.from({ length: n }, (_, i) => 40 + ((i * 7) % 23)) }],
  },
  ...over,
});
const lines = (cfg: ChartConfig, name: RegExp) =>
  buildChart(cfg).nodes.flatMap((n) => (n.kind === "line" && name.test(n.name ?? "") ? [n] : []));

for (const kind of ["line", "area", "slope", "bump", "sparkline"] as const) {
  const points = (n: number, decorations: ChartConfig["decorations"]) =>
    kind === "line" || kind === "area"
      ? months(kind, n, { decorations })
      : months("line", n, { decorations: { ...decorations, [kind]: true } });
  for (const n of [3, 24, 36])
    it(`${kind}, ${n} points: the arrow is nearest the point it measures to and its level starts at the other`, () => {
      const [from, to] = [0, Math.min(5, n - 2)];
      const cfg = points(n, { difference: { from, to } });
      const [arrow] = lines(cfg, /^diff-line$/);
      const [level] = lines(cfg, /^diff-level$/);
      if (!arrow) return expect(["slope", "bump"], "no arrow drawn").toContain(kind);
      // Where the points stand: a chart's bands meet midway between them, so the target ticks' or the bands' middles say it.
      const mid = (c: number) => {
        const r = buildChart(points(n, { bands: [{ axis: "x", from: c, to: c }] })).nodes.find(
          (x) => x.name === "band-0",
        );
        return r?.kind === "rect" ? r.x + r.w / 2 : NaN;
      };
      const [at, next] = [mid(to), mid(to + 1)];
      if (Number.isNaN(at)) return;
      expect(arrow.x1).toBeGreaterThan(at);
      expect(arrow.x1 - at).toBeLessThan(15);
      if (n === 3) {
        expect(next - arrow.x1).toBeGreaterThan(arrow.x1 - at);
        expect(level.x1).toBeLessThan(mid(1) / 2);
      }
    });
}

for (const [what, cfg] of [
  ["line", months("line", 12)],
  ["area", months("area", 24)],
  ["touching columns", months("clustered", 12, { gapWidth: 0 })],
  ["touching bars", months("clustered", 12, { gapWidth: 0, horizontal: true })],
] as const)
  it(`${what}: the target ticks of neighbours do not run into each other`, () => {
    const n = cfg.data.categories.length;
    const data = {
      ...cfg.data,
      series: [...cfg.data.series, { name: "Target", values: Array(n).fill(55) as number[] }],
    };
    const ticks = lines({ ...cfg, data }, /^target-\d+$/).map((t) =>
      cfg.horizontal ? [Math.min(t.y1, t.y2), Math.max(t.y1, t.y2)] : [t.x1, t.x2],
    );
    expect(ticks).toHaveLength(n);
    ticks.sort((a, b) => a[0] - b[0]);
    for (let i = 1; i < n; i++) expect(ticks[i][0]).toBeGreaterThan(ticks[i - 1][1]);
    for (const [a, b] of ticks.slice(1, -1)) expect(b - a).toBeGreaterThan(5);
  });

it("a mekko column of nothing gets no band, and no name over its neighbour", () => {
  const data = {
    categories: ["a", "b", "c"],
    series: [
      { name: "x", values: [5, 0, 30] },
      { name: "y", values: [2, 0, 3] },
    ],
  };
  const drawn = (from: number, to: number) =>
    buildChart({
      ...sampleConfig("mekko"),
      data,
      decorations: { bands: [{ axis: "x", from, to, label: "Key" }] },
    }).nodes.filter((n) => /^band-/.test(n.name ?? "")).length;
  expect(drawn(1, 1)).toBe(0);
  expect(drawn(0, 1)).toBeGreaterThan(0);
});
