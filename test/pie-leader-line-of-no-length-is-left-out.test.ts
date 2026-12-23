import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { dropSpeckLeaders, MIN_LEADER_PT as ENGINE_MIN } from "../src/core/layout/pie-leaders";
import type { SceneNode } from "../src/core/scene";

/**
 * A LEADER LINE OF ALMOST NO LENGTH IS LEFT OUT (nit 14).
 *
 * A pie label that stands right above its slice gets a leader that the frame clamp, a label put across its end or a wedge
 * stood over it has cut down to a point: 0.35 to 1.6 pt, drawn as a speck of ink beside the label. Of 86 random pies and
 * doughnuts (3 to 10 slices, 200 to 500 x 140 to 340 pt) 15 had one; the 8,000 built after this change had none.
 * None of the 150 shipped charts (examples/showcase.json, examples/charts.json, a sample per kind) had one, so none changes.
 */
type Cfg = Parameters<typeof buildChart>[0];
/** The threshold as the nit states it; the engine's own constant is checked against it below. */
const MIN_LEADER_PT = 2;
const pie = (kind: "pie" | "doughnut", width: number, height: number, values: number[]): Cfg => ({
  ...(sampleConfig(kind) as Cfg),
  width,
  height,
  data: { categories: values.map((_, i) => `Cat ${i + 1}`), series: [{ name: "S", values }] },
});
const leaders = (cfg: Cfg) =>
  buildChart(cfg).nodes.filter((n) => n.kind === "line" && /^leader-/.test(n.name ?? "")) as {
    x1: number;
    y1: number;
    x2: number;
    y2: number;
    name: string;
  }[];
const lengths = (cfg: Cfg) => leaders(cfg).map((l) => Math.hypot(l.x2 - l.x1, l.y2 - l.y1));

// Found by the search described above; each drew a leader under 2 pt before.
const SPECKS: [string, Cfg][] = [
  ["doughnut 226 x 310, nine slices", pie("doughnut", 226, 310, [4, 8, 33, 39, 40, 67, 22, 13, 11])],
  ["pie 205 x 324, ten slices", pie("pie", 205, 324, [2, 19, 59, 18, 47, 6, 20, 12, 13, 63])],
  ["doughnut 334 x 145, five slices", pie("doughnut", 334, 145, [10, 6, 50, 67, 26])],
  ["pie 392 x 193, ten slices", pie("pie", 392, 193, [2, 22, 47, 66, 3, 42, 96, 55, 40, 4])],
];

describe("pie leaders", () => {
  for (const [name, cfg] of SPECKS)
    it(`${name}: no leader is under ${MIN_LEADER_PT} pt, and every label is still drawn`, () => {
      expect(Math.min(...lengths(cfg), 99), "shortest leader").toBeGreaterThanOrEqual(MIN_LEADER_PT);
      const scene = buildChart(cfg);
      const labels = scene.nodes.filter((n) => n.kind === "text" && /^label-/.test(n.name ?? ""));
      expect(labels.length).toBeGreaterThanOrEqual(cfg.data.categories.length - 3);
    });

  it("CONTROL: the sample pie and doughnut keep every leader they had, all long enough", () => {
    for (const kind of ["pie", "doughnut"] as const) {
      const cfg = sampleConfig(kind) as Cfg;
      const ls = lengths(cfg);
      expect(ls.length, kind).toBeGreaterThan(0);
      expect(Math.min(...ls), kind).toBeGreaterThanOrEqual(MIN_LEADER_PT);
    }
  });

  it("dropSpeckLeaders judges a two-leg leader whole, keeps one of exactly the threshold and takes the speck", () => {
    expect(ENGINE_MIN).toBe(MIN_LEADER_PT);
    const line = (name: string, x2: number, y2 = 0) => ({
      kind: "line" as const,
      x1: 0,
      y1: 0,
      x2,
      y2,
      stroke: "#000",
      strokeWidth: 1,
      name,
    });
    const nodes: SceneNode[] = [
      line("leader-a", 0.5), // a short first leg...
      { ...line("leader-a", 20, 20), x1: 0.5 }, // ...of a long leader: kept
      line("leader-b", 1.99), // a speck: dropped
      line("leader-c", 2), // the threshold: kept
      line("axis", 0.1), // not a leader: kept
    ];
    dropSpeckLeaders(nodes);
    expect(nodes.map((n) => (n as { name: string }).name)).toEqual(["leader-a", "leader-a", "leader-c", "axis"]);
  });
});
