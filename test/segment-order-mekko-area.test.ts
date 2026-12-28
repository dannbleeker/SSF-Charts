import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sceneToSvg } from "../src/render/svg";
import { sampleConfig } from "../src/core/samples";
import type { SceneNode } from "../src/core/scene";
import type { ChartConfig, ChartKind } from "../src/core/types";

/**
 * Segment order (sheet / reverse / ascending / descending) was read by the column
 * kinds only: ticking it on a Marimekko or an area changed nothing. The manual
 * promises it with no kind limit, and the stacking is per category exactly as in a
 * column: ascending puts the smallest value at the foot of THAT category.
 */
function config(kind: ChartKind, segmentOrder: ChartConfig["segmentOrder"], horizontal = false): ChartConfig {
  const cfg: ChartConfig = { ...sampleConfig(kind), horizontal: horizontal || undefined };
  // A flat area edge, so a slab shows its own category's values and not a blend.
  cfg.decorations = { ...cfg.decorations, ...(kind === "area" ? { stepped: "after" as const } : {}) };
  return { ...cfg, segmentOrder };
}

/** Series indices of category `c`'s marks, from the foot of the plot upwards (or from the left). */
function stackAt(cfg: ChartConfig, c: number): number[] {
  const scene = buildChart(cfg) as unknown as { nodes: SceneNode[] };
  const prefix = cfg.kind === "area" ? "area" : "seg";
  const re = new RegExp(`^${prefix}-(\\d+)-${c}(-0)?$`);
  const marks = scene.nodes.flatMap((n) => {
    if (n.kind !== "rect") return [];
    const m = re.exec(n.name ?? "");
    return m ? [{ si: Number(m[1]), at: cfg.horizontal ? n.x : -(n.y + n.h) }] : [];
  });
  return marks.sort((a, b) => a.at - b.at).map((m) => m.si);
}

const KINDS: ChartKind[] = ["mekko", "area"];

describe("Segment order on a Marimekko and an area", () => {
  for (const kind of KINDS) {
    for (const horizontal of [false, true]) {
      const where = `${kind} ${horizontal ? "sideways" : "upright"}`;
      it(`${where}: sheet stacks in datasheet order, reverse the other way round`, () => {
        const sheet = stackAt(config(kind, undefined, horizontal), 0);
        expect(sheet.length).toBeGreaterThan(1);
        expect(sheet).toEqual([...sheet].sort((a, b) => a - b));
        expect(stackAt(config(kind, "reverse", horizontal), 0)).toEqual([...sheet].reverse());
      });
      it(`${where}: ascending / descending rank each category's own values`, () => {
        const base = config(kind, "ascending", horizontal);
        const cats = base.data.categories.length;
        for (let c = 0; c < cats; c++) {
          const value = (si: number) => Math.abs(base.data.series[si].values[c] ?? 0);
          const up = stackAt(base, c);
          const down = stackAt({ ...base, segmentOrder: "descending" }, c);
          if (up.length < 2) continue;
          expect(up.map(value), `${where} ascending, category ${c}`).toEqual([...up.map(value)].sort((a, b) => a - b));
          expect(down.map(value), `${where} descending, category ${c}`).toEqual(
            [...down.map(value)].sort((a, b) => b - a),
          );
        }
      });
    }
    it(`${kind}: "sheet" is the same scene as no setting, and a real order changes the scene`, () => {
      const svg = (o: ChartConfig["segmentOrder"]) => sceneToSvg(buildChart(config(kind, o)));
      expect(svg("sheet")).toBe(svg(undefined));
      for (const o of ["reverse", "ascending", "descending"] as const) expect(svg(o)).not.toBe(svg(undefined));
    });
  }
});

/** Two series that change places between two categories were ranked at each end, so their bands ran through each other. */
describe("bands of an area ranked by value", () => {
  it.each([
    ["ascending", false],
    ["descending", false],
    ["ascending", true],
  ] as const)("%s: every slab stands on the one below it (sideways: %s)", (segmentOrder, horizontal) => {
    const values = [
      [10, 60, 20],
      [40, 15, 45],
      [25, 30, 5],
    ];
    const { nodes } = buildChart({
      kind: "area",
      width: 480,
      height: 300,
      horizontal: horizontal || undefined,
      segmentOrder,
      data: { categories: ["A", "B", "C"], series: values.map((v, i) => ({ name: `S${i}`, values: v })) },
    });
    const columns = new Map<string, [number, number][]>();
    for (const n of nodes) {
      const at = n.kind === "rect" && /^area-\d+-(\d+-\d+)$/.exec(n.name ?? "");
      if (!at || n.kind !== "rect") continue;
      const ends: [number, number] = horizontal ? [n.x, n.x + n.w] : [n.y, n.y + n.h];
      columns.set(at[1], [...(columns.get(at[1]) ?? []), ends]);
    }
    expect(columns.size).toBeGreaterThan(20);
    for (const [k, slabs] of columns) {
      slabs.sort((a, b) => a[0] - b[0]);
      for (let i = 1; i < slabs.length; i++) expect(Math.abs(slabs[i][0] - slabs[i - 1][1]), k).toBeLessThan(0.3);
    }
  });
});
