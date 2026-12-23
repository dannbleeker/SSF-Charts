import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { slicesLabelledOverWedges } from "../src/core/layout/pie-collide";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * THE HANG-OUT PASS OF AN EXPLODED PIE KEEPS THE NAMES IT HANGS OUT.
 *
 * `drawSlicesClearOfExploded` draws a pie again with a label hung out to the exploded edge where one sat over a wedge, keeps a
 * pass only if it is no worse, and takes out the names that are still over a wedge. The sweep's rule, "no outside label's ink is on
 * a wedge", is met just as well by DROPPING a name, so a mutation run left every part of the pass alive: the loop never
 * running, the never-worse guard, the final filter, the 1.08 of the exploded edge, the filter of exploded slices out of the
 * order, and the right-hand comparison of it. These tests assert what the pass is FOR as well: that the names stay.
 *
 * Two kinds of assertion, over test/fixtures/pie-hang-out.json (numbers measured at 5a760133, the commit before the pass,
 * and now):
 *  - a dozen named charts that had a label over a wedge then: the number of names each prints is pinned, with none over a
 *    wedge and none out of order;
 *  - a sweep, per family: in the charts that had no overlap then, no name is lost (the pass never runs on them), and in the
 *    ones that had, the names printed are pinned and none is over a wedge.
 */

interface Example {
  cfg: ChartConfig;
  names: number;
  was: { names: number; over: number };
}
const fixture = JSON.parse(readFileSync("test/fixtures/pie-hang-out.json", "utf8")) as {
  examples: Example[];
  sweep: {
    frames: [number, number][];
    ns: number[];
    hadOverlap: string[];
    families: Record<string, { charts: number; keptChartsOld: number; keptChartsNew: number; overlapNewNames: number }>;
  };
};

/** The outside names a scene prints: one text a slice, "label-N". */
const namesOf = (cfg: ChartConfig): number =>
  buildChart(cfg).nodes.filter((n) => n.kind === "text" && /^label-/.test(n.name ?? "") && (n as { text: string }).text)
    .length;
const explodedOf = (cfg: ChartConfig) => new Set((cfg.pie?.explode ?? []).map(String));

/**
 * The slices' names that sit out of their slices' order down a side of the pie, worked out here and not by `pairsOutOfOrder`:
 * a check that is the code under test cannot see the code under test go wrong. A name on the right of the pie (left-aligned
 * text) must be no higher than the one of the slice before it, and on the left (right-aligned) no lower; an exploded slice's
 * own name hangs from its own, moved, centre and is not part of the order.
 */
function outOfOrder(cfg: ChartConfig): string[] {
  const exploded = explodedOf(cfg);
  const labels = buildChart(cfg).nodes.filter(
    (n): n is TextNode => n.kind === "text" && !!n.text && /^label-\d+$/.test(n.name ?? ""),
  );
  const out: string[] = [];
  for (const align of ["left", "right"]) {
    const side = labels
      .filter((l) => l.align === align && !exploded.has(l.name!.slice(6)))
      .map((l) => ({ slice: Number(l.name!.slice(6)), y: l.y + l.h / 2 }))
      .sort((a, b) => a.slice - b.slice);
    for (let k = 1; k < side.length; k++) {
      const [prev, now] = [side[k - 1], side[k]];
      if (align === "left" ? now.y < prev.y - 0.01 : now.y > prev.y + 0.01) out.push(`${prev.slice}|${now.slice}`);
    }
  }
  return out;
}

describe("a dozen charts that had a name over a wedge before the pass", () => {
  it.each(fixture.examples.map((e, i) => [i, e] as const))(
    "example %i keeps its names, hung out, over no wedge and in order",
    (_i, e) => {
      const scene = buildChart(e.cfg).nodes;
      const kind = `${e.cfg.kind} of ${e.cfg.data.categories.length} slices, ${e.cfg.width}x${e.cfg.height}`;
      expect(e.was.over, `${kind} did not have a name over a wedge at 5a760133`).toBeGreaterThan(0);
      expect(slicesLabelledOverWedges(scene), `${kind}: a name is over a wedge`).toEqual([]);
      expect(outOfOrder(e.cfg), `${kind}: names are out of their slices' order`).toEqual([]);
      // Neither more nor fewer than the pass leaves: fewer is a name that was dropped, more a name left over a wedge
      // or one the pass added.
      expect(namesOf(e.cfg), `${kind}: names printed`).toBe(e.names);
      // And never fewer than one a pie loses to the clearing of a label (the old picture had the name over a wedge).
      expect(e.names, `${kind}: more than a name lost to the pass`).toBeGreaterThanOrEqual(e.was.names - 1);
    },
  );
});

const NAMES = ["Nord", "Syd", "Øst", "Vest", "Udland", "Ukendt", "Andet", "Mere", "Sidste", "Ti"];
const LONG = [
  "Omsætning fra erhvervskunder i Region Hovedstaden",
  "Dækningsbidrag efter fragtomkostninger",
  "Medarbejdertilfredshedsundersøgelsen",
  "Kundeservice og reklamationer",
  "Øvrige driftsomkostninger inkl. leasing",
];
const patterns: Record<string, (n: number) => number[]> = {
  equal: (n) => Array.from({ length: n }, () => 10),
  ramp: (n) => Array.from({ length: n }, (_, i) => 10 + i),
  geometric: (n) => Array.from({ length: n }, (_, i) => 100 * 0.7 ** i),
  dominant: (n) => Array.from({ length: n }, (_, i) => (i === 0 ? 70 : 30 / (n - 1))),
  bigThenSmall: (n) => Array.from({ length: n }, (_, i) => (i < 3 ? 40 : 1 + (i % 3))),
  tailFirst: (n) => Array.from({ length: n }, (_, i) => (i < n - 3 ? 1 + (i % 3) : 40)),
  mixed: (n) => Array.from({ length: n }, (_, i) => [45, 30, 20, 3, 2, 0.5, 8, 1, 12, 0.05][i % 10]),
};
const radiusOf = (n: number): number[] => Array.from({ length: n }, (_, i) => 1 + ((i * 7 + 3) % 9));
/** The sweep's chart for an id like "exploded|ramp|480x300|S|20", as test/pie-label-geometry-sweep.test.ts builds them. */
const cfgOfId = (id: string): ChartConfig => {
  const [family, pattern, frame, names, count] = id.split("|");
  const [width, height] = frame.split("x").map(Number);
  const n = Number(count);
  const values = patterns[pattern](n);
  const variable = family.startsWith("variable radius");
  return {
    kind: family.includes("doughnut") ? "doughnut" : "pie",
    width,
    height,
    data: {
      categories: values.map((_, i) => (names === "L" ? LONG[i % LONG.length] : (NAMES[i] ?? `Kategori ${i + 1}`))),
      series: [{ name: "V", values }, ...(variable ? [{ name: "Radius", values: radiusOf(n) }] : [])],
    },
    ...(family.includes("exploded") || variable
      ? {
          pie: {
            ...(family.includes("exploded") ? { explode: [0, 3, n - 1] } : {}),
            ...(variable ? { variableRadius: true } : {}),
          },
        }
      : {}),
  } as ChartConfig;
};

describe("the sweep, per family", () => {
  const hadOverlap = new Set(fixture.sweep.hadOverlap);
  for (const family of Object.keys(fixture.sweep.families)) {
    it(`${family}: no name is lost where there was no overlap, the names are kept where there was, none over a wedge`, () => {
      let keptNew = 0;
      let overlapNew = 0;
      let charts = 0;
      for (const pattern of Object.keys(patterns))
        for (const [w, h] of fixture.sweep.frames)
          for (const long of ["S", "L"])
            for (const n of fixture.sweep.ns) {
              const id = `${family}|${pattern}|${w}x${h}|${long}|${n}`;
              const cfg = cfgOfId(id);
              const scene = buildChart(cfg).nodes;
              charts++;
              expect(slicesLabelledOverWedges(scene), `${id}: a name is over a wedge`).toEqual([]);
              const printed = scene.filter(
                (x) => x.kind === "text" && /^label-/.test(x.name ?? "") && (x as { text: string }).text,
              ).length;
              if (hadOverlap.has(id)) overlapNew += printed;
              else keptNew += printed;
            }
      const base = fixture.sweep.families[family];
      expect(charts).toBe(base.charts);
      // Where nothing was over a wedge the pass does not run: every name the engine printed at 5a760133 is still printed.
      expect(keptNew, `${family}: names lost from charts with no overlap`).toBeGreaterThanOrEqual(base.keptChartsOld);
      expect(keptNew).toBe(base.keptChartsNew);
      // Where one was, the names are the ones the pass hangs out and keeps, not fewer: pinned.
      expect(overlapNew, `${family}: names kept in the charts that had an overlap`).toBe(base.overlapNewNames);
    }, 60_000);
  }
});
