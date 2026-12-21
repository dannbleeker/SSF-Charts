import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

/**
 * SMALL MULTIPLES GO OVER `labelOffsets` ONCE, NOT ONCE A PANEL.
 *
 * `buildMultiples` spreads the config into every panel and `buildChart` normalises each panel, which dropped the
 * nudges with a non-finite delta from the whole object again, and `endPassContext` built a set of every name in
 * it again: 64 panels of 200,000 entries took 72 s, and 256 of 300,000 did not finish. The work is counted in
 * the entries the two walks visit (`Object.entries` in the clean, `Object.keys` in the set), which does not
 * depend on the machine.
 */
const ENTRIES = 3000;

function offsets(n: number): Record<string, { dx: number; dy: number }> {
  const o: Record<string, { dx: number; dy: number }> = {};
  for (let i = 0; i < n; i++) o[`label-${i}-0`] = { dx: 1, dy: 1 };
  return o;
}

function multiples(panels: number, labelOffsets: ChartConfig["labelOffsets"]): ChartConfig {
  const base = sampleConfig("clustered");
  return {
    ...base,
    multiples: { columns: 8 },
    labelOffsets,
    data: {
      categories: ["a", "b", "c", "d"],
      series: Array.from({ length: panels }, (_, k) => ({ name: "s" + k, values: [1 + k, 2, 3, 4] })),
    },
  } as ChartConfig;
}

/** The entries every walk over a large object visits while `run` goes. */
function entriesVisited(run: () => void): number {
  let visited = 0;
  const count = (list: unknown[]) => {
    if (list.length >= ENTRIES / 2) visited += list.length;
    return list;
  };
  const entries = Object.entries;
  const keys = Object.keys;
  vi.spyOn(Object, "entries").mockImplementation(((o: object) => count(entries(o))) as typeof Object.entries);
  vi.spyOn(Object, "keys").mockImplementation(((o: object) => count(keys(o))) as typeof Object.keys);
  try {
    run();
  } finally {
    vi.restoreAllMocks();
  }
  return visited;
}

afterEach(() => vi.restoreAllMocks());

describe("small multiples clean and index the label nudges once", () => {
  it("visits about as many entries as there are, not as many as panels times entries", () => {
    const visited = entriesVisited(() => buildChart(multiples(16, offsets(ENTRIES))));
    // Once to drop the bad deltas and once to list the names; 16 panels used to make that 33 times.
    expect(visited).toBeLessThanOrEqual(3 * ENTRIES);
    expect(visited).toBeGreaterThanOrEqual(ENTRIES);
  });

  it("does not grow with the number of panels", () => {
    const few = entriesVisited(() => buildChart(multiples(4, offsets(ENTRIES))));
    const many = entriesVisited(() => buildChart(multiples(32, offsets(ENTRIES))));
    expect(many).toBe(few);
  });

  it("still drops a nudge with a non-finite delta from every panel", () => {
    const o = offsets(10);
    o["label-0-0"] = { dx: NaN, dy: 1 };
    const scene = buildChart(multiples(4, o));
    for (const n of scene.nodes)
      if (n.kind === "text") expect(Number.isFinite(n.x) && Number.isFinite(n.y), n.name).toBe(true);
  });

  it("nudges the labels named in every panel", () => {
    const base = buildChart(multiples(4, undefined));
    const moved = buildChart(multiples(4, { "label-0-0": { dx: 7, dy: 0 } }));
    const at = (s: typeof base) =>
      s.nodes.filter((n) => n.name?.endsWith("label-0-0")).map((n) => (n as { x: number }).x);
    expect(at(base).length).toBeGreaterThan(0);
    expect(at(moved)).not.toEqual(at(base));
  });
});
