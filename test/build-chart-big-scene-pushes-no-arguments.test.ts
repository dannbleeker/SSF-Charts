import { describe, expect, it } from "vitest";
import { pushAll } from "../src/core/agg";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind } from "../src/core/types";

/**
 * A SCENE BIGGER THAN V8'S ARGUMENT LIST MUST BUILD, NOT THROW.
 *
 * `nodes.push(...connectorNodes(...))` passes one call ARGUMENT per node, and V8
 * refuses a call past ~1.2x10^5 arguments with `RangeError: Maximum call stack
 * size exceeded`. A stacked, 100% or combo column chart with connectors draws
 * one line per series per pair of columns, so the largest legal grid (4096
 * categories x 256 series) handed 10^6 of them to one `push` and `buildChart`
 * threw instead of returning a big scene.
 *
 * `buildStoredScene` never showed it: its node budget stops the build long
 * before the list is that long. But `buildChart` is also the public API
 * (`src/index.ts`), and any caller that installs no budget got the crash. There
 * were ~80 such spreads (`push(...)`, `Math.max(...)`, `Math.min(...)`) over
 * arrays that scale with the data; all of them now go through `pushAll` /
 * `maxOf` / `minOf`, and `no-spread-into-a-call.test.ts` keeps it so.
 *
 * The grid below is 4096 x 40, not the 4096 x 256 maximum: the connectors alone
 * are ~1.6x10^5 lines, past the limit, at a sixth of the cost.
 */

/** V8's limit on call arguments is about this; a list longer than it is what overflowed. */
const ARGUMENT_LIMIT = 125_000;

function grid(kind: ChartKind, C: number, S: number, decorations: Record<string, unknown>): ChartConfig {
  const base = sampleConfig(kind);
  const categories = Array.from({ length: C }, (_, i) => "c" + i);
  const series = Array.from({ length: S }, (_, k) => ({
    name: "s" + k,
    values: categories.map((_, i) => ((i * 7 + k * 13) % 100) + 0.5),
  }));
  return {
    ...base,
    decorations: { ...base.decorations, ...decorations },
    data: { ...base.data, categories, series },
  } as ChartConfig;
}

describe("pushAll", () => {
  it("appends in order, like the spread", () => {
    const a = [1, 2];
    pushAll(a, [3, 4, 5]);
    expect(a).toEqual([1, 2, 3, 4, 5]);
    pushAll(a, []);
    expect(a).toEqual([1, 2, 3, 4, 5]);
  });

  it("appends a copy when an array is pushed onto itself, rather than looping forever", () => {
    const a = [1, 2, 3];
    pushAll(a, a);
    expect(a).toEqual([1, 2, 3, 1, 2, 3]);
  });

  it("appends a hole as undefined, as the spread did", () => {
    const a: (number | undefined)[] = [];
    // eslint-disable-next-line no-sparse-arrays
    pushAll(a, [1, , 3]);
    expect(a).toHaveLength(3);
    expect(1 in a).toBe(true);
  });

  it("takes a list far past the argument limit", () => {
    const big = Array.from({ length: 600_000 }, (_, i) => i);
    const a: number[] = [];
    expect(() => a.push(...big), "the premise: the spread really does overflow").toThrow(RangeError);
    expect(() => pushAll(a, big)).not.toThrow();
    expect(a).toHaveLength(600_000);
    expect(a[599_999]).toBe(599_999);
  });
});

describe("a scene longer than V8's argument list is built, not refused with a RangeError", () => {
  for (const kind of ["stacked", "stacked100", "combo"] as const) {
    it(`${kind} with connectors, 4096 x 40`, () => {
      const cfg = grid(kind, 4096, 40, { connectors: true });
      // No node budget is installed, as for any plain `buildChart` caller.
      let scene: ReturnType<typeof buildChart> | undefined;
      let thrown: unknown;
      try {
        scene = buildChart(cfg);
      } catch (e) {
        thrown = e;
      }
      expect(String(thrown ?? "built"), "buildChart threw instead of returning the big scene").toBe("built");
      expect(
        scene!.nodes.length,
        "the grid must be big enough to have overflowed the argument list, or this proves nothing",
      ).toBeGreaterThan(ARGUMENT_LIMIT);
    });
  }
});
