import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { openingTotal, waterfallChain } from "../src/core/layout/waterfall";
import type { ChartConfig } from "../src/core/types";

const cfg = (waterfall: object, values: (number | null)[]) =>
  ({
    kind: "waterfall",
    width: 480,
    height: 300,
    waterfall,
    data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
  }) as unknown as ChartConfig;

it.each([-1, 0.5, 0, 2, 7])("a detail group of %s, which is no column before its member, decomposes nothing", (of) => {
  const c = cfg({ totalIndices: [0], detailGroups: [{ of, indices: [0] }] }, [40, 10, -5]);
  expect(openingTotal(c)).toBe(0);
  expect(waterfallChain(c).map((b) => b.level)).toEqual([40, 50, 45]);
});

it("no connector is drawn before the first bar", () => {
  const names = buildChart(cfg({ totalIndices: [1, 3], spacerIndices: [0] }, [null, 100, 50, 0])).nodes.map(
    (n) => n.name,
  );
  expect(names).not.toContain("connector-0");
  expect(names).toContain("connector-1");
});
