import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

type Line = { name?: string; x1: number; y1: number; x2: number; y2: number };

/** Each layout publishes the value its whiskers stand on, and a kind that rotates has two layouts to agree. */
it("the top of an error bar is at the drawn value plus the error, upright and sideways", () => {
  const values = [
    [5, 8, null],
    [3, 2, 4],
  ];
  const stackTop = [8, 10, 4];
  const base = { stacked: stackTop, area: stackTop, clustered: [5, 8, 4], line: [5, 8, null] };
  for (const [kind, at] of Object.entries(base))
    for (const horizontal of [false, true]) {
      const said = `${kind} ${horizontal ? "sideways" : "upright"}`;
      const nodes = buildChart({
        kind,
        horizontal,
        width: 480,
        height: 300,
        data: {
          categories: ["a", "b", "c"],
          series: [
            { name: "A", values: values[0] },
            { name: "B", values: values[1] },
            { name: "Error", values: [1, 1, 1] },
            { name: "Target", values: at.map((v) => (v ?? 0) + 1) },
          ],
        },
      } as unknown as ChartConfig).nodes as unknown as Line[];
      at.forEach((v, c) => {
        const cap = nodes.find((n) => n.name === `error-cap-hi-${c}`);
        // A line's error belongs to its first series, so a blank there has none.
        if (v == null) return expect(cap, `${said} ${c}`).toBeUndefined();
        const target = nodes.find((n) => n.name === `target-${c}`)!;
        expect(horizontal ? cap!.x1 : cap!.y1, `${said} ${c}`).toBeCloseTo(horizontal ? target.x1 : target.y1, 3);
      });
    }
});
