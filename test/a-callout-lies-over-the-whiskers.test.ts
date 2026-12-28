import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/** Error bars and target ticks were drawn after the callouts, so a neighbour's whisker ran through the bubble's sentence. */
const data = {
  categories: ["North", "South", "East", "West"],
  series: [
    { name: "Product", values: [40, 52, 31, 47] },
    { name: "Services", values: [18, 22, 27, 25] },
  ],
};
const kinds = ["stacked", "clustered", "line", "area", "waterfall"] as const;
const rows = [
  { name: "Error", values: [3, 3, 3, 3] },
  { name: "Target", values: [60, 70, 65, 70] },
];

it.each(kinds.flatMap((kind) => rows.map((row) => [kind, row] as const)))("%s with %o", (kind, row) => {
  const cfg: ChartConfig = {
    kind,
    width: 480,
    height: 540,
    data: { ...data, series: [...data.series, row] },
    decorations: { callouts: [{ category: 0, text: "Launch of the new range" }] },
  };
  const names = buildChart(cfg).nodes.map((n) => n.name ?? "");
  const box = names.indexOf("callout-box-0");
  expect(box).toBeGreaterThan(-1);
  expect(names.slice(box).filter((n) => /^(error|target)-/.test(n))).toEqual([]);
});

it.each([
  [400, 540],
  [640, 400],
  [900, 300],
])("the bubble steps off a target tick where there is room, %i x %i", (width, height) => {
  for (const kind of ["stacked", "clustered"] as const)
    for (const category of [0, 1, 2, 3]) {
      const { nodes } = buildChart({
        kind,
        width,
        height,
        data: { ...data, series: [...data.series, rows[1]] },
        decorations: { totals: true, callouts: [{ category, text: "Weak" }] },
      });
      const box = nodes.find((n) => n.name === "callout-box-0");
      if (box?.kind !== "rect") throw new Error("no bubble");
      const hidden = nodes.filter(
        (n) =>
          n.kind === "line" &&
          /^target-/.test(n.name ?? "") &&
          n.y1 > box.y &&
          n.y1 < box.y + box.h &&
          Math.min(n.x2, box.x + box.w) - Math.max(n.x1, box.x) > 0,
      );
      expect(hidden, `${kind} ${category}`).toEqual([]);
    }
});
