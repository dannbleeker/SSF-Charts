import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { contrastRatio } from "../src/core/color";
import type { ChartConfig } from "../src/core/types";

const data = {
  categories: ["A", "B", "C"],
  series: [
    { name: "X", values: [1, 2, 3] },
    { name: "Y", values: [1, 2, 3] },
    { name: "Color", values: [5, 20, 34] },
  ],
};

/** The lowest values were drawn in a tint with a contrast of 1.1 to the white slide: the names stood there with no dot. */
it("the lowest value of a colour scale is a dot that can be seen", () => {
  const { nodes } = buildChart({
    kind: "scatter",
    width: 480,
    height: 300,
    data,
  } as ChartConfig);
  const fills = nodes.flatMap((n) => (n.kind === "ellipse" && n.fill ? [n.fill] : []));
  expect(new Set(fills).size).toBe(3);
  for (const fill of fills) expect(contrastRatio(fill, "#ffffff")).toBeGreaterThan(1.5);
});

it("the numbers under the colour bar end over the plot's top edge", () => {
  const { nodes } = buildChart({ kind: "scatter", width: 480, height: 300, data } as ChartConfig);
  const top = Math.min(
    ...nodes.flatMap((n) => (n.kind === "line" && /^y-axis-line$/.test(n.name ?? "") ? [n.y1, n.y2] : [])),
  );
  expect(Number.isFinite(top)).toBe(true);
  for (const n of nodes)
    if (n.kind === "text" && /^color-legend-m/.test(n.name ?? ""))
      expect(n.y + n.h / 2 + n.fontSize / 2).toBeLessThan(top);
});

it("a band's name can be read on the band's own colour", () => {
  const { nodes } = buildChart({
    kind: "scatter",
    width: 480,
    height: 300,
    data,
    style: { background: "#101820", text: "#ffffff", mutedText: "#c8c8c8" },
    decorations: { bands: [{ axis: "y", from: 1, to: 2, label: "Goal", color: "#f2f1ec" }] },
  } as never);
  const name = nodes.find((n) => n.name === "band-label-0");
  expect(name?.kind === "text" && contrastRatio(name.color, "#f2f1ec")).toBeGreaterThan(3);
});
