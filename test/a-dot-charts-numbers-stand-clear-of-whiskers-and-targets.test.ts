import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";

const score = [72, 65, 58, 81];
const cases = (["dot", "lollipop", "range"] as const).flatMap((barStyle) =>
  [false, true].flatMap((horizontal) =>
    [
      { name: "Error", values: [8, 6, 9, 5] },
      { name: "Target", values: [73, 64, 60, 82] },
      { name: "Target", values: [76, 69, 62, 85] },
    ].map((row) => [barStyle, horizontal, row] as const),
  ),
);

it.each(cases)("%s, horizontal %s: no line crosses a number (%o)", (barStyle, horizontal, row) => {
  const series = [{ name: "Score", values: score }];
  if (barStyle === "range") series.unshift({ name: "Before", values: [30, 20, 25, 40] });
  const nodes = buildChart({
    kind: "clustered",
    horizontal,
    width: 480,
    height: 300,
    data: { categories: ["North", "South", "East", "West"], series: [...series, row] },
    decorations: { segmentLabels: true, barStyle },
  }).nodes;
  const lines = nodes.flatMap((n) =>
    n.kind === "line" && /^(error-|target-)/.test(n.name ?? "")
      ? [
          {
            x: Math.min(n.x1, n.x2),
            y: Math.min(n.y1, n.y2),
            w: Math.abs(n.x2 - n.x1) || 1,
            h: Math.abs(n.y2 - n.y1) || 1,
          },
        ]
      : [],
  );
  expect(lines.length).toBeGreaterThan(0);
  const struck = nodes.flatMap((n) =>
    n.kind === "text" && /^label-/.test(n.name ?? "") && lines.some((l) => overlaps(tightBox(n), l)) ? [n.text] : [],
  );
  expect(struck).toEqual([]);
});
