import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";

it.each(["dot", "lollipop", "range"] as const)("%s: no number sits on the baseline", (barStyle) => {
  const series = [{ name: "A", values: [-4, 0, -5, 2] }];
  if (barStyle === "range") series.push({ name: "B", values: [3, 6, 4, 8] });
  const nodes = buildChart({
    kind: "clustered",
    width: 320,
    height: 400,
    data: { categories: ["N", "S", "E", "W"], series },
    decorations: { segmentLabels: true, barStyle },
  }).nodes;
  const base = nodes.find((n) => n.name === "baseline");
  if (base?.kind !== "line") throw new Error("no baseline");
  const rule = { x: Math.min(base.x1, base.x2), y: base.y1 - 0.5, w: Math.abs(base.x2 - base.x1), h: 1 };
  const struck = nodes.flatMap((n) =>
    n.kind === "text" && /^label-/.test(n.name ?? "") && overlaps(tightBox(n), rule) ? [n.text] : [],
  );
  expect(struck).toEqual([]);
});
