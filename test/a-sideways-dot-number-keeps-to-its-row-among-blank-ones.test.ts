import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

it("moves no dot number past half a row where other categories are blank", () => {
  const nodes = buildChart({
    kind: "clustered",
    horizontal: true,
    width: 420,
    height: 130,
    data: {
      categories: ["C0", "C1", "C2", "C3", "C4", "C5"],
      series: [50, 52, 54].map((v, i) => ({ name: `S${i}`, values: [v, null, v, null, v, null] })),
    },
    decorations: { barStyle: "range", segmentLabels: true },
  }).nodes;
  const rows = nodes.flatMap((n) => (n.kind === "text" && /^category-/.test(n.name ?? "") ? [n.y + n.h / 2] : []));
  const half = (rows[1] - rows[0]) / 2;
  const dots = new Map(
    nodes.flatMap((n) => (n.kind === "ellipse" ? [[n.name?.replace(/^\D+-/, ""), n.cy] as const] : [])),
  );
  expect(rows).toHaveLength(6);
  for (const n of nodes) {
    const [, key] = /^label-(\d+-\d+)$/.exec(n.name ?? "") ?? [];
    if (n.kind !== "text" || !key) continue;
    expect(Math.abs(n.y + n.h / 2 - dots.get(key)!)).toBeLessThanOrEqual(half);
  }
});
