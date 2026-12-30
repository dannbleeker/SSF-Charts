import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

it.each(["North\nAmerica", "North\nand South\nAmerica"])("keeps %j clear of its neighbours on a low chart", (tall) => {
  const categories = Array.from({ length: 12 }, (_, i) => (i === 5 || i === 6 ? tall : `Region ${i}`));
  for (const height of [120, 150, 170, 200, 240]) {
    const names = buildChart({
      kind: "clustered",
      horizontal: true,
      width: 480,
      height,
      data: { categories, series: [{ name: "A", values: categories.map((_, i) => 10 + i) }] },
    }).nodes.flatMap((n) =>
      n.kind === "text" && n.name?.startsWith("category-")
        ? [{ mid: n.y + n.h / 2, ink: n.fontSize * n.text.split("\n").length }]
        : [],
    );
    for (const [i, a] of names.slice(1).entries())
      expect(a.mid - names[i].mid, `${height}`).toBeGreaterThanOrEqual((a.ink + names[i].ink) / 2);
  }
});
