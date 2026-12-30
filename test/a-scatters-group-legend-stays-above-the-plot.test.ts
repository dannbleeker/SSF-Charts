import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

const categories = Array.from({ length: 24 }, (_, i) => "P" + i);
const data = {
  categories,
  series: [
    { name: "X", values: categories.map((_, i) => (i * 3) % 37) },
    { name: "Y", values: categories.map((_, i) => (i * 7) % 41) },
    { name: "Group", values: categories.map((_, i) => 1 + (i % 8)) },
  ],
};

describe("a scatter with marginals on the right", () => {
  it.each(["y", "both"] as const)("keeps its group legend above the plot (%s)", (marginals) => {
    for (let width = 300; width <= 640; width += 2) {
      const { nodes } = buildChart({
        kind: "scatter",
        width,
        height: 300,
        title: "T",
        data,
        decorations: { marginals },
      });
      const chips = nodes.filter((n) => n.kind === "rect" && /^legend-chip-/.test(n.name ?? ""));
      const lines = nodes.filter((n) => n.kind === "line" && /^gridline/.test(n.name ?? ""));
      if (!chips.length) continue;
      const top = Math.min(...lines.map((l) => (l.kind === "line" ? Math.min(l.y1, l.y2) : Infinity)));
      for (const c of chips) if (c.kind === "rect") expect(c.y + c.h, `${width}`).toBeLessThanOrEqual(top + 1);
    }
  });
});
