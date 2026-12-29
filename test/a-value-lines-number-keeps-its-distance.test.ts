import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { inkOf } from "./helpers/label-ink";
import type { TextNode } from "../src/core/scene";

/** "Ø 113" stood 1.5 pt from the "90" beside it and read "Ø 11390". There was room further along the line. */
it("a value line's number does not run into the label beside it", () => {
  const { nodes } = buildChart({
    kind: "line",
    width: 560,
    height: 340,
    multiples: {},
    decorations: { segmentLabels: true, valueLine: { mode: "mean" } },
    data: {
      categories: ["Q1", "Q2", "Q3", "Q4"],
      series: [
        { name: "Denmark", values: [900, 950, 1000, 1100] },
        { name: "Norway", values: [300, 280, 260, 320] },
        { name: "Sweden", values: [500, 520, 610, 640] },
        { name: "Finland", values: [90, 120, 100, 140] },
      ],
    },
  });
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
  const means = texts.filter((n) => /value-line-label/.test(n.name ?? ""));
  expect(means.length, "set-up").toBe(4);
  for (const mean of means)
    for (const other of texts) {
      const [a, b] = [inkOf(mean), inkOf(other)];
      if (other === mean || a.y0 >= b.y1 || b.y0 >= a.y1) continue;
      expect(Math.max(b.x0 - a.x1, a.x0 - b.x1), `${mean.text} and ${other.text}`).toBeGreaterThan(4);
    }
});
