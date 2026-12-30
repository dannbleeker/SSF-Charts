import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox, overlaps } from "../src/core/collide";

const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

it.each([480, 300])("writes every variance number whole and apart at %i wide", (width) => {
  const plan = months.map(() => 5_000_000);
  const actual = plan.map((p, i) => p + (i % 2 ? -1 : 1) * (1_250_000 + i * 1000));
  const nodes = buildChart({
    kind: "clustered",
    width,
    height: 300,
    data: {
      categories: months,
      series: [
        { name: "Plan", values: plan },
        { name: "Actual", values: actual },
      ],
    },
    decorations: { variance: { actual: 1, reference: 0 } },
  }).nodes;
  const bars = nodes.filter((n) => n.name?.startsWith("variance-bar-"));
  const numbers = nodes.flatMap((n) => (n.kind === "text" && n.name?.startsWith("variance-label-") ? [n] : []));
  // All together or none: never some of them.
  if (numbers.length) expect(numbers).toHaveLength(bars.length);
  for (const n of numbers) expect(n.text).not.toContain("…");
  const boxes = numbers.map(tightBox);
  for (const [i, a] of boxes.entries()) for (const b of boxes.slice(i + 1)) expect(overlaps(a, b)).toBe(false);
});
