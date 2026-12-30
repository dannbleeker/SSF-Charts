import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";

const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug"];

it.each(["dot", "lollipop", "range"] as const)(
  "%s: a sideways total struck by a Target tick covers no number",
  (bar) => {
    for (const target of [93, 95, 96]) {
      const { nodes } = buildChart({
        kind: "clustered",
        width: 480,
        height: 300,
        horizontal: true,
        data: {
          categories: months,
          series: [
            { name: "Plan", values: months.map(() => 92) },
            { name: "Actual", values: months.map(() => 17) },
            { name: "Target", values: months.map(() => target) },
          ],
        },
        decorations: { barStyle: bar, totals: true, categoryAxis: true },
      });
      const numbers = nodes.flatMap((n) =>
        n.kind === "text" && /^(total|label)-/.test(n.name ?? "") ? [{ name: n.name, box: tightBox(n) }] : [],
      );
      const covered = numbers.flatMap((a, i) =>
        numbers
          .slice(i + 1)
          .filter(
            ({ box: b }) =>
              a.box.x < b.x + b.w && b.x < a.box.x + a.box.w && a.box.y < b.y + b.h && b.y < a.box.y + a.box.h,
          )
          .map((b) => `${a.name} on ${b.name}`),
      );
      expect(covered).toEqual([]);
    }
  },
);
