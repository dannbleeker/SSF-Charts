import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const days = ["2024-03-01", "2024-03-02", "2024-03-03", "2024-03-04", "2024-03-05", "2024-09-01", "2024-12-01"];

it("names at least one day of a tight cluster on a sideways date-spaced line, without names on each other", () => {
  const cfg: ChartConfig = {
    kind: "line",
    horizontal: true,
    width: 480,
    height: 300,
    data: { categories: days, series: [{ name: "Sales", values: [1, 2, 3, 4, 5, 6, 7] }] },
  };
  const names = buildChart(cfg).nodes.flatMap((n) => {
    const [, i] = /^category-(\d+)$/.exec(n.name ?? "") ?? [];
    return n.kind === "text" && i !== undefined ? [{ i: +i, top: n.y, bottom: n.y + n.h }] : [];
  });
  expect(names.filter((n) => n.i < 5).length).toBeGreaterThan(0);
  names.sort((a, b) => a.top - b.top);
  for (let i = 1; i < names.length; i++) expect(names[i].top).toBeGreaterThanOrEqual(names[i - 1].bottom - 0.01);
});
