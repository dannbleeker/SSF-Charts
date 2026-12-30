import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

const spark = (kind: "line" | "area", values: (number | null)[]) =>
  buildChart({
    kind,
    width: 160,
    height: 40,
    data: { categories: values.map((_, i) => `${i}`), series: [{ name: "s", values }] },
    decorations: { sparkline: true },
  }).nodes;

it.each(["line", "area"] as const)("%s: nothing is drawn across a missing value", (kind) => {
  const nodes = spark(kind, [10, 20, null, null, 8, 30]);
  expect(nodes.filter((n) => n.kind === "line")).toHaveLength(2);
  expect(nodes.filter((n) => n.name?.startsWith("spark-fill-0-1-"))).toHaveLength(0);
});

it("a value with a gap on both sides is a dot, beside other series too", () => {
  const nodes = buildChart({
    kind: "line",
    width: 160,
    height: 40,
    data: {
      categories: ["a", "b", "c", "d", "e"],
      series: [
        { name: "s", values: [1, null, 5, null, 2] },
        { name: "t", values: [2, 3, 4, 5, 6] },
      ],
    },
    decorations: { sparkline: true },
  }).nodes;
  const dots = nodes.filter((n) => n.kind === "ellipse").map((n) => n.name);
  expect(dots).toEqual(["spark-lone-0-0", "spark-lone-0-2", "spark-last-0"]);
});

it("a dot for the first value stays on the chart", () => {
  const nodes = buildChart({
    kind: "area",
    width: 480,
    height: 300,
    data: {
      categories: ["a", "b", "c"],
      series: [
        { name: "s", values: [60, 12, 35] },
        { name: "t", values: [35, null, 60] },
      ],
    },
    decorations: { sparkline: true },
  }).nodes;
  const off = nodes.flatMap((n) => (n.kind === "ellipse" && n.cx - n.rx < 0 ? [n.name] : []));
  expect(off).toEqual([]);
});
