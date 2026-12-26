import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { PolygonNode } from "../src/core/scene";

const radar = (values: (number | null)[]) =>
  buildChart({
    kind: "radar",
    width: 480,
    height: 320,
    scale: { min: 0, max: 5 },
    data: {
      categories: ["A", "B", "C", "D", "E"],
      series: [
        { name: "S", values },
        { name: "T", values: [1, 1, 1, 1, 1] },
      ],
    },
  }).nodes;
const outline = (nodes: ReturnType<typeof radar>) =>
  nodes.find((n): n is PolygonNode => n.kind === "polygon" && n.name === "series-0");

/** A blank cell was drawn in to the centre of the web, which is where the least value stands. */
it("a blank spoke has no point: the outline goes past it", () => {
  const whole = outline(radar([3, 1, 4, 2, 5]))!.points;
  const gap = outline(radar([3, null, 4, 2, 5]))!.points;
  expect(gap).toEqual([whole[0], whole[2], whole[3], whole[4]]);
});

it("a series with no value draws no outline, and one with a single value only its marker", () => {
  expect(outline(radar([null, null, null, null, null]))).toBeUndefined();
  const one = radar([null, null, 4, null, null]);
  expect(outline(one)).toBeUndefined();
  expect(one.filter((n) => n.name?.startsWith("marker-0-")).map((n) => n.name)).toEqual(["marker-0-2"]);
});

it("CONTROL: a measured zero keeps its point at the centre", () => {
  expect(outline(radar([3, 0, 4, 2, 5]))!.points).toHaveLength(5);
});

it("the band of the peers passes a spoke none of them has a value on", () => {
  const nodes = buildChart({
    kind: "radar",
    width: 480,
    height: 300,
    decorations: { radarBand: true },
    data: {
      categories: ["A", "B", "C", "D", "E"],
      series: [
        { name: "P1", values: [3, null, 4, 2, 5] },
        { name: "P2", values: [2, null, 3, 3, 4] },
        { name: "Us", values: [4, 3, 2, 3, 3] },
      ],
    },
  } as never).nodes;
  const band = (name: string) => nodes.find((n) => n.name === name && n.kind === "polygon") as { points: unknown[] };
  expect(band("band-max").points).toHaveLength(4);
  expect(band("band-min").points).toHaveLength(4);
});

it("between only two measured spokes the band is drawn once", () => {
  const nodes = buildChart({
    kind: "radar",
    width: 480,
    height: 300,
    decorations: { radarBand: true },
    data: {
      categories: ["A", "B", "C", "D", "E"],
      series: [
        { name: "P1", values: [3, 4, null, null, null] },
        { name: "P2", values: [2, 5, null, null, null] },
        { name: "Us", values: [4, 3, 2, 3, 3] },
      ],
    },
  } as never).nodes;
  expect(nodes.filter((n) => /^band-\d+$/.test(n.name ?? ""))).toHaveLength(1);
});
