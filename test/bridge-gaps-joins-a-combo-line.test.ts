import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import { lineMeetsBox } from "../src/core/layout/line-labels";

const segments = (bridgeGaps: boolean, horizontal: boolean) =>
  buildChart({
    kind: "combo",
    width: 480,
    height: 300,
    horizontal,
    data: {
      categories: ["a", "b", "c", "d"],
      series: [
        { name: "bars", values: [5, 6, 7, 8] },
        { name: "line", type: "line", values: [3, null, 4, 6] },
      ],
    },
    decorations: { bridgeGaps },
  })
    .nodes.map((n) => n.name)
    .filter((n) => n?.startsWith("combo-line-"));

it.each([false, true])("horizontal %s: Bridge gaps joins a combo line across a missing value", (horizontal) => {
  expect(segments(false, horizontal)).toEqual(["combo-line-0-3"]);
  expect(segments(true, horizontal)).toEqual(["combo-line-0-2", "combo-line-0-3"]);
});

it("a column's number steps off a stretch that bridges over its column", () => {
  const { nodes } = buildChart({
    kind: "combo",
    width: 480,
    height: 300,
    data: {
      categories: ["A", "B", "C", "D", "E"],
      series: [
        { name: "Rev", values: [50, 50, 50, 50, 50] },
        { name: "Line", type: "line", values: [null, 35, null, null, 5] },
      ],
    },
    decorations: { segmentLabels: true, bridgeGaps: true },
  });
  const lines = nodes.flatMap((n) => (n.kind === "line" && n.name?.startsWith("combo-line-") ? [n] : []));
  expect(lines).toHaveLength(1);
  const struck = nodes.flatMap((n) =>
    n.kind === "text" && n.name?.startsWith("label-") && lineMeetsBox(lines[0], tightBox(n)) ? [n.name] : [],
  );
  expect(struck).toEqual([]);
});
