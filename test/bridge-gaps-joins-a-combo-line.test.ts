import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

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
