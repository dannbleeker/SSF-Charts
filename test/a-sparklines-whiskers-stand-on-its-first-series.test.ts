import { expect, it } from "vitest";
import { valueExtent } from "../src/core/chart";

it.each(["line", "area"] as const)("reaches from the first series of a %s sparkline, not from a total", (kind) => {
  const ext = valueExtent({
    kind,
    width: 400,
    height: 200,
    decorations: { sparkline: true },
    data: {
      categories: ["A", "B"],
      series: [
        { name: "First", values: [10, 12] },
        { name: "Second", values: [100, 110] },
        { name: "Error", values: [50, 50] },
      ],
    },
  });
  expect(ext).toMatchObject({ min: -40, max: 110 });
});
