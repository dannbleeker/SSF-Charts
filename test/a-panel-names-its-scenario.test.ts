/** A small-multiples panel is named as a legend names its series, scenario and all. */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

describe("the title of a panel", () => {
  it("carries the series' scenario", () => {
    const { nodes } = buildChart({
      kind: "clustered",
      width: 480,
      height: 300,
      multiples: {},
      data: {
        categories: ["a", "b"],
        series: [
          { name: "Sales", scenario: "PY", values: [1, 2] },
          { name: "Sales", scenario: "PL", values: [2, 3] },
        ],
      },
    });
    const texts = nodes.flatMap((n) => (n.kind === "text" ? [n.text] : []));
    expect(texts).toContain("Sales (PY)");
    expect(texts).toContain("Sales (PL)");
  });
});
