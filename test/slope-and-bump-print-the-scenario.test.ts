import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

describe("two series of one name", () => {
  it.each(["slope", "bump"] as const)("are told apart by their scenario on a %s chart", (variant) => {
    const scene = buildChart({
      kind: "line",
      width: 480,
      height: 300,
      data: {
        categories: ["a", "b"],
        series: [
          { name: "Revenue", scenario: "AC", values: [1, 2] },
          { name: "Revenue", scenario: "PL", values: [3, 4] },
        ],
      },
      decorations: { [variant]: true, seriesLabels: true },
    } as ChartConfig);
    const texts = scene.nodes.flatMap((n) => (n.kind === "text" ? [n.text] : [])).join("\n");
    expect(texts).toContain("(AC)");
    expect(texts).toContain("(PL)");
  });
});
