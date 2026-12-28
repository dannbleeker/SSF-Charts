import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/** A name was tried at the bubble's data radius and kept off its diamond as drawn, a quarter wider: every spot lay on it, and it was dropped. */
it.each(["circle", "square", "plus", "diamond", "triangle"])(
  "a bubble drawn as a %s keeps its points' names",
  (marker) => {
    const { nodes } = buildChart({
      kind: "bubble",
      width: 480,
      height: 300,
      scatter: { markers: [marker] },
      data: {
        categories: ["Alfa", "Beta", "Gamma"],
        series: [
          { name: "X", values: [1, 5, 9] },
          { name: "Y", values: [2, 8, 4] },
          { name: "Size", values: [10, 50, 25] },
        ],
      },
    } as unknown as ChartConfig);
    const texts = nodes.flatMap((n) => (n.kind === "text" && /^label-\d+$/.test(n.name ?? "") ? [n.text] : []));
    expect(texts.sort()).toEqual(["Alfa", "Beta", "Gamma"]);
  },
);
