import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

it("the sliver of a stage at zero is not covered by the block of what was lost", () => {
  const { nodes } = buildChart({
    kind: "cascade",
    width: 480,
    height: 300,
    data: { categories: ["All", "None"], series: [{ name: "S", values: [100, 0] }] },
  } as unknown as ChartConfig);
  const rect = (name: string) => {
    const n = nodes.find((x) => x.name === name);
    if (n?.kind !== "rect") throw new Error(name);
    return n;
  };
  const [all, none, lost] = ["stage-0", "stage-1", "drop-1"].map(rect);
  expect(lost.y).toBeCloseTo(none.y + none.h, 6);
  expect(lost.y + lost.h).toBeCloseTo(all.y + all.h, 6);
});

/** Turning the numbers off took the stage's name with them on a bar too low for three lines. */
it.each([true, false])("a low bar names its stage with segmentLabels %s", (segmentLabels) => {
  const { nodes } = buildChart({
    kind: "cascade",
    width: 480,
    height: 300,
    title: "t",
    decorations: { segmentLabels, categoryAxis: true },
    data: {
      categories: ["Total | | G", "Mid | Drop | G", "Last | Drop2 | G"],
      series: [{ name: "S", values: [1000, 500, 90] }],
    },
  } as unknown as ChartConfig);
  const texts = nodes.flatMap((n) => (n.kind === "text" ? [n.text] : []));
  expect(texts.some((x) => /^Last/.test(x))).toBe(true);
});
