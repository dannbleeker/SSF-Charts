import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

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
