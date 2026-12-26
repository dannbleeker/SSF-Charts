import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { sceneToSvg } from "../src/render/svg";

/** The suffix is printed on every number: 700 line breaks of it made a small shared config a picture of 110 MB. */
it("a suffix of thousands of characters does not multiply over every label", () => {
  const values = Array.from({ length: 128 }, (_, i) => i + 1);
  const chart = (suffix: string) =>
    sceneToSvg(
      buildChart({
        ...sampleConfig("line"),
        data: {
          categories: values.map(String),
          series: Array.from({ length: 8 }, (_, s) => ({ name: `S${s}`, values })),
        },
        numberFormat: { decimals: 0, suffix },
        decorations: { segmentLabels: true },
      }),
    ).length;
  expect(chart("ab\n".repeat(700))).toBeLessThan(6_000_000);
  expect(chart(" million euro"), "CONTROL: an ordinary suffix is printed whole").toBeGreaterThan(100_000);
});
