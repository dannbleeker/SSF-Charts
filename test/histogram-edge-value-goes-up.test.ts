import { expect, it } from "vitest";
import { histogramBins } from "../src/core/format";

/** `histogramBins` promises that a value on an edge counts to the upper bin; floating point put 1.4 a hair under its own. */
it("a value on a bin's edge counts to the bin above it, whatever the decimals", () => {
  expect(histogramBins([0.7, 1.4, 1.4, 1.4, 1.5, 1.6], 0.6, 1.6, 5)).toEqual([1, 0, 0, 0, 5]);
  const wrong: string[] = [];
  for (const lo of [-3, -0.3, 0, 0.1, 0.6, 2.2, 10])
    for (const step of [0.1, 0.2, 0.25, 0.5, 1, 20])
      for (let edge = 1; edge < 8; edge++) {
        const v = Number((lo + edge * step).toFixed(6));
        const bins = histogramBins([v], lo, Number((lo + 8 * step).toFixed(6)), 8);
        if (bins[edge] !== 1) wrong.push(`${v} from ${lo} by ${step}`);
      }
  expect(wrong).toEqual([]);
});

it("CONTROL: a value under the edge stays below it", () => {
  expect(histogramBins([1.3999], 0.6, 1.6, 5)).toEqual([0, 0, 0, 1, 0]);
});
