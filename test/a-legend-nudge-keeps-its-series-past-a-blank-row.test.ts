/** A legend key was named by its place among the rows with numbers: typing into a blank row moved a nudge to another series. */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig, ChartKind } from "../src/core/types";

const cfg = (kind: ChartKind, middle: (number | null)[]): ChartConfig => ({
  kind,
  width: 480,
  height: 320,
  horizontal: kind !== "radar",
  data: {
    categories: ["A", "B"],
    series: [
      { name: "One", values: [1, 2] },
      { name: "Two", values: middle },
      { name: "Three", values: [3, 4] },
      ...(kind === "combo" ? [{ name: "Line", type: "line" as const, values: [2, 3] }] : []),
    ],
  },
});
const keys = (c: ChartConfig) =>
  Object.fromEntries(
    buildChart(c).nodes.flatMap((n) =>
      n.kind === "text" && /^legend-\d+$/.test(n.name ?? "") ? [[n.text, n.name]] : [],
    ),
  );

describe("a legend key past a blank row", () => {
  it.each<ChartKind>(["stacked", "clustered", "stacked100", "waterfall", "mekko", "combo", "radar"])(
    "keeps its name when the row is filled (%s)",
    (kind) => {
      const blank = keys(cfg(kind, [null, null]));
      const filled = keys(cfg(kind, [5, 6]));
      expect(blank.Three).toBeDefined();
      expect(blank.Three).toBe(filled.Three);
      expect(blank.Line).toBe(filled.Line);
    },
  );
});
