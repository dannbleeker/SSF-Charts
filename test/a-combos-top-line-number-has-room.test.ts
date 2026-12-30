import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

/** A combo stretched its axis to make room for the top number, and could not on a log, set or waterfall axis. */
describe("the number on a combo line's highest point", () => {
  const base = (line: number[], extra: Partial<ChartConfig>, fontSize: number): ChartConfig => ({
    kind: "combo",
    width: 480,
    height: 300,
    style: { fontSize },
    decorations: { segmentLabels: true },
    data: {
      categories: ["a", "b", "c"],
      series: [
        { name: "Col", values: [10, 20, 30] },
        { name: "Line", type: "line", values: line },
      ],
    },
    ...extra,
  });
  const cases: [string, number[], Partial<ChartConfig>, string][] = [
    ["a logarithmic axis", [100, 10000, 900], { logScale: true, combo: { columns: "clustered" } }, "10,000"],
    ["a set maximum", [60, 100, 80], { scale: { max: 100 } }, "100"],
    ["a waterfall", [60, 100, 80], { combo: { columns: "waterfall" } }, "100"],
  ];
  it.each(cases.flatMap((c) => [6, 8, 10, 14].map((fs) => [...c, fs] as const)))(
    "is drawn at full size on %s",
    (_name, line, extra, text, fs) => {
      const label = buildChart(base(line, extra, fs)).nodes.find(
        (n): n is TextNode => n.kind === "text" && /^combo-label-/.test(n.name ?? "") && n.text === text,
      );
      expect(label?.fontSize).toBe(fs);
      expect(label!.y).toBeGreaterThanOrEqual(-0.01);
    },
  );
});
