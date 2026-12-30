import { describe, expect, it } from "vitest";
import { valueExtent } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const chart = (decorations: ChartConfig["decorations"], values: number[][], kind: "line" | "area" = "line") =>
  ({
    kind,
    width: 480,
    height: 300,
    decorations,
    data: { categories: ["A", "B"], series: values.map((v, i) => ({ name: "s" + i, values: v })) },
  }) satisfies ChartConfig;

describe("the extent Same Scale writes for an axis that follows its data", () => {
  it.each([{ slope: true }, { sparkline: true }])("says where %o starts", (look) => {
    expect(valueExtent(chart(look, [[80, 90]]))).toEqual({ min: 80, max: 90, low: 80 });
  });
  it("does not stack the series of an area sparkline", () => {
    expect(
      valueExtent(
        chart(
          { sparkline: true },
          [
            [80, 90],
            [70, 75],
          ],
          "area",
        ),
      ),
    ).toEqual({
      min: 70,
      max: 90,
      low: 70,
    });
  });
  it("counts no band row a slope chart does not draw", () => {
    const cfg = chart({ slope: true }, [
      [80, 90],
      [0, 0],
      [500, 500],
    ]);
    cfg.data.series[1].name = "Band low";
    cfg.data.series[2].name = "Band high";
    expect(valueExtent(cfg)).toEqual({ min: 80, max: 90, low: 80 });
  });
});
