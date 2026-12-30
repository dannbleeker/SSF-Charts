import { describe, expect, it } from "vitest";
import { buildChart, valueExtent } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const followed = (decorations: ChartConfig["decorations"], rows: { name: string; values: number[] }[] = []) =>
  ({
    kind: "line",
    width: 480,
    height: 300,
    decorations,
    data: {
      categories: ["2024", "2025"],
      series: [{ name: "A", values: [40, 60] }, { name: "B", values: [50, 55] }, ...rows],
    },
  }) as ChartConfig;

describe.each([["slope"], ["sparkline"]])("Same Scale on a %s chart", (look) => {
  const cfg = (extra: object = {}, rows?: { name: string; values: number[] }[]) =>
    followed({ [look]: true, ...extra }, rows);

  it("reaches a value line", () => {
    expect(valueExtent(cfg({ valueLines: [{ mode: "value", value: 90 }] }))).toMatchObject({ low: 40, max: 90 });
  });
  it("reaches a target", () => {
    expect(valueExtent(cfg({}, [{ name: "Target", values: [90, 10] }]))).toMatchObject({ min: 10, max: 90 });
  });
  it("reaches the whiskers", () => {
    expect(valueExtent(cfg({}, [{ name: "Error", values: [30, 30] }]))!.max).toBe(90);
  });
});

describe("a log scale on a combo", () => {
  it("goes by its columns, so columns with nothing over zero keep their bars and numbers", () => {
    const scene = buildChart({
      kind: "combo",
      logScale: true,
      combo: { columns: "clustered" },
      width: 480,
      height: 300,
      data: {
        categories: ["a", "b", "c"],
        series: [
          { name: "Col", values: [-500, -300, -100] },
          { name: "Line", type: "line", values: [10, 100, 1000] },
        ],
      },
    });
    const bars = scene.nodes.filter((n) => n.kind === "rect" && /^seg-0-/.test(n.name ?? ""));
    expect(bars).toHaveLength(3);
    for (const bar of bars) expect(bar.kind === "rect" && bar.h).toBeGreaterThan(1);
  });
});
