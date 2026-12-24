import { describe, expect, it } from "vitest";
import { buildChart, carriedRowRoles } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * An Error or Target row is taken out of the series and drawn as marks on the others. Taken out of a chart that has no
 * other series it left nothing to draw (errors per week, drawn blank); and a waterfall, which draws no error bars,
 * lost its "Error" row beside a Target row without anything standing in for it.
 */
const cats = ["A", "B", "C"];
const chart = (kind: string, series: { name: string; values: number[] }[], extra: object = {}): ChartConfig =>
  ({ kind, width: 480, height: 300, data: { categories: cats, series }, ...extra }) as unknown as ChartConfig;
const names = (c: ChartConfig) => buildChart(c).nodes.map((n) => n.name ?? "");

describe("rows called Error or Target", () => {
  it.each(["clustered", "stacked", "line", "area"])("an only series called Error is drawn as a series (%s)", (kind) => {
    const drawn = names(chart(kind, [{ name: "Error", values: [3, 5, 2] }]));
    expect(
      drawn.some((n) => /^(seg|line|area|pt|dot)/.test(n)),
      drawn.join(","),
    ).toBe(true);
    expect(drawn.some((n) => n.startsWith("error-"))).toBe(false);
  });

  it("an only series called Target is drawn as a series, and Error beside Target too", () => {
    expect(names(chart("clustered", [{ name: "Target", values: [3, 5, 2] }])).some((n) => n.startsWith("seg-"))).toBe(
      true,
    );
    const both = names(
      chart("clustered", [
        { name: "Error", values: [3, 5, 2] },
        { name: "Target", values: [3, 5, 2] },
      ]),
    );
    expect(both.filter((n) => n.startsWith("seg-")).length).toBe(6);
  });

  it("still become marks beside a series", () => {
    const drawn = names(
      chart("clustered", [
        { name: "S", values: [3, 5, 2] },
        { name: "Error", values: [1, 1, 1] },
      ]),
    );
    expect(drawn.some((n) => n.startsWith("error-"))).toBe(true);
    expect(drawn.filter((n) => n.startsWith("seg-")).length).toBe(3);
  });

  it("an Error row of a waterfall, which has no error bars, stays a series beside a Target row", () => {
    const drawn = names(
      chart("waterfall", [
        { name: "Delta", values: [10, -4, 6] },
        { name: "Error", values: [1, 1, 1] },
        { name: "Target", values: [8, 8, 8] },
      ]),
    );
    expect(drawn.some((n) => n.startsWith("target-"))).toBe(true);
    expect(drawn.filter((n) => /^bar-\d+-s1$/.test(n)).length, drawn.join(",")).toBe(3);
  });

  it("small multiples make a panel of a waterfall's Error row, as they do of any series", () => {
    const panels = (kind: string) =>
      new Set(
        names(
          chart(
            kind,
            [
              { name: "N", values: [10, -4, 6] },
              { name: "S", values: [5, 1, 2] },
              { name: "Error", values: [1, 1, 1] },
            ],
            { multiples: {} },
          ),
        )
          .map((n) => /^p(\d+)-/.exec(n)?.[1])
          .filter(Boolean),
      );
    expect(panels("waterfall").size).toBe(3);
    expect(panels("clustered").size).toBe(2);
  });
});

describe("carriedRowRoles", () => {
  it("names what each row becomes, and nothing where they would leave no series", () => {
    expect(carriedRowRoles("clustered", ["S", "Error", "Target"])).toEqual([null, "error", "target"]);
    expect(carriedRowRoles("clustered", ["Error"])).toEqual([null]);
    expect(carriedRowRoles("clustered", ["Error", "Target"])).toEqual([null, null]);
    expect(carriedRowRoles("waterfall", ["D", "Error", "Target"])).toEqual([null, null, "target"]);
    expect(carriedRowRoles("radar", ["D", "Error"])).toEqual([null, null]);
  });
});

describe("the rows a sort or a Pareto skips are the ones taken as marks", () => {
  it("categorySort orders a chart whose only series is called Error", () => {
    const sorted = buildChart(
      chart("clustered", [{ name: "Error", values: [1, 9, 4] }], { categorySort: "descending" }),
    ).nodes.filter((n) => n.kind === "text" && /^category-\d$/.test(n.name ?? ""));
    expect(sorted.map((n) => (n as { text: string }).text)).toEqual(["B", "C", "A"]);
  });
});
