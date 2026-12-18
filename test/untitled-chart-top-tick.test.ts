import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { printsOnTitle } from "../src/core/layout/frame";

const names = (s: any, n: string) => s.nodes.filter((x: any) => x.name === n);
const scatter = (kind: string, extra: any, y: number[]) =>
  buildChart({
    kind,
    width: 600,
    height: 400,
    ...extra,
    decorations: { valueAxis: true, categoryAxis: true },
    data: {
      categories: ["a", "b", "c", "d"].slice(0, y.length),
      series: [
        { name: "X", values: y.map((_, i) => i + 1) },
        { name: "Y", values: y },
        ...(kind === "bubble" ? [{ name: "S", values: y.map(() => 5) }] : []),
      ],
    },
  } as any) as any;

for (const kind of ["scatter", "bubble"]) {
  it(`an untitled ${kind} keeps its top y tick label`, () => {
    const s = scatter(kind, {}, [10, 20, 30, 40]);
    const labels = names(s, "y-axis").map((n: any) => n.text);
    expect(labels.length).toBe(names(s, "gridline-y").length);
    expect(labels).toContain("40");
  });
}

it("with no title there is nothing for a label to be printed on", () => {
  const cfg = { width: 600, height: 400, title: undefined } as any;
  expect(printsOnTitle(cfg, {} as any, -0.3)).toBe(false);
});
