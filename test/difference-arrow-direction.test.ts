import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

// A difference arrow reads "from -> to": the value is `to` against `from`, and the
// arrow head points the way the number went. The pair used to be sorted left to
// right before anything was read, so {from: 1, to: 0} printed the same -50% as
// {from: 0, to: 1}. Only the geometry (which column the arrow stands beside) is
// ordered; the direction is what the author wrote.
const run = (pair: { from: number; to: number; percent?: boolean }, values = [100, 50, 150]) => {
  const s: any = buildChart({
    kind: "clustered",
    width: 600,
    height: 400,
    decorations: { difference: pair },
    data: { categories: ["a", "b", "c"], series: [{ name: "S", values }] },
  } as any);
  const find = (n: string) => s.nodes.find((x: any) => x.name === n);
  return { label: find("diff-label")?.text, head: find("diff-head"), line: find("diff-line"), s };
};

describe("difference arrow keeps the authored direction", () => {
  it("percent: 100 -> 50 is -50%, 50 -> 100 is +100%", () => {
    expect(run({ from: 0, to: 1, percent: true }).label).toBe("-50%");
    expect(run({ from: 1, to: 0, percent: true }).label).toBe("+100%");
  });

  it("absolute: 100 -> 50 is -50, 50 -> 100 is +50", () => {
    expect(run({ from: 0, to: 1, percent: false }).label).toBe("-50");
    expect(run({ from: 1, to: 0, percent: false }).label).toBe("+50");
  });

  it("the arrow head points the way the number went", () => {
    expect(run({ from: 0, to: 1 }).head.angle).toBe(90); // down: 100 -> 50
    expect(run({ from: 1, to: 0 }).head.angle).toBe(-90); // up: 50 -> 100
  });

  it("the arrow still stands beside the later column, whichever way it points", () => {
    const f = run({ from: 0, to: 1 });
    const r = run({ from: 1, to: 0 });
    expect(r.line.x1).toBe(f.line.x1);
  });
});

describe("a reversed CAGR pair reads the same rate", () => {
  it("from > to gives the same rate as to > from", () => {
    const cagr = (pair: { from: number; to: number }) => {
      const s: any = buildChart({
        kind: "clustered",
        width: 600,
        height: 400,
        decorations: { cagr: pair },
        data: { categories: ["a", "b", "c"], series: [{ name: "S", values: [100, 50, 150] }] },
      } as any);
      return s.nodes.find((x: any) => x.name === "cagr-label")?.text;
    };
    expect(cagr({ from: 2, to: 0 })).toBe(cagr({ from: 0, to: 2 }));
    expect(cagr({ from: 0, to: 2 })).toBe("+22.5% p.a.");
  });
});
