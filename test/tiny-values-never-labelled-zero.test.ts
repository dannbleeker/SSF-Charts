import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";
import { formatNumber, resolveFormat } from "../src/core/format";

const texts = (cfg: Record<string, unknown>, re: RegExp): string[] =>
  (buildChart({ width: 600, height: 380, ...cfg } as never).nodes as TextNode[])
    .filter((n) => n.kind === "text" && re.test(n.name ?? ""))
    .map((n) => n.text);

describe("a non-zero value is never labelled as zero while the axis resolves it", () => {
  for (const kind of ["clustered", "line", "waterfall"])
    for (const scale of [1e-7, 3e-9]) {
      it(`${kind}: data around ${scale}`, () => {
        const cfg = {
          kind,
          data: { categories: ["A", "B", "C"], series: [{ name: "S", values: [scale, scale * 1.7, scale * 0.7] }] },
          decorations: { valueAxis: true, segmentLabels: true },
        };
        expect(texts(cfg, /^value-axis$/).some((t) => Number(t) > 0)).toBe(true);
        const labels = texts(cfg, /^label-/);
        expect(labels.length).toBeGreaterThan(0);
        for (const l of labels) expect(Number(l.replace("+", ""))).not.toBe(0);
      });
    }
  it("authored decimals stay as authored", () => {
    expect(formatNumber(3e-9, resolveFormat([3e-9], { decimals: 2 }))).toBe("0.00");
  });
  it("ordinary magnitudes keep their precision", () => {
    expect(resolveFormat([0.5]).decimals).toBe(2);
    expect(resolveFormat([0.0042]).decimals).toBe(4);
  });
});
