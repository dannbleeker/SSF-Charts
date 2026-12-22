import { describe, expect, it } from "vitest";
import { estimateNodeCount } from "../src/core/node-estimate";
import type { ChartConfig } from "../src/core/types";

/**
 * The exact boxplot path sorts its cells. A cell that is an array or an object is coerced to text on every
 * comparison (3.6 s a tag at 4096 x 256), and Same Scale asks the estimate up to three times a tag. The
 * estimate must read a non-numeric cell as a blank without ever coercing it.
 */
const C = 2000;
const S = 20;
const mk = (cell: (c: number, k: number) => unknown): ChartConfig =>
  ({
    kind: "boxplot",
    width: 960,
    height: 540,
    boxplot: { jitter: true },
    data: {
      categories: Array.from({ length: C }, (_, i) => `G${i}`),
      series: Array.from({ length: S }, (_, k) => ({
        name: `s${k}`,
        values: Array.from({ length: C }, (_, c) => cell(c, k)),
      })),
    },
  }) as unknown as ChartConfig;

describe("a boxplot's estimate does not depend on what a cell holds", () => {
  it("never coerces an object or array cell (no toPrimitive / toString call)", () => {
    let coerced = 0;
    const hostile = () => ({
      [Symbol.toPrimitive]: () => {
        coerced++;
        return 1;
      },
    });
    estimateNodeCount(mk(hostile));
    expect(coerced).toBe(0);
    const arr = () => {
      const a: unknown[] = [0.5, 1.5];
      a.toString = () => {
        coerced++;
        return "1";
      };
      return a;
    };
    estimateNodeCount(mk(arr));
    expect(coerced).toBe(0);
  });

  it("prices a non-numeric cell as a blank", () => {
    const blank = estimateNodeCount(mk(() => null));
    expect(estimateNodeCount(mk(() => [0.5, 1.5]))).toBe(blank);
    expect(estimateNodeCount(mk(() => ({ a: 1 })))).toBe(blank);
    expect(estimateNodeCount(mk(() => "abc"))).toBe(blank);
    expect(estimateNodeCount(mk(() => "9".repeat(5000)))).toBe(blank);
  });

  it("still prices numbers, and numeric text, as observations", () => {
    const nums = estimateNodeCount(mk((c, k) => ((c * 7 + k * 13) % 97) + 1));
    expect(nums).toBeGreaterThan(estimateNodeCount(mk(() => null)));
    expect(estimateNodeCount(mk((c, k) => String(((c * 7 + k * 13) % 97) + 1)))).toBe(nums);
  });
});
