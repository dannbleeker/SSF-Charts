import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const drawn = (v: string) =>
  buildChart({
    kind: "clustered",
    width: 480,
    height: 320,
    data: { categories: ["a", "b"], series: [{ name: "S", values: [v, 2] as unknown as number[] }] },
  } as ChartConfig).nodes.filter((n: any) => /^seg-/.test(n.name ?? "")).length;

describe("a numeric string is a number up to 400 characters", () => {
  it("a 65-character and a 200-character number read like a short one", () => {
    expect(drawn("0.1" + "0".repeat(61) + "1")).toBe(drawn("0.1"));
    expect(drawn("1000." + "0".repeat(195))).toBe(drawn("1000"));
  });
  it("a 400-character number is read, a 401-character one is a blank", () => {
    expect(drawn("0.1" + "0".repeat(397))).toBe(drawn("0.1"));
    expect(drawn("0.1" + "0".repeat(398))).toBe(drawn(""));
  });
  it("a long cell that ends in a letter still costs nothing", () => {
    const t = performance.now();
    drawn("1".repeat(399) + "x");
    expect(performance.now() - t).toBeLessThan(2000);
  });
});
