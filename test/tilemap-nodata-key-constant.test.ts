import { describe, expect, it } from "vitest";
import { build } from "./text-ink-overlap-helpers";

const us = (codes: string[], values: number[]) =>
  build({ kind: "tilemap", map: "us", data: { categories: codes, series: [{ name: "v", values }] } });

describe("the tilemap explains its grey tiles whatever the data's spread", () => {
  it("constant data: 49 grey tiles beside 2 coloured ones are still explained", () => {
    const ns = us(["CA", "TX"], [5, 5]);
    expect(ns.some((n) => n.name === "legend-nodata")).toBe(true);
    expect(ns.some((n) => n.name === "legend-nodata-label")).toBe(true);
  });
  it("constant data draws no gradient to go with it", () => {
    expect(us(["CA", "TX"], [5, 5]).some((n) => /^legend-step-/.test(n.name ?? ""))).toBe(false);
  });
  it("a single region with data is explained too", () => {
    expect(us(["CA"], [5]).some((n) => n.name === "legend-nodata")).toBe(true);
  });
  it("varied data keeps its gradient and its key", () => {
    const ns = us(["CA", "TX"], [5, 9]);
    expect(ns.some((n) => n.name === "legend-step-0")).toBe(true);
    expect(ns.some((n) => n.name === "legend-nodata")).toBe(true);
  });
});
