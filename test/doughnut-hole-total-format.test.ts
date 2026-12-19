import { describe, expect, it } from "vitest";
import { build, texts } from "./text-ink-overlap-helpers";

const nodes = (kind: string, extra: Record<string, unknown> = {}) =>
  build({
    kind,
    ...extra,
    decorations: { labelContent: ["value"] },
    data: { categories: ["a", "b", "c"], series: [{ name: "S", values: [9, 9, 9] }] },
  });

describe("a doughnut's hole total and its slices share one number format", () => {
  it("three 9s: slices and the 27 total print with the same decimals", () => {
    const ns = nodes("doughnut");
    const all = texts(ns, /./).map((t) => t.text);
    expect(all).toContain("27");
    expect(all).not.toContain("27.0");
    expect(all).not.toContain("9.0");
    expect(all).toContain("9");
  });
  it("the semi-circle gauge's total is folded in too", () => {
    const all = texts(nodes("doughnut", { pie: { semi: true } }), /./).map((t) => t.text);
    expect(all).not.toContain("27.0");
    expect(all).not.toContain("9.0");
  });
  it("fractions keep their decimals: 0.2, 0.3 and a 0.5 total", () => {
    const ns = build({
      kind: "doughnut",
      decorations: { labelContent: ["value"] },
      data: { categories: ["a", "b"], series: [{ name: "S", values: [0.2, 0.3] }] },
    });
    const all = texts(ns, /./).map((t) => t.text);
    expect(all).toContain("0.50");
    expect(all).toContain("0.20");
  });
});
