import { describe, expect, it } from "vitest";
import { build, texts } from "./text-ink-overlap-helpers";

const waterfall = (decorations?: Record<string, unknown>) =>
  texts(
    build({
      kind: "waterfall",
      waterfall: { totalIndices: [3] },
      data: { categories: ["S", "a", "b", "End"], series: [{ name: "v", values: [100, 20, -10, 0] }] },
      ...(decorations ? { decorations } : {}),
    }),
    /^label-/,
  ).map((t) => t.name);

const cascade = (decorations?: Record<string, unknown>) =>
  texts(
    build({
      kind: "cascade",
      data: { categories: ["Total", "Won", "Lost"], series: [{ name: "v", values: [100, 60, 20] }] },
      ...(decorations ? { decorations } : {}),
    }),
    /^(stage-label-\d+-[12]|drop-)/,
  ).map((t) => t.name);

describe("decorations.segmentLabels and totals reach the waterfall and the cascade", () => {
  it("a waterfall with its defaults labels every bar", () => {
    expect(waterfall()).toEqual(["label-0", "label-1", "label-2", "label-3"]);
  });
  it("segmentLabels:false and totals:false leave a waterfall with no value labels", () => {
    expect(waterfall({ segmentLabels: false, totals: false })).toEqual([]);
  });
  it("segmentLabels:false alone takes the total labels with it", () => {
    expect(waterfall({ segmentLabels: false })).toEqual([]);
  });
  it("totals:false hides the total bars' labels and keeps the deltas'", () => {
    expect(waterfall({ totals: false })).toEqual(["label-1", "label-2"]);
  });
  it("totals:true keeps the total bars' labels with segment labels off", () => {
    expect(waterfall({ segmentLabels: false, totals: true })).toEqual(["label-0", "label-3"]);
  });
  it("a cascade with its defaults prints values, shares and drop captions", () => {
    expect(cascade().length).toBeGreaterThanOrEqual(5);
  });
  it("a cascade draws no in-bar values or drop captions when segmentLabels is false", () => {
    expect(cascade({ segmentLabels: false })).toEqual([]);
  });
});
