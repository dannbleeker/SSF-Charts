import { describe, expect, it } from "vitest";
import { build, texts } from "./text-ink-overlap-helpers";

const wf = (labelContent?: string[]) =>
  texts(
    build({
      kind: "waterfall",
      data: { categories: ["Start", "Up", "Down", "End"], series: [{ name: "Rev", values: [100, 20, -10, 0] }] },
      waterfall: { totalIndices: [3] },
      ...(labelContent ? { decorations: { labelContent } } : {}),
    }),
    /^label-/,
  ).map((t) => t.text);

const bf = (labelContent?: string[]) =>
  texts(
    build({
      kind: "butterfly",
      data: {
        categories: ["Under 30", "Over 30"],
        series: [
          { name: "Women", values: [60, 40] },
          { name: "Men", values: [40, 60] },
        ],
      },
      ...(labelContent ? { decorations: { labelContent } } : {}),
    }),
    /^label-/,
  ).map((t) => t.text);

const fn = (labelContent?: string[]) =>
  texts(
    build({
      kind: "funnel",
      data: { categories: ["Visits", "Sign-ups"], series: [{ name: "Users", values: [200, 50] }] },
      ...(labelContent ? { decorations: { labelContent } } : {}),
    }),
    /^stage-value-/,
  ).map((t) => t.text);

describe("decorations.labelContent is read by the waterfall, butterfly and funnel", () => {
  it("the default is the value, as before", () => {
    expect(wf()).toEqual(["100", "+20", "-10", "110"]);
    expect(bf()).toEqual(["60", "40", "40", "60"]);
    expect(fn()).toEqual(["200", "50"]);
  });
  it("waterfall: category, series and percent of the opening bar", () => {
    expect(wf(["category"])).toEqual(["Start", "Up", "Down", "End"]);
    expect(wf(["series"])).toEqual(["Rev", "Rev", "Rev", "Rev"]);
    expect(wf(["percent"])).toEqual(["100%", "20%", "-10%", "110%"]);
  });
  it("waterfall: a gain from an opening loss is a gain in percent too", () => {
    const values = [-100, 20, -10, 15, 0];
    const nodes = build({
      kind: "waterfall",
      data: { categories: ["Start", "Up", "Down", "Up again", "End"], series: [{ name: "Rev", values }] },
      waterfall: { totalIndices: [4] },
      decorations: { labelContent: ["percent"] },
    });
    expect(texts(nodes, /^label-/).map((t) => t.text)).toEqual(["-100%", "20%", "-10%", "15%", "-75%"]);
  });
  it("waterfall: a total above zero after an opening loss reads as a gain", () => {
    const nodes = build({
      kind: "waterfall",
      data: { categories: ["Start", "Up", "End"], series: [{ name: "Rev", values: [-100, 150, 0] }] },
      waterfall: { totalIndices: [2] },
      decorations: { labelContent: ["percent"] },
    });
    expect(texts(nodes, /^label-/).map((t) => t.text)).toEqual(["-100%", "150%", "50%"]);
  });
  it("butterfly: percent is the share of the row over both flanks", () => {
    expect(bf(["percent"])).toEqual(["60%", "40%", "40%", "60%"]);
    expect(bf(["series"])).toEqual(["Women", "Men", "Women", "Men"]);
  });
  it("funnel: percent is the share of the first stage", () => {
    expect(fn(["percent"])).toEqual(["100%", "25%"]);
    expect(fn(["category", "value"])).toEqual(["Visits 200", "Sign-ups 50"]);
  });
  it("an empty list prints no value labels", () => {
    expect(wf([])).toEqual([]);
    expect(bf([])).toEqual([]);
    expect(fn([])).toEqual([]);
  });
});
