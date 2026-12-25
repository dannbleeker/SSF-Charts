import { describe, expect, it } from "vitest";
import { updatedTargetsFor } from "../src/render/update-answer";

/**
 * A chart whose new drawing failed its proof keeps its OLD chart (it is dropped from `placed`), so its target must not say a picture
 * was refused and shapes drawn: only the charts whose new drawing stands say it.
 */
const target = { slideId: "s1", shapeId: "a", left: 0, top: 0 };
const entry = {
  it: { target, opts: { tagData: "{}" } },
  at: 0,
  k: 0,
  old: undefined,
  wasConfig: undefined,
  another: new Set<string>(),
};

const answerFor = (placed: Map<number, number>) =>
  updatedTargetsFor([entry as never], [], {
    placed,
    wrecked: new Set(),
    landedInPlace: new Set(),
    movedInPlace: new Map(),
    keptSize: new Map(),
    planned: [],
    touchedAs: new Map(),
    untargeted: new Set(),
    unconfirmed: new Set(),
    notRemoved: new Map(),
    keptOld: new Map(),
    unverified: new Set(),
    pictureLeft: new Map(),
    pictureRefused: new Set([0]),
  })[0];

describe("the refused-picture answer of an update", () => {
  it("is not said of a chart that kept its old drawing", () => {
    expect(answerFor(new Map()).pictureRefused).toBeUndefined();
  });
  it("is said of a chart whose new drawing was placed", () => {
    expect(answerFor(new Map([[0, 0]])).pictureRefused).toBe(1);
  });
});
