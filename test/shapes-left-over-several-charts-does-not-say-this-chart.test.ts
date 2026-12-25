import { describe, expect, it } from "vitest";
import { shapesLeftIn, shapesLeftSentences } from "../src/taskpane/failed-draw";

/** Same scale redraws many charts: "this chart's shapes ... the new chart" is singular over all of them. */
describe("the list of parts that was not saved", () => {
  it("fits several charts when a deck-wide run says it", () => {
    const text = shapesLeftIn([{ partsUnlisted: true }, { partsUnlisted: true }, {}]);
    expect(text).toBe(
      "PowerPoint would not save the lists of some charts' shapes, so the next Update will leave their old shapes beside the new charts.",
    );
    expect(shapesLeftIn([{ partsUnlistedUnknown: true }, {}])).toBe(
      "PowerPoint did not confirm the lists of some charts' shapes were saved, so the next Update may leave their old shapes beside the new charts.",
    );
  });
  it("control: one chart keeps its own sentence", () => {
    expect(shapesLeftSentences({ partsUnlisted: true })).toEqual([
      "PowerPoint would not save the list of this chart's shapes, so the next Update will leave the old shapes beside the new chart.",
    ]);
  });
});
