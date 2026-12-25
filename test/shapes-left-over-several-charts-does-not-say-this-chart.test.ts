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

describe("every sentence of a note over several charts", () => {
  const FORBIDDEN = /the old chart|this chart|the new one|beside it/i;
  const cases: Record<string, Parameters<typeof shapesLeftSentences>[0]> = {
    "not removed, one shape": { oldNotRemoved: 1 },
    "not removed, several": { oldNotRemoved: 3 },
    "not removed and unconfirmed": { oldNotRemoved: 2, oldUnconfirmed: true },
    "other shapes left": { leftBehind: 2 },
    "one other shape left": { leftKept: 1 },
    "other shapes left, and more": { leftBehind: 2, leftBehindUnknown: true },
    "delete unconfirmed": { oldUnconfirmed: true },
    "other shapes not counted": { leftBehindUnknown: true },
    "lists not saved": { partsUnlisted: true, partsUnlistedUnknown: true },
    "lists not confirmed": { partsUnlistedUnknown: true },
    "second copy": { secondCopy: 1 },
    "second copies": { secondCopy: 4 },
    "picture left": { pictureLeft: 1 },
    "pictures left": { pictureLeft: 2 },
    "picture unconfirmed": { pictureLeftUnknown: true },
    loose: { looseShapes: 1 },
    "loose, several": { looseShapes: 3 },
  };
  for (const [name, left] of Object.entries(cases))
    it(`says nothing of one chart: ${name}`, () => {
      const said = shapesLeftSentences(left, true);
      expect(said.length).toBeGreaterThan(0);
      for (const s of said) expect(s).not.toMatch(FORBIDDEN);
    });
  it("Same scale over exactly one chart still says 'this chart'", () => {
    expect(shapesLeftIn([{ partsUnlisted: true }])).toMatch(/this chart's shapes/);
  });
});

describe("several charts that each carry a count and 'could not be counted'", () => {
  it("say it once, with the sum", () => {
    const said = shapesLeftIn([
      { leftBehind: 2, leftBehindUnknown: true },
      { leftKept: 3, leftBehindUnknown: true },
      {},
    ]);
    expect(said).toBe(
      "At least 5 other old shapes could not be identified and were left on the slide, and there may be more — check the slide.",
    );
  });
});
