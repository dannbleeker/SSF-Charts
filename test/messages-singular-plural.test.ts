import { describe, expect, it } from "vitest";
import { shapesLeftSentences } from "../src/taskpane/failed-draw";

/**
 * A COUNT OF ONE TAKES A SINGULAR NOUN.
 *
 * `failed-draw.ts` hard-coded the plural: "(1 shapes)", "other 1 shapes". The same messages say
 * "{n} shapes" for every other count, so the number now chooses between two catalogue keys.
 * "1 of its shapes" is correct English as it stands and is not one of them.
 */
describe("failed-draw sentences", () => {
  it("one shape that could not be removed is '1 shape'", () => {
    const said = shapesLeftSentences({ oldNotRemoved: 1 }).join(" ");
    expect(said).toContain("1 old shape could not be removed");
    expect(said).not.toMatch(/\b1 shapes\b/);
  });

  it("one shape that could not be identified is 'other shape', not 'other 1 shapes'", () => {
    const said = shapesLeftSentences({ leftBehind: 1 }).join(" ");
    expect(said).toBe("1 other old shape could not be identified and was left on the slide.");
  });

  it("two or more keep the plural and the number", () => {
    expect(shapesLeftSentences({ oldNotRemoved: 3, leftBehind: 2 })).toEqual([
      "3 old shapes could not be removed — delete them by hand.",
      "2 other old shapes could not be identified and were left on the slide.",
    ]);
  });
});
