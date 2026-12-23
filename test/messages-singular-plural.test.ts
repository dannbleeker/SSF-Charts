import { describe, expect, it } from "vitest";
import { shapesLeftSentences, sweepWreckage } from "../src/taskpane/failed-draw";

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
    expect(said).toContain("(1 shape)");
    expect(said).not.toMatch(/\b1 shapes\b/);
  });

  it("one shape that could not be identified is 'other shape', not 'other 1 shapes'", () => {
    const said = shapesLeftSentences({ leftBehind: 1 }).join(" ");
    expect(said).toBe("The old chart's other shape could not be identified and was left on the slide.");
  });

  it("one unidentified shape left by a failed draw is '1 shape ... remains'", async () => {
    const stub = new Error("host refused");
    await sweepWreckage(stub, { slideId: "s1", at: { left: 0, top: 0 }, strayIds: [], unidentified: 1 });
    expect(stub.message).toBe(
      "host refused. Up to 1 shape from the failed draw remains on the slide (it could not be identified, so it was not removed).",
    );
  });

  it("two or more keep the plural and the number", () => {
    expect(shapesLeftSentences({ oldNotRemoved: 3, leftBehind: 2 })).toEqual([
      "Redrawn, but the old chart could not be removed (3 shapes) — delete it by hand.",
      "The old chart's other 2 shapes could not be identified and were left on the slide.",
    ]);
  });
});
