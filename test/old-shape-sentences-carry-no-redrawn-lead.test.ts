// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { explodeSentences } from "../src/taskpane/explode";
import { shapesLeftIn, shapesLeftSentences } from "../src/taskpane/failed-draw";

/**
 * "Redrawn, but 1 old shape could not be removed. Redrawn, but PowerPoint would not save the settings..." said "Redrawn, but" twice,
 * and an Explode said it of a picture it exploded. The sentence about old shapes that stay names no operation: it is placed after
 * whatever lead the flow has.
 */
const CASES = [
  { oldNotRemoved: 1 },
  { oldNotRemoved: 3 },
  { oldNotRemoved: 1, oldUnconfirmed: true as const },
  { oldNotRemoved: 4, oldUnconfirmed: true as const },
];

describe("the sentences about old shapes that stay", () => {
  for (const c of CASES)
    it(`${JSON.stringify(c)} names no operation`, () => {
      for (const said of [shapesLeftSentences(c), explodeSentences(c), [shapesLeftIn([c, c])]]) {
        expect(said.length).toBeGreaterThan(0);
        for (const s of said) expect(s).not.toMatch(/Redrawn|Exploded/);
      }
    });
  it("still starts as a sentence and tells what to do", () => {
    expect(shapesLeftSentences({ oldNotRemoved: 1 })).toEqual([
      "1 old shape could not be removed — delete it by hand.",
    ]);
  });
});
