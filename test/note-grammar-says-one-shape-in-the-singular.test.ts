import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { shapesLeftSentences } from "../src/taskpane/failed-draw";

/**
 * "1 of its shapes ARE STILL ON THE SLIDE" AND "AT LEAST 1 SHAPE(S)".
 *
 * The notes about an old chart that stays on the slide put a count into a plural sentence: with one shape left they said "at least 1
 * shape(s)". Every variant has a singular.
 */
describe("one old shape left is said in the singular", () => {
  it("a redraw that went through but left some of the old chart", () => {
    const one = shapesLeftSentences({ oldNotRemoved: 1, oldUnconfirmed: true }).join(" ");
    expect(one).toMatch(
      /At least 1 old shape could not be removed, and PowerPoint did not confirm the rest were — delete it by hand/,
    );
    expect(one).not.toMatch(/shape\(s\)|1 shapes/);
    expect(shapesLeftSentences({ oldNotRemoved: 4, oldUnconfirmed: true }).join(" ")).toMatch(
      /At least 4 old shapes could not be removed/,
    );
  });

  it('no sentence of the pane still carries the "shape(s)" placeholder', () => {
    for (const f of ["src/taskpane/failed-draw.ts", "src/taskpane/i18n.ts"])
      expect(readFileSync(f, "utf8"), f).not.toMatch(/shape\(s\)/);
  });
});
