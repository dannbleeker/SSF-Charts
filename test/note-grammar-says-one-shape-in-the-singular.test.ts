import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { chartGoneSentences, failedChartsSentences, shapesLeftSentences } from "../src/taskpane/failed-draw";

/**
 * "1 of its shapes ARE STILL ON THE SLIDE" AND "AT LEAST 1 SHAPE(S)".
 *
 * The notes about an old chart that stays on the slide put a count into a plural sentence: with one shape left they said "1 of its
 * shapes are still on the slide" and "at least 1 shape(s)". Every variant (Update, Stop, a stall, a deck-wide run) has a singular.
 */
const w = (x: object) => ({ slideId: "s1", at: { left: 0, top: 0 }, strayIds: [], ...x });
const said = (x: object, stopped: boolean) => chartGoneSentences(w(x) as never, stopped).join(" ");

describe("one old shape left is said in the singular, in every variant", () => {
  for (const timedOut of [false, true])
    for (const stopped of [false, true]) {
      const tag = `${timedOut ? "after a stall" : "plain"}, ${stopped ? "stopped" : "failed"}`;
      const extra = timedOut ? { hostTimedOut: true } : {};
      it(`only part removed (${tag})`, () => {
        const one = said({ ...extra, oldNotRemoved: 1 }, stopped);
        expect(one).toMatch(/1 of its shapes is still on the slide — delete it by hand/);
        expect(one).not.toMatch(/1 of its shapes are|delete them/);
        expect(said({ ...extra, oldNotRemoved: 2 }, stopped)).toMatch(
          /2 of its shapes are still on the slide — delete them by hand/,
        );
      });
      it(`at least (${tag})`, () => {
        const one = said({ ...extra, oldNotRemoved: 1, oldUnconfirmed: true }, stopped);
        expect(one).toMatch(/At least 1 shape of the old chart is still on the slide/);
        expect(one).not.toMatch(/shape\(s\)|1 shapes|delete those/);
        expect(one).toMatch(/delete it by hand and check the slide/);
        expect(said({ ...extra, oldNotRemoved: 3, oldUnconfirmed: true }, stopped)).toMatch(
          /At least 3 shapes of the old chart are still on the slide.*delete those by hand/,
        );
      });
    }

  it("a redraw that went through but left some of the old chart", () => {
    const one = shapesLeftSentences({ oldNotRemoved: 1, oldUnconfirmed: true }).join(" ");
    expect(one).toMatch(
      /at least 1 shape of the old chart could not be removed, and PowerPoint did not confirm the rest were — delete it by hand/,
    );
    expect(one).not.toMatch(/shape\(s\)|1 shapes/);
    expect(shapesLeftSentences({ oldNotRemoved: 4, oldUnconfirmed: true }).join(" ")).toMatch(
      /at least 4 shapes of the old chart could not be removed/,
    );
  });

  it("a deck-wide run", () => {
    const part = failedChartsSentences([w({ oldNotRemoved: 1 })]).join(" ");
    expect(part).toMatch(/1 of its shapes is still on the slide — delete it by hand/);
    expect(part).not.toMatch(/1 of its shapes are/);
    const atLeast = failedChartsSentences([w({ oldNotRemoved: 1, oldUnconfirmed: true })]).join(" ");
    expect(atLeast).toMatch(/1 chart was not redrawn: at least 1 shape of its old chart is still on the slide/);
    expect(atLeast).not.toMatch(/shape\(s\)/);
    expect(
      failedChartsSentences([
        w({ oldNotRemoved: 2, oldUnconfirmed: true }),
        w({ oldNotRemoved: 1, oldUnconfirmed: true }),
      ]).join(" "),
    ).toMatch(/at least 3 shapes of their old charts are still on the slide/);
  });

  it('no sentence of the pane still carries the "shape(s)" placeholder', () => {
    for (const f of ["src/taskpane/failed-draw.ts", "src/taskpane/i18n.ts"])
      expect(readFileSync(f, "utf8"), f).not.toMatch(/shape\(s\)/);
  });
});
