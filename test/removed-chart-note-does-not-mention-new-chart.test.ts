// A chart that was removed and NOT redrawn has no "new chart": the sentence about shapes that could not be counted
// must not say "beside the new chart" on the Stop note (`stopNote`) or the failed-draw note (`sayChartRemoved`).
import { describe, expect, it } from "vitest";
import { wreck, wreckageOf } from "../src/render/run-state";
import { sayChartRemoved } from "../src/taskpane/failed-draw";
import { stopNote } from "../src/taskpane/write-turn";

function unknownWreck(message: string): Error {
  return wreck(
    new Error(message),
    true,
    { slideId: "s1", shapeId: "1", left: 0, top: 0 } as never,
    { left: 0, top: 0 },
    [],
    undefined,
    "unknown",
  ) as Error;
}

describe("the removed-not-redrawn notes never talk about a new chart", () => {
  it("stopNote says the shapes could not be counted, without a new chart", () => {
    const said = stopNote(unknownWreck("x"));
    expect(said).toMatch(/removed and not redrawn/);
    expect(said).toContain("could not be counted");
    expect(said, said).not.toMatch(/new chart/);
  });
  it("sayChartRemoved says the shapes could not be counted, without a new chart", () => {
    const err = unknownWreck("boom");
    sayChartRemoved(err, wreckageOf(err));
    expect(err.message).toContain("could not be counted");
    expect(err.message, err.message).not.toMatch(/new chart/);
  });
});
