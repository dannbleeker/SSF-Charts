import { expect, it } from "vitest";
import { markUntouched } from "../src/render/run-state";
import { asStopped } from "../src/render/run-stop";
import { collectRedrawFailures, unchangedSentences } from "../src/taskpane/same-scale-failures";

/**
 * A run in which PowerPoint refused one chart ends on that chart's note. A Stop pressed on a later chart, whose half-drawn shapes
 * PowerPoint did not confirm removed, was left out of it.
 */
it("the note of a run with a refused chart counts the shapes a later Stop may have left", () => {
  const f = collectRedrawFailures();
  const item = (title: string) => ({ scene: { title }, target: {} as never });
  f.onFailed(item("C1"), markUntouched(new Error("refused"), { slideId: "s1", mayRemain: 0 }));
  f.onFailed(item("C3"), markUntouched(asStopped(new Error("Stopped.")), { slideId: "s1", mayRemain: 3 }));
  expect(f.stalled, "a chart the user stopped is not one PowerPoint refused").toEqual(["C1"]);
  expect(f.unchanged).toEqual(["C1"]);
  expect(unchangedSentences(f).join(" ")).toMatch(/Up to 3 shapes from the failed draw may remain/);
});
