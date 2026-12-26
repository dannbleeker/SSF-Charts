import { expect, it } from "vitest";
import { markMayNotMatch, markUntouched } from "../src/render/run-state";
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

it("a chart the user stopped part-way is not said to be PowerPoint's doing, and the unchanged one is named", () => {
  const f = collectRedrawFailures();
  const item = (title: string) => ({ scene: { title }, target: {} as never });
  f.onFailed(item("C1"), markUntouched(new Error("refused"), { slideId: "s1", mayRemain: 0 }));
  f.onFailed(
    item("C3"),
    markMayNotMatch(asStopped(new Error("Stopped.")), { slideId: "s1", state: "mixed", mayRemain: 0 }),
  );
  const said = unchangedSentences(f).join(" ");
  expect(said).toMatch(/may no longer match its data: C3\. It was only rescaled part-way\./);
  expect(said).not.toMatch(/PowerPoint stopped/);
  expect(said).toMatch(/1 chart was not rescaled and is unchanged: C1\./);
});
