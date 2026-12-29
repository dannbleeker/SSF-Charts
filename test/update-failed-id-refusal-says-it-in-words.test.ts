// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { ctrlD } from "./helpers/ctrl-d";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A host that refuses to look a shape up by its id answers "InvalidParam passed to GetItem(id) | code=5010 | errorLocation:
 * ShapeCollection.getItem". The pane printed that, and only that, after a failed Update (the Update of a Ctrl+D copy of an exploded
 * funnel, seed 650273 of the round-48 harness, while the host refused three by-id loads). A sentence a person can act on goes first now.
 *
 * Since a redraw draws first and deletes last, a refusal before the delete leaves the old chart whole: the note says nothing was changed,
 * then the sentence for what the host would not do, and none of the host's words (they are in the trace). The refusal that still reaches
 * the note as the host's own words (a failure after the delete, with wreckage) keeps the sentence in front of them
 * (the last test here runs `explainRefusedLookup` on such an error).
 */

vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () =>
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
}));

afterEach(() => {
  vi.resetModules();
  vi.unstubAllGlobals();
  faults.refuseShapeIdLoads = 0;
  faults.refuseGroups = 0;
});

const SENTENCE = "PowerPoint would not look up one of the chart's shapes, so the update did not finish. Try again.";

/** The pane's note after an Update of the copy of an ungrouped funnel while the host refuses `refusals` by-id loads (0: none). */
async function updateUnderRefusals(refusals: number): Promise<{ note: string; before: number; after: number }> {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("funnel")));
  cfg.title = "A";
  faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  faults.refuseGroups = 0;
  // Its Ctrl+D copy, on a chart whose parts list was never written (an exploded chart's): the copy is what is updated.
  const created = slides[0].created as FakeShape[];
  const original = created.filter((x) => !x.deleted);
  for (const x of original) x.tagStore.delete("POWERCHART_PARTS");
  const copies = ctrlD(slides[0], original, 40, 40).map((c) => c.copy);
  const charts = (await R.listChartsInDeck()).charts.filter((c) => copies.some((x) => x.id === c.target.shapeId));
  const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
  const { createGuard } = await import("../src/taskpane/action-guard");
  const before = created.filter((x) => !x.deleted).length;
  faults.refuseShapeIdLoads = refusals;
  const { holdTarget } = await import("../src/taskpane/edit-target");
  holdTarget(charts[0].target);
  await createGuard(document.createElement("button"))(() =>
    updateChartOnSlide({ ...JSON.parse(charts[0].configJson), title: "A2" }, charts[0].target, {
      width: 480,
      height: 300,
    }),
  )();
  faults.refuseShapeIdLoads = 0;
  await sleep(30);
  return { note: $("host-note").textContent ?? "", before, after: created.filter((x) => !x.deleted).length };
}

describe("a failed Update says in words what the host refused", () => {
  it("puts the sentence before the host's own words", async () => {
    const { note, before, after } = await updateUnderRefusals(3);
    expect(note).toBe(`Nothing was changed: the chart on the slide is as it was. ${SENTENCE}`);
    expect(note, "the host's own words are not in the note").not.toContain("InvalidParam");
    expect(after, "the old chart and its copy are still on the slide, every shape of them, and nothing was added").toBe(
      before,
    );
  });

  it("control: no refusal, no sentence", async () => {
    const { note } = await updateUnderRefusals(0);
    expect(note).not.toContain(SENTENCE);
    expect(note).not.toContain("InvalidParam");
  });
});

describe("a refusal that does reach the note as the host's words", () => {
  it("has the sentence put in front of them, and anything the sweep added stays after", async () => {
    const { explainRefusedLookup } = await import("../src/taskpane/failed-draw");
    const err = new Error("InvalidParam passed to GetItem(id) | code=5010 | at=resolving the chart");
    explainRefusedLookup(err, "Try again.");
    expect(err.message.startsWith(`${SENTENCE} | InvalidParam passed to GetItem(id)`)).toBe(true);
    const other = new Error("PowerPoint did not respond");
    explainRefusedLookup(other, "Try again.");
    expect(other.message, "an error that is not an id refusal is left as it was").toBe("PowerPoint did not respond");
  });
});
