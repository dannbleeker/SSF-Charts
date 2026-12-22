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
 * funnel, seed 650273 of the round-48 harness, while the host refused three by-id loads). A sentence a person can act on goes first now;
 * the host's own words stay after it.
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
async function updateUnderRefusals(refusals: number): Promise<string> {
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
  faults.refuseShapeIdLoads = refusals;
  await createGuard(document.createElement("button"))(() =>
    updateChartOnSlide({ ...JSON.parse(charts[0].configJson), title: "A2" }, charts[0].target, {
      width: 480,
      height: 300,
    }),
  )();
  faults.refuseShapeIdLoads = 0;
  await sleep(30);
  return $("host-note").textContent ?? "";
}

describe("a failed Update says in words what the host refused", () => {
  it("puts the sentence before the host's own words", async () => {
    const note = await updateUnderRefusals(3);
    expect(note).toMatch(/^Failed: /);
    expect(note, "the host's refusal is in the note, so this is the case the sentence is for").toContain(
      "InvalidParam passed to GetItem",
    );
    expect(note.indexOf(SENTENCE), "the sentence is there and comes first").toBe("Failed: ".length);
    expect(note.indexOf(SENTENCE)).toBeLessThan(note.indexOf("InvalidParam"));
  });

  it("control: no refusal, no sentence", async () => {
    const note = await updateUnderRefusals(0);
    expect(note).not.toContain(SENTENCE);
    expect(note).not.toContain("InvalidParam");
  });
});
