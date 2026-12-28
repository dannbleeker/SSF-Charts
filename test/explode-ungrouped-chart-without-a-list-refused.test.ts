// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * EXPLODE ON AN UNGROUPED NATIVE CHART WHOSE LIST OF PARTS WAS NOT SAVED SAYS IT IS NATIVE.
 *
 * With the host refusing the group and the parts-list tag write, the chart is an anchor and loose shapes with nothing
 * naming them. `refusedAsNative` knew a chart by its group or its list, so this one looked like a picture: Explode drew a
 * full second copy beside it (23 shapes became 46) under "Exploded to native shapes — edits now update them in place."
 * The anchor's own fill says what it is, the signal `unlistedOldShapes` reads.
 */

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
  faults.groupHidesChildren = false;
  faults.unansweredFillLoads = false;
});

async function ungroupedChartWithoutAList(render?: "image") {
  const slides = [makeSlide("s1")];
  const ctx = installHost(slides, [], slides[0]) as { presentation: { setSelectedSlides(ids: string[]): void } };
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg: any = { ...sampleConfig("clustered"), title: "A", ...(render ? { render } : {}) };
  if (!render) faults.refuseGroups = 100000;
  const target: any = await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 20,
    top: 20,
    ...(render
      ? {
          pictureBase64:
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
        }
      : {}),
  });
  faults.refuseGroups = 0;
  await bootPane();
  for (const sh of slides[0].created as { tagStore?: Map<string, string> }[]) sh.tagStore?.delete("POWERCHART_PARTS");
  ctx.presentation.setSelectedSlides(["s1"]);
  (slides[0] as unknown as { setSelectedShapes(ids: string[]): void }).setSelectedShapes([target.shapeId]);
  void selectionListener?.();
  await sleep(100);
  const live = () => slides[0].created.filter((s) => !s.deleted && s.type !== "group").length;
  return { live };
}

async function explode() {
  const { doExplode, paneAtPress } = await import("../src/taskpane/explode");
  await doExplode(paneAtPress());
  await sleep(50);
  return $("host-note");
}

describe("Explode on an ungrouped chart with no saved parts list", () => {
  it("says it is already native shapes and draws nothing", async () => {
    const { live } = await ungroupedChartWithoutAList();
    const before = live();
    expect(before, "precondition: a native chart is on the slide").toBeGreaterThan(20);
    const note = await explode();
    expect(note.textContent).toBe("That chart is already native shapes.");
    expect(note.className).toContain("status-err");
    expect(live(), "a second copy was drawn").toBe(before);
  }, 60000);

  it("still explodes a picture", async () => {
    const { live } = await ungroupedChartWithoutAList("image");
    expect(live(), "precondition: one picture shape").toBe(1);
    const note = await explode();
    expect(note.textContent).toMatch(/^Exploded to native shapes/);
    expect(live()).toBeGreaterThan(20);
  }, 60000);

  // ROUND 23: this used to pin "goes ahead and says the old shapes could not be counted" (round 22). On a NATIVE chart that
  // was a full second copy beside the old one (23 shapes became 46+), so it now pins the refusal.
  it("when the host will not say what the anchor is, refuses with a retry note and draws nothing", async () => {
    const { live } = await ungroupedChartWithoutAList();
    const before = live();
    faults.unansweredFillLoads = true;
    const note = await explode();
    expect(live(), "a second copy was drawn").toBe(before);
    expect(note.textContent).toBe(
      "PowerPoint would not say whether that chart is a picture, so nothing was changed. Try again; if it keeps happening, this PowerPoint can't tell, and the chart can be redrawn from the pane instead.",
    );
    expect(note.className).toContain("status-err");
  }, 60000);

  it("asks for a retry over a real picture too, changes nothing, and explodes once the host answers", async () => {
    const { live } = await ungroupedChartWithoutAList("image");
    faults.unansweredFillLoads = true;
    const note = await explode();
    expect(live(), "the picture was touched").toBe(1);
    expect(note.textContent).toMatch(
      /^PowerPoint would not say whether that chart is a picture, so nothing was changed\./,
    );
    faults.unansweredFillLoads = false;
    const again = await explode();
    expect(again.textContent).toMatch(/^Exploded to native shapes/);
    expect(live()).toBeGreaterThan(20);
  }, 60000);
});
