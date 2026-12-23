// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeShape, makeSlide, type FakeShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * THE OLD CHART CAME BACK AFTER A TIMED-OUT SYNC, AND NOTHING SAID SO.
 *
 * Real PowerPoint for the web, 2026-12-23: a delete answered and the next sync timed out, and the host rolled the uncommitted delete back
 * (docs/evidence/redraw-batches-rollback-cold-listing-2026-12-23.txt); `faults.rollsBackOnStall` is that host. A redraw used to delete
 * first, so the rollback put the old chart back under a picture. It now draws the new chart FIRST and deletes the old one last, so:
 *   - a DRAW that never answers costs nothing: the old chart is whole, and the note says nothing was changed;
 *   - a DELETE that stalls (`faults.stallNextDelete`) and is rolled back leaves the old chart under the new one; it is looked for in a
 *     fresh context by its id and draw nonce and, if it is back, deleted again and checked; one that cannot be removed is said, with
 *     the count, in the words of a redraw that finished.
 */
vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () =>
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
}));

afterEach(async () => {
  faults.rollsBackOnStall = false;
  faults.neverSettlesBatchOver = null;
  faults.refuseShapeDelete = false;
  faults.ignoresDeletesAfterARollback = false;
  faults.stallNextDelete = false;
  (await import("../src/render/host-timing"))._setBatchTimeoutForTest(45_000);
});

const live = (s: FakeShape) => !s.deleted;
const PICTURE_FILL = "pictureandtexture";

async function setup() {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  installHost(slides, [], slides[0]);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered")));
  cfg.title = "A";
  const target = (await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 20,
    top: 20,
  }))!;
  // Another shape on the slide: a slide that holds only the chart is rebuilt (the swap), which takes the old chart with it, and the
  // picture is the rung under test.
  slides[0].created.push(makeShape("geometric", "rect", { left: 700, top: 450, width: 40, height: 40 }) as never);
  const next = JSON.parse(JSON.stringify(cfg));
  next.title = "B";
  next.width = (cfg.width ?? 480) - 20;
  return { R, slides, target, next };
}

/** Top-level live shapes of the slide that are not members of a live group. */
const topLevel = (sl: { created: FakeShape[] }) => {
  const inside = new Set(sl.created.flatMap((s) => ((s.grouped ?? []) as { id?: string }[]).map((c) => String(c.id))));
  return sl.created.filter((s) => live(s) && !inside.has(String(s.id)));
};

describe("a redraw whose DELETE of the old chart timed out after the new chart was drawn and proved whole", () => {
  it("takes the old chart out again when the host brought it back, and says nothing false", async () => {
    const { R, slides, target, next } = await setup();
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    R._setBatchTimeoutForTest(300);
    faults.stallNextDelete = true;
    faults.rollsBackOnStall = true;
    await updateChartOnSlide(next, target, { width: 480, height: 300 }).catch(() => undefined);
    await sleep(500);
    expect(
      topLevel(slides[0]).some((s) => s.id === target.shapeId),
      "the old chart is not on the slide under the new one",
    ).toBe(false);
    expect(topLevel(slides[0]).length, "the slide should hold the other shape and the one new chart").toBe(2);
    expect(
      $("host-note").textContent ?? "",
      "the old chart was taken out, so the note has nothing to say of it",
    ).not.toMatch(/old chart|may still be/i);
  }, 60000);

  it("control: without the rollback the slide ends the same way", async () => {
    const { R, slides, target, next } = await setup();
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    R._setBatchTimeoutForTest(300);
    faults.stallNextDelete = true;
    await updateChartOnSlide(next, target, { width: 480, height: 300 }).catch(() => undefined);
    await sleep(500);
    expect(topLevel(slides[0]).some((s) => s.id === target.shapeId)).toBe(false);
    expect(topLevel(slides[0]).length).toBe(2);
  }, 60000);

  it("says the old chart could not be removed when the host keeps it there, and the new chart stands beside it", async () => {
    const { R, slides, target, next } = await setup();
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    R._setBatchTimeoutForTest(300);
    faults.stallNextDelete = true;
    faults.rollsBackOnStall = true;
    // Deletes after the rollback are accepted and ignored: the check afterwards sees the old chart still there.
    faults.ignoresDeletesAfterARollback = true;
    await updateChartOnSlide(next, target, { width: 480, height: 300 }).catch(() => undefined);
    await sleep(500);
    expect(
      topLevel(slides[0]).some((s) => s.id === target.shapeId),
      "precondition: it could not be removed",
    ).toBe(true);
    expect(topLevel(slides[0]).length, "the other shape, the old chart and the new chart").toBe(3);
    expect($("host-note").textContent ?? "").toMatch(
      /^Redrawn, but the old chart could not be removed \(1 shape\) — delete it by hand\.$/,
    );
    void PICTURE_FILL;
  }, 60000);
});

describe("a redraw whose DRAW timed out", () => {
  it("never touched the old chart: it is whole on the slide and the note says nothing was changed", async () => {
    const { R, slides, target, next } = await setup();
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    R._setBatchTimeoutForTest(300);
    faults.neverSettlesBatchOver = 5;
    faults.rollsBackOnStall = true;
    await updateChartOnSlide(next, target, { width: 480, height: 300 }).catch(() => undefined);
    await sleep(50);
    expect(
      topLevel(slides[0]).some((s) => s.id === target.shapeId),
      "the old chart is on the slide",
    ).toBe(true);
    expect(topLevel(slides[0]).length, "the old chart and the other shape, nothing new").toBe(2);
    expect($("host-note").textContent ?? "").toMatch(/Nothing was changed: the chart on the slide is as it was/);
  }, 60000);
});
