// @vitest-environment jsdom
/**
 * An Update whose redraw stalls falls back to a picture drawn where the old chart stood. When the listing read behind the
 * delete could not say whether the old chart went, the picture may sit over it: the note says so, in place of "redrawn from
 * scratch", and the ladder deletes nothing it would not otherwise delete.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () => PNG,
}));
// No slide swap on this host, so the ladder's picture rung is the one that runs.
vi.mock("../src/render/host-support", async (orig) => ({
  ...((await orig()) as object),
  canInsertSlidesFromBase64: () => false,
}));
afterEach(() => {
  vi.unstubAllGlobals();
  vi.resetModules();
  faults.refuseShapeDelete = false;
  faults.refuseShapeAddsTimes = 0;
  faults.slideReadsEmpty = null;
  faults.groupHidesChildren = false;
});

async function run(o: { ignored: boolean; emptyListing: boolean }) {
  const slides = [makeSlide("s1")];
  const ctx = installHost(slides, [], slides[0]) as { presentation: { setSelectedSlides(ids: string[]): void } };
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const sl = slides[0];
  const cfg: any = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
  cfg.title = "A";
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 20 });
  const found = (await R.listChartsInDeck()).charts[0];
  const oldAnchor = sl.created.find((s) => s.id === found.target.shapeId)!;
  const UP = await import("../src/taskpane/update-chart");
  const { createGuard } = await import("../src/taskpane/action-guard");
  const guard = createGuard(document.createElement("button"));
  const next: any = JSON.parse(JSON.stringify(cfg));
  next.title = "B";
  next.width = (cfg.width ?? 480) - 20;
  ctx.presentation.setSelectedSlides(["s1"]);
  faults.refuseShapeDelete = o.ignored;
  faults.slideReadsEmpty = o.emptyListing ? "now" : null;
  faults.refuseShapeAddsTimes = 1;
  await guard(() => UP.updateChartOnSlide(next, found.target, { width: next.width, height: 300 }))();
  await sleep(30);
  return { text: $("host-note").textContent ?? "", oldStays: !oldAnchor.deleted };
}

describe("the picture fallback of an Update after an unverified delete", () => {
  it("says the old chart may still be under the picture, and not 'redrawn from scratch'", async () => {
    const r = await run({ ignored: true, emptyListing: true });
    expect(r.oldStays, "precondition: the host ignored the delete").toBe(true);
    expect(r.text).toMatch(
      /did not confirm the old chart was removed, so it may still be on the slide under the new one/,
    );
    expect(r.text).not.toMatch(/redrawn from scratch/);
    expect(r.text).not.toMatch(/could not be removed/);
  }, 60000);

  it("control: a whole listing and a delete taken says what it always said", async () => {
    const r = await run({ ignored: false, emptyListing: false });
    expect(r.text).not.toMatch(/did not confirm/);
    // CHANGED: "redrawn from scratch" said the chart had been destroyed and rebuilt; the chart is no longer destroyed first, so the
    // note says what happened: it was drawn as a picture.
    expect(r.text).not.toMatch(/redrawn from scratch/);
    expect(r.text).toMatch(/Drawn as a picture/);
  }, 60000);

  it("control: a whole listing and an ignored delete still says it could not be removed", async () => {
    const r = await run({ ignored: true, emptyListing: false });
    expect(r.text).toMatch(/could not be removed/);
    expect(r.text).not.toMatch(/did not confirm/);
  }, 60000);
});
