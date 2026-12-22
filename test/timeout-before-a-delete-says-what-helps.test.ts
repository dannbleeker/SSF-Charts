// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { faults, hostSlideSize, installHost, makeSlide, trips } from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * AN ACTION THAT TIMED OUT BEFORE IT DELETED ANYTHING ENDS WITH WHAT HELPS, ONCE.
 *
 * `HOST_STALLED_HELP` was documented as ending the note of every action that timed out, but only the wreckage sentences of an
 * Update, Explode or Same Scale that had already deleted the old chart said it. One that timed out first (its read of the chart,
 * its first resolve) printed only "did not respond while ...", and the user was left with no hint that a refresh and a look at
 * the slide is what helps. `guard` now adds it to any timeout that does not carry it already (`addStalledHelpOnce`).
 *
 * The host is wedged (`faults.wedgeAfterSyncs`) from the action's first call on, so nothing was deleted when it gave up.
 */
const HELP = "refresh the page, then check the slide.";
const times = (note: string) => note.split(HELP).length - 1;
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

afterEach(() => {
  faults.wedgeAfterSyncs = null;
});

/** A deck whose slide holds `n` charts (pictures when `picture`), the pane booted, the last chart selected, the host's deadlines short. */
async function deckWith(n: number, picture: boolean) {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  const ctx: any = installHost(slides);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  const R = await import("../src/render/powerpoint");
  const targets: any[] = [];
  for (let i = 0; i < n; i++) {
    const cfg: any = {
      kind: "column",
      title: `C${i}`,
      ...(picture ? { render: "image" } : {}),
      data: { categories: ["a", "b"], series: [{ name: "S", values: [1 + i, 2 + i] }] },
    };
    targets.push(
      await R.insertSceneIntoSlide(buildChart(cfg), {
        tagData: JSON.stringify(cfg),
        slideId: "s1",
        left: 20 + 300 * i,
        top: 20,
        ...(picture ? { pictureBase64: PNG } : {}),
      }),
    );
  }
  await bootPane();
  ctx.presentation.setSelectedSlides(["s1"]);
  slides[0].setSelectedShapes([targets[n - 1].shapeId]);
  void selectionListener?.();
  await sleep(100);
  const T = await import("../src/render/host-timing");
  T._setBatchTimeoutForTest(40);
  T._setReadbackTimeoutForTest(40);
  T._setSelectionTimeoutForTest(40);
  return { targets };
}
const note = () => $("host-note").textContent ?? "";
const wedgeNow = () => {
  faults.wedgeAfterSyncs = trips.syncs;
};

describe("a timeout before anything was deleted", () => {
  it("Update: ends with what helps, once", async () => {
    const { targets } = await deckWith(1, false);
    const { createGuard } = await import("../src/taskpane/action-guard");
    const guard = createGuard(document.createElement("button"));
    const UP = await import("../src/taskpane/update-chart");
    const next: any = {
      kind: "column",
      title: "B",
      data: { categories: ["a", "b"], series: [{ name: "S", values: [3, 4] }] },
    };
    wedgeNow();
    await guard(() => UP.updateChartOnSlide(next, targets[0], { width: 480, height: 300 }))();
    expect(note(), "precondition: the update timed out").toMatch(/did not respond/);
    expect(note()).toContain(HELP);
    expect(times(note())).toBe(1);
  }, 60000);

  it("Explode: ends with what helps, once", async () => {
    await deckWith(1, true);
    wedgeNow();
    $("explode").click();
    await sleep(600);
    expect(note(), "precondition: Explode timed out").toMatch(/did not respond/);
    expect(times(note())).toBe(1);
  }, 60000);

  it("Edit selected chart: ends with what helps, once", async () => {
    await deckWith(1, false);
    wedgeNow();
    $("load-selection").click();
    await sleep(600);
    expect(note(), "precondition: Edit timed out").toMatch(/did not respond/);
    expect(times(note())).toBe(1);
  }, 60000);

  it("Same Scale: ends with what helps, once", async () => {
    await deckWith(2, false);
    wedgeNow();
    $("same-scale").click();
    await sleep(900);
    expect(note(), "precondition: Same Scale timed out").toMatch(/did not respond/);
    expect(times(note())).toBe(1);
  }, 60000);
});
