// @vitest-environment jsdom
/**
 * An Update whose redraw stalls falls back to a picture. On a host that ignores deletes the old chart stays beside
 * the picture and the half-drawn shapes the sweep could not take stay loose, and the note said "redrawn from
 * scratch" over both: the sweep's sentence went onto the stall error this path discards, and the wreckage's
 * `oldNotRemoved` was not carried out of `updateChartResilient`.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import {
  faults,
  failSyncsCarrying,
  failSyncsOn,
  hostSlideSize,
  installHost,
  makeSlide,
  trips,
} from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () => PNG,
}));
afterEach(() => {
  vi.unstubAllGlobals();
  vi.resetModules();
  faults.refuseShapeDelete = false;
  faults.refuseShapeAddsTimes = 0;
  faults.failSyncsCarrying = [];
  failSyncsOn.clear();
});

async function run(stall: () => void) {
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
  faults.refuseShapeDelete = true;
  stall();
  try {
    await guard(() => UP.updateChartOnSlide(next, found.target, { width: next.width, height: 300 }))();
  } finally {
    failSyncsOn.clear();
  }
  await sleep(30);
  const text = $("host-note").textContent ?? "";
  const held = new Set<unknown>();
  for (const g of sl.created)
    if (!g.deleted && g.type === "group") for (const k of (g.grouped ?? []) as unknown[]) held.add(k);
  const loose = sl.created.filter(
    (s) =>
      !s.deleted && s.type !== "group" && !held.has(s) && !s.tagStore.has("POWERCHART_CONFIG") && s.name !== "User",
  );
  // The old chart stays only if the slide it sits on does: a slide swap replaces the whole slide, so an anchor the host never
  // deleted is gone with it (the swap gate reads the slide's count, which now counts top-level shapes as a host does).
  return {
    text,
    oldStays: !oldAnchor.deleted && slides.includes(sl),
    swapped: !slides.includes(sl),
    loose: loose.length,
  };
}

const SAYS =
  /could not be removed|remains? on the slide|still on the slide|may still be on the slide|delete (it|them) by hand/;

describe("the picture fallback of an Update on a host that ignores deletes", () => {
  it("says the old chart is still there, and does not claim a redraw from scratch (a refused first draw)", async () => {
    // The first sync that carries shapes is refused, whatever its size: the first add the host refuses (`refuseShapeAddsTimes`) is now in
    // the SECOND sync (the first three to six shapes are text boxes, which land), which is a partly drawn chart and a different note.
    const r = await run(() => failSyncsCarrying([{ kind: "add", nth: 0 }]));
    // CHANGED (draw first, delete after; then no swap over an untouched chart): a refused first draw no longer destroys the chart, and a
    // slide whose old chart is still whole is NOT replaced any more (the swap carried the notes and transition away, live 2026-12-23).
    // The old chart stays, and the note says nothing was changed and to try again.
    expect(r.oldStays, "precondition: the old chart is on the slide").toBe(true);
    expect(r.swapped, "the slide was replaced over a whole chart").toBe(false);
    expect(r.text).toMatch(/Nothing was changed: the chart on the slide is as it was\. Try again\./);
    expect(r.text).not.toMatch(/Rebuilt that slide/);
    expect(r.text).not.toMatch(/could not be removed/);
    expect(r.text).not.toMatch(/redrawn from scratch/);
  }, 60000);

  it("speaks at every point the redraw can stall at, wherever the old chart or half-drawn shapes stay", async () => {
    let fellBack = 0;
    let kept = 0;
    let ungrouped = 0;
    const silent: string[] = [];
    for (let at = 4; at <= 22; at++) {
      const r = await run(() => failSyncsOn.add(trips.syncs + at));
      faults.refuseShapeDelete = false;
      const picture = /Drawn as a picture/.test(r.text);
      // CHANGED (no swap, no picture over an untouched chart): where the old chart is whole after the failure the pane says nothing was
      // changed and to try again, which is what it owes the user for the old chart; the half-drawn shapes are still said (below).
      const keptOld = /Nothing was changed: the chart on the slide is as it was\. Try again\./.test(r.text);
      if ((picture || keptOld) && r.loose) fellBack++;
      if (keptOld) kept++;
      const owes = r.oldStays ? (keptOld ? /Nothing was changed: the chart on the slide is as it was/ : SAYS) : null; // the old chart is still there
      // CHANGED (draw first, delete after): the half-drawn shapes are the FAILED DRAW's, counted ("Up to N shapes from the failed draw may
      // remain on the slide"), not a "partly drawn chart" the deleted old chart left behind.
      const owesRemains =
        (picture || keptOld) && r.loose ? /(partly drawn chart remains|may remain) on the slide/ : null; // half-drawn shapes too
      // The redraw finished and the grouping stage failed: the new chart's own shapes sit loose, and each is said once.
      const said = Number(/(\d+) shapes could not be grouped with the chart/.exec(r.text)?.[1] ?? 0);
      if (!picture && !keptOld && r.loose) ungrouped++;
      if (
        (owes && !owes.test(r.text)) ||
        (owesRemains && !owesRemains.test(r.text)) ||
        (!picture && !keptOld && said !== r.loose) ||
        /redrawn from scratch/.test(r.text)
      )
        silent.push(`failSync+${at}: ${r.loose} loose, "${r.text}"`);
    }
    expect(
      fellBack,
      "precondition: some stall point keeps the old chart, or falls back to a picture, with half-drawn shapes left",
    ).toBeGreaterThan(0);
    expect(kept, "precondition: some stall point leaves the old chart untouched").toBeGreaterThan(0);
    expect(ungrouped, "precondition: some stall point fails the grouping after a finished draw").toBeGreaterThan(0);
    expect(silent).toEqual([]);
  }, 300000);
});
