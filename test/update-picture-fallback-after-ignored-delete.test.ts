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
import { faults, failSyncsOn, hostSlideSize, installHost, makeSlide, trips } from "./helpers/office-host";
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
    const r = await run(() => (faults.refuseShapeAddsTimes = 1));
    // CHANGED (draw first, delete after): a refused first draw no longer destroys the chart, so the ladder goes on to the slide swap,
    // which succeeds here and carries the whole old slide away (the ignored shape delete does not matter to it). The note says the slide
    // was rebuilt, never "could not be removed" for a chart that went with its slide, and never "redrawn from scratch".
    expect(r.swapped || r.oldStays, "precondition: the old chart is on the slide, or went with its slide").toBe(true);
    if (r.oldStays) expect(r.text).toMatch(SAYS);
    else expect(r.text).toMatch(/Rebuilt that slide/);
    expect(r.text).not.toMatch(/could not be removed/);
    expect(r.text).not.toMatch(/redrawn from scratch/);
  }, 60000);

  it("speaks at every point the redraw can stall at, wherever the old chart or half-drawn shapes stay", async () => {
    let fellBack = 0;
    let ungrouped = 0;
    const silent: string[] = [];
    for (let at = 4; at <= 22; at++) {
      const r = await run(() => failSyncsOn.add(trips.syncs + at));
      faults.refuseShapeDelete = false;
      const picture = /Drawn as a picture/.test(r.text);
      if (picture && r.loose) fellBack++;
      const owes = r.oldStays ? SAYS : null; // the old chart is still there
      // CHANGED (draw first, delete after): the half-drawn shapes are the FAILED DRAW's, counted ("Up to N shapes from the failed draw may
      // remain on the slide"), not a "partly drawn chart" the deleted old chart left behind.
      const owesRemains = picture && r.loose ? /(partly drawn chart remains|may remain) on the slide/ : null; // half-drawn shapes too
      // The redraw finished and the grouping stage failed: the new chart's own shapes sit loose, and each is said once.
      const said = Number(/(\d+) shapes could not be grouped with the chart/.exec(r.text)?.[1] ?? 0);
      if (!picture && r.loose) ungrouped++;
      if (
        (owes && !owes.test(r.text)) ||
        (owesRemains && !owesRemains.test(r.text)) ||
        (!picture && said !== r.loose) ||
        /redrawn from scratch/.test(r.text)
      )
        silent.push(`failSync+${at}: ${r.loose} loose, "${r.text}"`);
    }
    expect(
      fellBack,
      "precondition: some stall point falls back to a picture with half-drawn shapes left",
    ).toBeGreaterThan(0);
    expect(ungrouped, "precondition: some stall point fails the grouping after a finished draw").toBeGreaterThan(0);
    expect(silent).toEqual([]);
  }, 300000);
});
