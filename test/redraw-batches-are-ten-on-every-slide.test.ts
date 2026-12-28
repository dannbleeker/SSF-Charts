// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { maxOf } from "../src/core/agg";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { estimateOfficeShapes } from "../src/core/scene";
import { faults, hostSlideSize, installHost, makeSlide, type FakeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

/**
 * A REDRAW SENDS TEN SHAPES A SYNC, WHETHER OR NOT THE SLIDE IS ON SCREEN.
 *
 * Real PowerPoint for the web, 2026-12-23, a quiet machine: an Update of the default 40-shape chart deleted the old one, then sent
 * all 40 new shapes in ONE sync (`OFFSCREEN_BATCH`, used because the view had been moved off the slide). No answer within 45 s, 5 of 5
 * Updates and every Explode. The same 40 in batches of ten landed every time (3.0, 5.5, 7.8, 10.1 s).
 *
 * `faults.neverSettlesBatchOver = 10` is that host: a sync that adds more than ten shapes never settles and lands nothing, and with
 * `rollsBackOnStall` the old chart is back afterwards. The batch size is the only thing the tests change.
 */
afterEach(async () => {
  (await import("../src/render/host-timing"))._setBatchTimeoutForTest(45_000);
  faults.groupHidesChildren = false;
  faults.selectedSlidesLoadable = false;
});

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

/** Shapes the host was handed in each sync: how many were queued by the time it ran. */
function watchBatches(ctx: { sync: <T>(v?: T) => Promise<T> }, slides: FakeSlide[]): number[] {
  const sizes: number[] = [];
  const count = () => slides.reduce((a, s) => a + s.created.length, 0);
  let last = count();
  const real = ctx.sync.bind(ctx);
  ctx.sync = async <T>(v?: T) => {
    const before = last;
    const out = await real(v);
    // A sync that landed nothing (a stall, the fake discarded it) is measured by what it was handed.
    const handed = slides.reduce((a, s) => a + s.pending.length, 0);
    last = count();
    sizes.push(Math.max(last - before, handed));
    return out;
  };
  return sizes;
}

async function run(o: { picture: boolean; host: "stalls-over-ten" | "healthy" }) {
  const slides = [makeSlide("s1"), makeSlide("s2")]; // a second slide: the view can move off the chart (a one-slide deck parks on a scratch slide)
  const ctx = installHost(slides, [], slides[0]) as {
    presentation: { setSelectedSlides(ids: string[]): void };
    sync: <T>(v?: T) => Promise<T>;
  };
  faults.groupHidesChildren = true;
  faults.selectedSlidesLoadable = true; // the view can move: the redraw looks away first, which is what used to buy the batch of 40
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
  cfg.title = "A";
  if (o.picture) cfg.render = "image";
  const target = (await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 20,
    top: 20,
    ...(o.picture ? { pictureBase64: PNG } : {}),
  })) as { shapeId: string };
  const sl = slides[0];
  const { createGuard } = await import("../src/taskpane/action-guard");
  const guard = createGuard(document.createElement("button"));
  const anchor = sl.created.find((s) => s.id === target.shapeId)!;
  (await import("../src/render/host-timing"))._setBatchTimeoutForTest(40);
  if (o.host === "stalls-over-ten") {
    faults.neverSettlesBatchOver = 10;
    faults.rollsBackOnStall = true;
  }
  const sizes = watchBatches(ctx, slides);
  const before = sl.created.length;
  if (o.picture) {
    const EX = await import("../src/taskpane/explode");
    ctx.presentation.setSelectedSlides(["s1"]);
    (sl as unknown as { setSelectedShapes(ids: string[]): void }).setSelectedShapes([target.shapeId]);
    await guard(EX.doExplode, EX.paneAtPress)();
  } else {
    const UP = await import("../src/taskpane/update-chart");
    const next = JSON.parse(JSON.stringify(cfg));
    next.title = "B";
    next.width = (cfg.width ?? 480) - 20;
    await guard(() => UP.updateChartOnSlide(next, target as never, { width: next.width, height: 300 }))();
  }
  const added = sl.created.slice(before).filter((s) => !s.deleted).length;
  return {
    note: $("host-note").textContent ?? "",
    oldGone: anchor.deleted,
    added,
    sizes,
    nodes: buildChart(cfg).nodes.length,
  };
}

describe("a redraw is drawn ten shapes a sync, on the slide the view moved away from too", () => {
  for (const picture of [false, true]) {
    const what = picture ? "Explode of a picture chart" : "Update of a grouped chart";

    it(`${what}: on a host that never answers more than ten, the chart is redrawn`, async () => {
      const r = await run({ picture, host: "stalls-over-ten" });
      expect(Math.max(...r.sizes), "a sync was handed more than ten shapes").toBeLessThanOrEqual(10);
      expect(r.note).not.toMatch(/did not respond|stopped answering|drawn as a picture|still on the slide/i);
      expect(r.oldGone, "the old chart is still on the slide").toBe(true);
      expect(r.added, "the new chart did not land whole").toBeGreaterThanOrEqual(r.nodes - 2);
    }, 60000);

    it(`${what}, control: a healthy host gets the same batches and the same kind of note`, async () => {
      const r = await run({ picture, host: "healthy" });
      expect(Math.max(...r.sizes)).toBeLessThanOrEqual(10);
      expect(r.note).not.toMatch(/did not respond|stopped answering|drawn as a picture|still on the slide/i);
      expect(r.oldGone).toBe(true);
      expect(r.added).toBeGreaterThanOrEqual(r.nodes - 2);
    }, 60000);
  }
});

/**
 * Real PowerPoint for the web, 2026-12-28: an Update of a pie of three slices ended after 45 s at "drawing shapes 1-22 of 46", four of
 * four, on a slide of two charts. A slice went to the host whole, as one step of 22 shapes.
 */
describe("no chart sends the host more than ten shapes a sync, and the first sync has three", () => {
  it.each(CHART_KINDS.map(({ kind }) => kind))("%s", async (kind) => {
    const slideId = `of-${kind}`; // a slide of its own: a slide that was timed starts from its measured pace
    const slide = makeSlide(slideId);
    const ctx = installHost([slide]) as { sync: <T>(v?: T) => Promise<T> };
    const { insertSceneIntoSlide } = await import("../src/render/powerpoint");
    const scene = buildChart(sampleConfig(kind));
    const sizes = watchBatches(ctx, [slide]);
    await insertSceneIntoSlide(scene, { slideId, left: 20, top: 20 });
    const drawn = sizes.filter((n) => n > 0);
    expect(drawn[0]).toBeLessThanOrEqual(3);
    expect(maxOf(drawn)).toBeLessThanOrEqual(10);
    expect(drawn.reduce((a, b) => a + b, 0)).toBeGreaterThanOrEqual(estimateOfficeShapes(scene));
  });
});

describe("there is one batch size", () => {
  it("the public surface has no second constant for an off-screen slide", async () => {
    const R = (await import("../src/render/powerpoint")) as Record<string, unknown>;
    const S = (await import("../src/render/render-shapes")) as Record<string, unknown>;
    expect(R.SHAPES_PER_SYNC).toBe(10);
    for (const name of ["OFFSCREEN_BATCH", "SHAPES_PER_SYNC_OFFSCREEN"]) {
      expect(R[name], `${name} came back on powerpoint.ts`).toBeUndefined();
      expect(S[name], `${name} came back on render-shapes.ts`).toBeUndefined();
    }
  });
});
