// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import {
  insertSceneIntoSlide,
  isStopped,
  listChartsInDeck,
  requestStop,
  resetStop,
  untouchedOf,
  updateChartsInSlides,
  deleteShapesById,
} from "../src/render/powerpoint";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";
import { settleTiming } from "../src/render/draw-first";
import { setTracing, traceLog } from "../src/core/trace";
import { faults, installHost, makeSlide, type FakeShape, type FakeSlide } from "./helpers/office-host";

/**
 * A DELETE THE HOST LISTS LATE IS NOT A DELETE IT IGNORED.
 *
 * Live, 2026-12-23 (trace h2, 303.8 to 304.6 s, chart G1): a draw stalled at shapes 36-40 of 40, the sweep proved all 40 shapes the
 * draw's and deleted them, and 0.3 s later the same sweep read the slide again: "the host ignored the delete of wreckage, asked 40,
 * stayed 40", and the note said "The partly drawn chart remains on the slide (40 of its shapes could not be removed)". A read minutes
 * later showed only the old chart on the slide: the delete had worked and the listing lagged it.
 *
 * `faults.deleteListsLate` makes the listing do that. A shape is "still there" only when the patient reads (the draw's own schedule)
 * all say so, a Stop ends the wait and the note says "may remain", and a delete the host really ignores is still said.
 */
afterEach(() => {
  faults.stallNextDrawBatch = false;
  faults.deleteListsLate = 0;
  faults.refuseShapeDelete = false;
  _setBatchTimeoutForTest(45_000);
  resetStop();
  setTracing(false);
  vi.unstubAllGlobals();
});

beforeEach(() => {
  settleTiming.pauses = [0, 1, 1, 1, 1, 1];
});

const clone = <T>(v: T): T => JSON.parse(JSON.stringify(v));
const live = (slide: FakeSlide): FakeShape[] => slide.created.filter((s) => !s.deleted && s.type !== "group");
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

/** A chart whose redraw's first batch stalls and lands late, so the failed draw leaves ten shapes the sweep has to take away. */
async function stalledRedraw(o: { stopAfterMs?: number; lag?: number } = {}) {
  const from = clone(sampleConfig("stacked")) as ChartConfig;
  const to = clone(from);
  for (const s of to.data.series) s.values = s.values.map((v) => Math.round((v ?? 0) * 0.8));
  const slide = makeSlide("s1");
  installHost([slide], [], slide, () => true);
  await insertSceneIntoSlide(buildChart(from), { tagData: JSON.stringify(from), left: 60, top: 90 });
  const target = (await listChartsInDeck()).charts[0].target;
  const before = live(slide).length;
  // A real resize, so the in-place route declines and the chart is redrawn.
  for (const k of (slide.created.find((s) => s.type === "group")!.grouped as FakeShape[]).filter((m) => !m.deleted)) {
    k.width *= 1.5;
    k.height *= 1.5;
  }
  faults.stallNextDrawBatch = true;
  faults.deleteListsLate = o.lag ?? 0;
  _setBatchTimeoutForTest(15);
  setTracing(true);
  if (o.stopAfterMs !== undefined) setTimeout(requestStop, o.stopAfterMs);
  let error: unknown;
  try {
    await updateChartsInSlides([{ scene: buildChart(to), target, opts: { tagData: JSON.stringify(to) } }], (_i, e) => {
      error = e;
    });
  } catch (e) {
    error = e;
  }
  await sleep(300);
  return { slide, before, error };
}

const ignoredTrace = () => traceLog().entries.some((e) => e.message === "the host ignored the delete of wreckage");

/** `lag`: how many listing reads still show a deleted shape. Armed AFTER the host is installed (installing resets every fault). */
async function onASlide(lag = 0) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, () => true);
  const cfg = clone(sampleConfig("clustered")) as ChartConfig;
  faults.refuseGroups = 100000;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20, slideId: "s1" });
  faults.refuseGroups = 0;
  faults.deleteListsLate = lag;
  return { slide, ids: live(slide).map((x) => String(x.id)) };
}

describe("a sweep whose first listing still shows the shapes it deleted", () => {
  it("waits for the listing: the shapes are gone, nothing is reported as stayed", async () => {
    const { slide, before, error } = await stalledRedraw({ lag: 3 });
    expect(live(slide).length, "shapes of the failed draw remain").toBeLessThanOrEqual(before);
    expect(ignoredTrace(), "a listing that lagged a delete was called an ignored delete").toBe(false);
    expect(untouchedOf(error)?.stayed, "the note would say shapes could not be removed").toBeUndefined();
  }, 30_000);

  it("control: a host that really ignores the delete still says the shapes stayed", async () => {
    const { slide, ids } = await onASlide();
    faults.refuseShapeDelete = true;
    setTracing(true);
    const report = { unconfirmed: 0 };
    const swept = await deleteShapesById("s1", ids, report);
    faults.refuseShapeDelete = false;
    expect(live(slide), "precondition: the host ignored every delete").toHaveLength(ids.length);
    expect(swept).toBe(0);
    expect(report.unconfirmed, "an ignored delete was called unconfirmed").toBe(0);
    expect(ignoredTrace(), "an ignored delete was not said").toBe(true);
  }, 30_000);

  it("waits for a lagging listing: every shape is gone, none is said to have stayed", async () => {
    const { slide, ids } = await onASlide(3);
    setTracing(true);
    const report = { unconfirmed: 0 };
    const swept = await deleteShapesById("s1", ids, report);
    expect(live(slide)).toHaveLength(0);
    expect(swept).toBe(ids.length);
    expect(report.unconfirmed).toBe(0);
    expect(ignoredTrace(), "a listing that lagged a delete was called an ignored delete").toBe(false);
  }, 30_000);

  it("a Stop ends the wait: the shapes MAY remain, they are not said to be stuck", async () => {
    settleTiming.pauses = [0, 400, 400, 400, 400, 400];
    const { slide, ids } = await onASlide(1000);
    setTracing(true);
    setTimeout(requestStop, 100);
    const report = { unconfirmed: 0 };
    const at = Date.now();
    const swept = await deleteShapesById("s1", ids, report);
    expect(Date.now() - at, "the wait went on after the Stop").toBeLessThan(1200);
    expect(ignoredTrace(), "a Stop pressed during the wait was reported as an ignored delete").toBe(false);
    if (process.env.HALF_DEBUG)
      console.log(
        "R",
        swept,
        report,
        ids.length,
        live(slide).length,
        JSON.stringify(settleTiming.pauses),
        traceLog()
          .entries.map((e) => e.message)
          .join(" / "),
      );
    expect(swept + report.unconfirmed, "every shape is either gone or said to be unconfirmed").toBe(ids.length);
    expect(report.unconfirmed).toBeGreaterThan(0);
    expect(live(slide)).toHaveLength(0);
  }, 30_000);
});

describe("a redraw whose old chart's delete is listed late", () => {
  it("waits for the listing and does not call the old chart's shapes stuck", async () => {
    const from = clone(sampleConfig("stacked")) as ChartConfig;
    const to = clone(from);
    for (const s of to.data.series) s.values = s.values.map((v) => Math.round((v ?? 0) * 0.8));
    const slide = makeSlide("s1");
    installHost([slide], [], slide, () => true);
    await insertSceneIntoSlide(buildChart(from), { tagData: JSON.stringify(from), left: 60, top: 90 });
    const target = (await listChartsInDeck()).charts[0].target;
    for (const k of (slide.created.find((s) => s.type === "group")!.grouped as FakeShape[]).filter((m) => !m.deleted)) {
      k.width *= 1.5;
      k.height *= 1.5;
    }
    faults.deleteListsLate = 3;
    setTracing(true);
    await updateChartsInSlides([{ scene: buildChart(to), target, opts: { tagData: JSON.stringify(to) } }]);
    expect(
      traceLog().entries.some((e) => e.message.startsWith("the old chart's shapes are still listed after the delete")),
      "a lagging listing was taken for an ignored delete",
    ).toBe(false);
    expect(live(slide).length, "the old chart's shapes are still on the slide").toBeLessThanOrEqual(41);
  }, 30_000);
});
