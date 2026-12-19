// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartInSlide,
  wreckageOf,
} from "../src/render/powerpoint";
import { sweepWreckage } from "../src/taskpane/failed-draw";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { faults, failSyncsOn, installHost, makeSlide, trips } from "./helpers/office-host";

/**
 * A DRAW THE HOST FAILS AFTER COMMITTING SHAPES IT WILL NOT NAME LEFT THEM ON THE SLIDE, SILENTLY.
 *
 * With `faults.refuseShapeIdLoads = 1` the host answers `InvalidParam passed to GetItem(id)` (5010)
 * to the first batch's id read. The batch's ten shapes are on the slide and the draw has no id for any
 * of them, so the sweep of a failed Insert (`if (!ids.length) return`) returned at once: ten loose
 * shapes and an error that said nothing about them. An Update, which had already deleted the old chart,
 * reported `strayIds: []` for a slide holding ten, and the pane said "removed and not redrawn" over them.
 *
 * The sweep now names the shapes the draw added by the slide's own listing against what it held before
 * the draw, and says so when it still cannot.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseShapeIdLoads = 0;
  failSyncsOn.clear();
});

const cfg: ChartConfig = { ...sampleConfig("clustered"), title: "t0" };
const live = (slide: ReturnType<typeof makeSlide>) => slide.created.filter((s) => !s.deleted);
const message = (err: unknown) => (err as Error).message;

describe("a failed draw whose shapes the host will not name", () => {
  it("Insert takes the committed shapes back by the slide's own listing", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.refuseShapeIdLoads = 1;
    const err = await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 }).then(
      () => undefined,
      (e: unknown) => e,
    );
    faults.refuseShapeIdLoads = 0;
    expect(err, "the draw was meant to fail").toBeTruthy();
    expect(live(slide).length, "a failed Insert left the first batch's shapes on the slide").toBe(0);
  });

  it("Insert never sweeps a shape the slide held before the draw", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const keep = await insertSceneIntoSlide(buildChart({ ...cfg, title: "kept" }), {
      tagData: "{}",
      left: 400,
      top: 300,
    });
    const before = live(slide).length;
    faults.refuseShapeIdLoads = 1;
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 }).catch(
      () => undefined,
    );
    faults.refuseShapeIdLoads = 0;
    expect(keep).toBeTruthy();
    expect(live(slide).length, "the earlier chart's shapes are all still there, and nothing of the failed one").toBe(
      before,
    );
  });

  it("Insert says how many shapes remain when it could not tell which they were", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.refuseShapeIdLoads = 1;
    // The listing taken before the draw is the first sync of the run: refuse it, and the sweep has
    // neither a baseline nor an id to go by.
    failSyncsOn.add(trips.syncs + 1);
    const err = await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 }).then(
      () => undefined,
      (e: unknown) => e,
    );
    faults.refuseShapeIdLoads = 0;
    failSyncsOn.clear();
    expect(live(slide).length, "the first batch is still on the slide in this scenario").toBeGreaterThan(0);
    expect(message(err), "shapes remain and the error says nothing").toMatch(
      /\d+ shapes? from the failed draw remains? on the slide/,
    );
  });

  it("Update's wreckage names the shapes of the failed redraw, so the pane sweeps them", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
    const found = (await listChartsInDeck()).charts[0];
    const c2: ChartConfig = { ...cfg, title: "t1", width: 600 };
    faults.refuseShapeIdLoads = 1;
    const err = await updateChartInSlide(buildChart(c2), found.target, { tagData: JSON.stringify(c2) }).then(
      () => undefined,
      (e: unknown) => e,
    );
    faults.refuseShapeIdLoads = 0;
    const w = wreckageOf(err);
    expect(w, "the old chart was deleted, so the error carries wreckage").toBeTruthy();
    const onSlide = live(slide);
    expect(
      onSlide.some((s) => s.tagStore.has(CHART_TAG)),
      "the old chart is gone",
    ).toBe(false);
    expect(w!.strayIds.sort(), "strayIds names exactly what the failed redraw left").toEqual(
      onSlide.map((s) => s.id).sort(),
    );
    expect(w!.strayIds.length).toBeGreaterThan(0);
  });

  it("the pane's sweep removes what the wreckage names and says what it could not name", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
    const found = (await listChartsInDeck()).charts[0];
    faults.refuseShapeIdLoads = 1;
    const err = await updateChartInSlide(buildChart({ ...cfg, title: "t1", width: 600 }), found.target, {
      tagData: JSON.stringify({ ...cfg, title: "t1", width: 600 }),
    }).then(
      () => undefined,
      (e: unknown) => e,
    );
    faults.refuseShapeIdLoads = 0;
    await sweepWreckage(err, wreckageOf(err)!);
    expect(live(slide).length, "the pane's sweep left the failed redraw on the slide").toBe(0);
    const stub = new Error("host refused");
    await sweepWreckage(stub, { slideId: "s1", at: { left: 0, top: 0 }, strayIds: [], unidentified: 7 });
    expect(stub.message).toMatch(/Up to 7 shapes from the failed draw remain on the slide/);
  });
});
