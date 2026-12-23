// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide, userClicksShape, type FakeShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A RUN WHOSE WORK LANDED IS NOT A FAILED RUN BECAUSE ITS CLOSING SYNC WAS REFUSED.
 *
 * Real PowerPoint for the web, 2026-12-23: an Explode and an Update of a picture chart had put the new chart on the slide, and the run's
 * own closing sync (the one Office.js makes to carry the callback's result out) was rejected with `InvalidParam passed to GetItem(id)`,
 * code 5010. The caller read the rejection as a failed redraw: Explode ended "Failed" / "PowerPoint stopped answering" over a finished
 * chart, and the picture Update believed the draw had stalled and REPLACED THE SLIDE (losing notes and animations), the chart coming back
 * as shapes at the centre. `faults.closingSyncRefused` is that host. `ppRun` keeps a callback's result when that one refusal comes
 * after it; a rejection BEFORE the result (the callback throws), or any other error, is thrown as ever.
 */
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    // The fake cannot tell a picture from shapes by its fill; the question is not under test here.
    anchorIsPicture: async () => true,
    readChartShapes: async () => ({ isGroup: false }) as never,
  };
});
vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () =>
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
}));

afterEach(() => {
  faults.closingSyncRefused = false;
  faults.selectedSlidesLoadable = false;
});

const live = (s: FakeShape) => !s.deleted;
const note = () => $("host-note").textContent ?? "";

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
  const insert = (c: object, extra: object = {}) =>
    R.insertSceneIntoSlide(buildChart(c as never), {
      tagData: JSON.stringify(c),
      slideId: "s1",
      left: 60,
      top: 90,
      ...extra,
    });
  return { R, slides, cfg, insert };
}

describe("a run whose work landed, and whose closing sync is refused", () => {
  it("Insert: the chart is returned, not thrown away", async () => {
    const { slides, cfg, insert } = await setup();
    faults.closingSyncRefused = "writes";
    const target = await insert(cfg);
    faults.closingSyncRefused = false;
    expect(target?.shapeId, "the insert threw or lost its target").toBeTruthy();
    expect(slides[0].created.some(live)).toBe(true);
  }, 60000);

  it("Update of a picture chart: the slide is not swapped for a rebuilt one, and the chart stays a picture where it was", async () => {
    const { R, slides, cfg, insert } = await setup();
    const picture = { ...cfg, render: "image" };
    const target = (await insert(picture, { pictureBase64: "iVBORw0KGgo=" }))!;
    const next = { ...picture, title: "B" };
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    const slideBefore = slides[0];
    faults.closingSyncRefused = "writes";
    await updateChartOnSlide(next as never, target, { width: 480, height: 300 }).catch(() => undefined);
    faults.closingSyncRefused = false;
    await sleep(50);
    expect(note(), "the pane took a landed redraw for a stall").not.toMatch(
      /Rebuilt that slide|Failed|stopped answering/i,
    );
    expect(
      slides.includes(slideBefore) && !(slides[0] as { deleted?: boolean }).deleted,
      "the slide was replaced",
    ).toBe(true);
    expect(slides.length, "a slide was added by a swap").toBe(2);
    void R;
  }, 60000);

  it("Explode: ends with the ordinary success note", async () => {
    const { R, cfg, insert } = await setup();
    faults.selectedSlidesLoadable = true;
    const picture = { ...cfg, render: "image" };
    const target = (await insert(picture, { pictureBase64: "iVBORw0KGgo=" }))!;
    userClicksShape(target.shapeId);
    faults.closingSyncRefused = "writes";
    $("explode").click();
    for (let i = 0; i < 1200 && !/Exploded|Failed|stopped answering/i.test(note()); i++) await sleep(10);
    faults.closingSyncRefused = false;
    await sleep(100);
    expect(note()).toMatch(/Exploded to native shapes/);
    expect(note()).not.toMatch(/stopped answering|Failed|\bholds\b/i);
    void R;
  }, 60000);

  it("Same scale: every chart's target comes back", async () => {
    const { R, cfg, insert } = await setup();
    const target = (await insert(cfg))!;
    faults.closingSyncRefused = "writes";
    const out = await R.updateChartsInSlides([
      { scene: buildChart({ ...cfg, title: "B" }), target, opts: { tagData: JSON.stringify({ ...cfg, title: "B" }) } },
    ]);
    faults.closingSyncRefused = false;
    expect(out[0]?.shapeId, "no target came back").toBeTruthy();
  }, 60000);

  it("control: a callback that fails BEFORE it has a result is still a failure", async () => {
    await setup();
    const { ppRun } = await import("../src/render/host-run");
    faults.closingSyncRefused = true;
    await expect(
      ppRun(async () => {
        throw new Error("InvalidParam passed to GetItem(id)");
      }),
    ).rejects.toThrow(/GetItem/);
    faults.closingSyncRefused = false;
  });

  it("control: any other rejection of the closing sync is still thrown", async () => {
    await setup();
    const { ppRun } = await import("../src/render/host-run");
    faults.closingSyncRefused = true;
    // The fake refuses with the 5010 words only; a different error from the callback's own sync is not excused.
    await expect(
      ppRun(async (ctx) => {
        await ctx.sync();
        throw new Error("GeneralException");
      }),
    ).rejects.toThrow(/GeneralException/);
    faults.closingSyncRefused = false;
  });
});
