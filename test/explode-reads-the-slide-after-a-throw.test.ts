// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import {
  failSyncsOn,
  trips,
  faults,
  hostSlideSize,
  installHost,
  makeSlide,
  type FakeShape,
} from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";
import { CHART_DRAW_TAG } from "../src/render/chart-tags";

/**
 * Explode that throws AFTER its redraw started, and Explode with nothing selected.
 *
 * Live, 2026-12-23 (PowerPoint for the web, traces ex2 and ex3): the rebuilt chart was on the slide, whole and grouped, the old picture
 * deleted, and the pane said "PowerPoint stopped answering before Explode finished. The slide now holds 1 shapes; the rebuilt chart is 40 of
 * them if it all landed." The host had not stopped answering (the error was a refused `GetItem(id)`), the count was a group counted as one
 * shape, and the chart was there. The note now decides from a fresh read of the deck: a whole rebuilt chart is a success.
 */
type Real = typeof import("../src/render/powerpoint");
const mode = {
  noOccupancy: false,
  after: null as null | ((real: Real, args: Parameters<Real["updateChartInSlide"]>) => Promise<unknown>),
};
vi.mock("../src/render/powerpoint", async (orig) => {
  const real = await orig<Real>();
  return {
    ...real,
    slideOccupancy: (...args: Parameters<Real["slideOccupancy"]>) =>
      mode.noOccupancy ? Promise.resolve(new Map<string, number>()) : real.slideOccupancy(...args),
    updateChartInSlide: (...args: Parameters<Real["updateChartInSlide"]>) =>
      mode.after ? mode.after(real, args) : real.updateChartInSlide(...args),
  };
});

afterEach(() => {
  mode.after = null;
  mode.noOccupancy = false;
  faults.refuseGroups = 0;
  vi.unstubAllGlobals();
});

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const REFUSED = "InvalidParam passed to GetItem(id) | code=5010 | debugInfo={}";
const live = (s: FakeShape) => !s.deleted;

async function pictureChart(selected: boolean) {
  const slides = [makeSlide("s1")];
  const ctx = installHost(slides, [], slides[0]) as { presentation: { setSelectedSlides(ids: string[]): void } };
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered")));
  cfg.title = "A";
  cfg.render = "image";
  const target = (await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 20,
    top: 20,
    pictureBase64: PNG,
  })) as { shapeId: string; slideId: string };
  ctx.presentation.setSelectedSlides(["s1"]);
  if (selected)
    (slides[0] as unknown as { setSelectedShapes(ids: string[]): void }).setSelectedShapes([target.shapeId]);
  return { sl: slides[0], target, cfg };
}

async function explode() {
  const { createGuard } = await import("../src/taskpane/action-guard");
  const EX = await import("../src/taskpane/explode");
  await createGuard(document.createElement("button"))(EX.doExplode, EX.paneAtPress)();
  return $("host-note").textContent ?? "";
}

describe("an Explode that threw after the redraw started reads the slide before it speaks", () => {
  it("says it worked when the rebuilt chart is whole, and not that PowerPoint stopped answering", async () => {
    const { sl, target } = await pictureChart(true);
    mode.after = async (real, args) => {
      await real.updateChartInSlide(...args);
      throw new Error(REFUSED);
    };
    const text = await explode();
    expect(text).toBe("Exploded to native shapes — press Update chart to change them on the slide.");
    expect($("host-note").className, "a success is not red").not.toMatch(/err/);
    expect(text).not.toMatch(/stopped answering|shapes;|1 shapes/);
    expect(sl.created.find((s) => s.id === target.shapeId)!.deleted, "the picture is gone").toBe(true);
  }, 60000);

  it("says the picture is still there, nothing else, when nothing of the new chart landed", async () => {
    const { sl, target } = await pictureChart(true);
    mode.after = async () => {
      throw new Error(REFUSED);
    };
    const text = await explode();
    expect(text).toBe("Explode did not finish and nothing was changed: the picture is still on the slide. Try again.");
    expect(text, "a refusal is not the host going quiet").not.toMatch(/stopped answering/);
    expect(live(sl.created.find((s) => s.id === target.shapeId)!)).toBe(true);
  }, 60000);

  it("says PowerPoint stopped answering only when the error was the host not answering", async () => {
    await pictureChart(true);
    mode.after = async () => {
      throw new Error("reading the slide did not respond while the redraw was running");
    };
    const text = await explode();
    expect(text).toMatch(
      /^PowerPoint stopped answering before Explode finished\. Explode did not finish and nothing was changed: the picture is still on the slide/,
    );
  }, 60000);

  it("says the picture is gone and the new chart is not there when both are missing", async () => {
    const { sl, target } = await pictureChart(true);
    mode.after = async () => {
      sl.created.find((s) => s.id === target.shapeId)!.deleted = true;
      throw new Error(REFUSED);
    };
    const text = await explode();
    expect(text).toMatch(
      /^Explode did not finish: the picture is no longer on the slide and the rebuilt chart is not there either\./,
    );
    expect(text).toMatch(/Undo \(Ctrl\+Z\)/);
  }, 60000);

  it("counts a partly landed chart in the singular and the plural, never '1 shapes'", async () => {
    for (const [keep, expected] of [
      [1, /only 1 of the rebuilt chart's \d+ shapes is on the slide/],
      [5, /only 5 of the rebuilt chart's \d+ shapes are on the slide/],
    ] as const) {
      const { sl } = await pictureChart(true);
      const before = sl.created.length;
      mode.after = async (real, args) => {
        await real.updateChartInSlide(...args);
        const group = sl.created.slice(before).find((s) => live(s) && s.type === "group") as unknown as {
          grouped: unknown[];
        };
        group.grouped = group.grouped.slice(0, keep);
        throw new Error(REFUSED);
      };
      const text = await explode();
      expect(text, `kept ${keep}`).toMatch(expected);
      expect(text).not.toMatch(/1 shapes/);
    }
  }, 60000);
});

describe("Explode with nothing selected explodes the chart the pane is editing", () => {
  it("reads the pane's chart by id and nonce, and explodes it", async () => {
    const { sl, target } = await pictureChart(false);
    const { state } = await import("../src/taskpane/pane-state");
    const R = await import("../src/render/powerpoint");
    const nonce = sl.created.find((x) => x.id === target.shapeId)!.tagStore.get(CHART_DRAW_TAG);
    const found = (await R.loadChartFromTarget({ slideId: "s1", shapeId: target.shapeId, left: 20, top: 20, nonce }))!;
    expect(found, "the read by id found no chart").toBeTruthy();
    state.editTarget = found.target;
    const text = await explode();
    expect(text).toBe("Exploded to native shapes — press Update chart to change them on the slide.");
    expect(sl.created.find((s) => s.id === target.shapeId)!.deleted).toBe(true);
  }, 60000);

  it("keeps the old message when the pane holds no chart", async () => {
    await pictureChart(false);
    const { state } = await import("../src/taskpane/pane-state");
    state.editTarget = null;
    expect(await explode()).toBe("Select an inserted chart first — Explode re-draws it as native shapes.");
  }, 60000);

  it("does not take a chart that only shares the pane target's id: the nonce must match", async () => {
    const { sl, target } = await pictureChart(false);
    const R = await import("../src/render/powerpoint");
    const nonce = sl.created.find((x) => x.id === target.shapeId)!.tagStore.get(CHART_DRAW_TAG);
    const mine = (await R.loadChartFromTarget({ slideId: "s1", shapeId: target.shapeId, left: 20, top: 20, nonce }))!;
    expect(mine.target.nonce, "precondition: the chart carries a draw nonce").toBeTruthy();
    expect(await R.loadChartFromTarget({ ...mine.target, nonce: "somebody-else" })).toBeNull();
    expect(await R.loadChartFromTarget({ ...mine.target, shapeId: "999" })).toBeNull();
    // A target with no nonce is a legacy chart: a shape that holds a draw tag is not it.
    expect(await R.loadChartFromTarget({ ...mine.target, nonce: undefined })).toBeNull();
  }, 60000);

  it("says nothing was changed when it was refused at the reads before the redraw", async () => {
    const { sl, target } = await pictureChart(true);
    failSyncsOn.add(trips.syncs + 1);
    const text = await explode();
    failSyncsOn.clear();
    expect(text).toMatch(/^Failed: .*Nothing was changed\./);
    expect(live(sl.created.find((s) => s.id === target.shapeId)!), "the picture is still there").toBe(true);
  }, 60000);

  it("does not say the rebuilt chart is not there when the slide would not say what it holds", async () => {
    const { sl, target } = await pictureChart(true);
    mode.noOccupancy = true;
    mode.after = async () => {
      sl.created.find((s) => s.id === target.shapeId)!.deleted = true;
      throw new Error(REFUSED);
    };
    const text = await explode();
    expect(text).toMatch(/PowerPoint would not say what the slide holds/);
    expect(text).not.toMatch(/rebuilt chart is not there either/);
  }, 60000);
});
