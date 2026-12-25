// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

/**
 * A BLANK SLIDE THE ADD-IN ADDED TO LOOK AWAY, AND COULD NOT TAKE BACK OUT, IS SAID.
 *
 * `withSlideDeselected` adds a temporary slide on a one-slide deck, parks the view on it, and deletes it in a `finally`. When the
 * delete was not confirmed it only wrote a console.warn: the user never learned their deck had a blank slide more (observed
 * once in two stalled Explodes on PowerPoint for the web, 2026-12-22). The pane's action guard now says so in the note of whatever
 * action it was, beside its own result or error, and never says where the slide is unless the deck's listing showed it last.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseSlideDelete = false;
  faults.groupHidesChildren = false;
});

const STRAY = /A blank slide the add-in used while drawing could not be removed/;
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

async function act(o: { slides: number; picture: boolean; refuse: boolean; failDraw?: boolean }) {
  const slides = Array.from({ length: o.slides }, (_, i) => makeSlide(`s${i + 1}`));
  const ctx = installHost(slides, [], slides[0]) as { presentation: { setSelectedSlides(ids: string[]): void } };
  faults.groupHidesChildren = true;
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
  // The fake has no view of its own: give it one the redraw can look away from and come back to (as office-render.test.ts does).
  const view = { selected: ["s1"] };
  const p = ctx.presentation as unknown as Record<string, unknown>;
  const picked = (i: number) => ({ id: view.selected[i], load() {}, isNullObject: false });
  p.getSelectedSlides = () => ({
    items: view.selected.map((id) => ({ id })),
    load() {},
    getItemAt: picked,
    getItemOrNullObject: picked,
  });
  p.setSelectedSlides = (ids: string[]) => {
    view.selected = [...ids];
  };
  faults.refuseSlideDelete = o.refuse;
  if (o.failDraw) {
    let pushes = 0;
    const realPush = sl.created.push.bind(sl.created);
    (sl.created as unknown as { push: (...a: unknown[]) => number }).push = (...a) => {
      if (++pushes === 3) throw new Error("GeneralException: the host refused a queued command");
      return realPush(...(a as never[]));
    };
  }
  if (o.picture) {
    const EX = await import("../src/taskpane/explode");
    (sl as unknown as { setSelectedShapes(ids: string[]): void }).setSelectedShapes([target.shapeId]);
    await guard(() => EX.doExplode())();
  } else {
    const UP = await import("../src/taskpane/update-chart");
    const next = JSON.parse(JSON.stringify(cfg));
    next.title = "B";
    next.width = (cfg.width ?? 480) - 20;
    await guard(() => UP.updateChartOnSlide(next, target as never, { width: next.width, height: 300 }))();
  }
  // The charts on the slide, by the title in their settings: the old one is "A", the redraw's would be "B".
  const charts = (sl.created as { deleted?: boolean; tagStore?: Map<string, string> }[])
    .filter((x) => !x.deleted && x.tagStore?.get("POWERCHART_CONFIG"))
    .map((x) => (JSON.parse(x.tagStore!.get("POWERCHART_CONFIG")!) as { title: string }).title);
  return { note: $("host-note").textContent ?? "", cls: $("host-note").className, deck: slides.length, charts };
}

describe("a one-slide deck whose scratch slide would not go", () => {
  for (const picture of [false, true]) {
    const what = picture ? "Explode" : "Update";
    it(`${what}: says the blank slide, and that it is the last slide, in the error colour`, async () => {
      const { note, cls } = await act({ slides: 1, picture, refuse: true });
      expect(note).toMatch(STRAY);
      expect(note).toMatch(/It is the last slide; delete it by hand\./);
      expect(cls).toContain("status-err");
    }, 60000);

    it(`${what}: a failed redraw says its own error AND the blank slide`, async () => {
      const { note, charts } = await act({ slides: 1, picture, refuse: true, failDraw: true });
      // The new chart is drawn beside the old one, so a draw that fails leaves the old chart whole, and the note says so. An Update
      // that ends with the old chart as it was says only that; an Explode adds the failure's own message in front of it.
      if (picture) expect(note).toMatch(/^Failed: /);
      expect(note).toMatch(
        picture
          ? /\. The chart on the slide is as it was\./
          : /Nothing was changed: the chart on the slide is as it was\./,
      );
      expect(note).toMatch(STRAY);
      expect(charts, "the old chart is the only chart on the slide").toEqual(["A"]);
    }, 60000);

    it(`${what}, control: a host that takes the delete says nothing about a blank slide`, async () => {
      const { note, cls } = await act({ slides: 1, picture, refuse: false });
      expect(note).not.toMatch(/blank slide/);
      expect(cls).not.toMatch(/status-err/);
    }, 60000);

    it(`${what}, control: a two-slide deck needs no scratch slide, so there is nothing to say`, async () => {
      const { note } = await act({ slides: 2, picture, refuse: true });
      expect(note).not.toMatch(/blank slide/);
    }, 60000);
  }
});

describe("the guard says it for any action, with or without a position", () => {
  it("a leftover is appended to the note of an action that did not touch the slide at all", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { createGuard } = await import("../src/taskpane/action-guard");
    const { noteStrayScratchSlide } = await import("../src/render/scratch-leftover");
    const guard = createGuard(document.createElement("button"));
    noteStrayScratchSlide(false);
    await guard(async () => {})();
    expect($("host-note").textContent).toMatch(/could not be removed; delete it by hand\./);
    expect($("host-note").textContent).not.toMatch(/last slide/);
    // Said once: the next action has nothing to add.
    await guard(async () => {})();
    expect($("host-note").textContent).not.toMatch(/blank slide/);
  });

  it("several are counted, and none is given a position", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { createGuard } = await import("../src/taskpane/action-guard");
    const { noteStrayScratchSlide } = await import("../src/render/scratch-leftover");
    const guard = createGuard(document.createElement("button"));
    noteStrayScratchSlide(true);
    noteStrayScratchSlide(true);
    await guard(async () => {
      throw new Error("boom");
    })();
    expect($("host-note").textContent).toMatch(/^Failed: boom/);
    expect($("host-note").textContent).toMatch(
      /2 blank slides the add-in used while drawing could not be removed; delete them by hand\./,
    );
  });
});
