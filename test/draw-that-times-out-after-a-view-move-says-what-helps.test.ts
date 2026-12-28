// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide, trips } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

/**
 * IDLE AFTER A HANG.
 *
 * The view-settle wait (`src/render/view-settle.ts`) keeps a call from landing straight after a view move, but it is a measured
 * margin on one machine, not a guarantee. If a draw still times out right after the add-in moved the view, nothing new is needed:
 * the note already ends with what helps ("refresh the page, then check the slide", `hostStalledHelp`) and promises no Undo, because
 * a host that stopped answering may have lost changes it had acknowledged. This pins that for the case that matters here, an Update
 * on a deck where the add-in really parked the view on another slide first, with the wait switched off as it is under the other
 * suites, and so a draw that is the first thing PowerPoint is asked after the move.
 */
const HELP = /refresh the page, then check the slide/;
const UNDO = /Undo \(Ctrl\+Z\)/;

afterEach(() => {
  faults.hostCrashesInDraw = false;
  faults.groupHidesChildren = false;
  faults.selectedSlidesLoadable = false;
});

describe("an Update whose draw timed out right after the add-in moved the view", () => {
  it("ends with what helps and promises no Undo", async () => {
    const slides = [makeSlide("s1"), makeSlide("s2")];
    installHost(slides, [], slides[0]);
    faults.groupHidesChildren = true;
    faults.selectedSlidesLoadable = true;
    hostSlideSize.cx = 12192000;
    hostSlideSize.cy = 6858000;
    await bootPane();
    const R = await import("../src/render/powerpoint");
    R._resetSlideSizeCache();
    R._setViewSettleForTest(0, 0);
    const cfg = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
    cfg.title = "A";
    const target = (await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 20,
    })) as { shapeId: string };
    const { createGuard } = await import("../src/taskpane/action-guard");
    const guard = createGuard(document.createElement("button"));
    const UP = await import("../src/taskpane/update-chart");
    (await import("../src/render/host-timing"))._setBatchTimeoutForTest(40);
    const parkedBefore = trips.slideSelects;
    faults.hostCrashesInDraw = "stale";
    const next = JSON.parse(JSON.stringify(cfg));
    next.title = "B";
    next.width = (cfg.width ?? 480) - 20;
    (await import("../src/taskpane/edit-target")).holdTarget(target as never);
    await guard(() => UP.updateChartOnSlide(next, target as never, { width: next.width, height: 300 }))();
    const note = $("host-note").textContent ?? "";
    expect(
      trips.slideSelects - parkedBefore,
      "the add-in never moved the view, so this is not the case it names",
    ).toBeGreaterThanOrEqual(1);
    // The new chart is drawn beside the old one, so the draw that never answered cost nothing: the old chart is whole on the slide.
    expect(note).toMatch(/^Nothing was changed: the chart on the slide is as it was\./);
    expect(
      slides[0].created.find((x) => x.id === target.shapeId)?.deleted,
      "the old chart is still on the slide",
    ).toBeFalsy();
    expect(note).toMatch(HELP);
    expect(note).not.toMatch(UNDO);
    // The note's own words end with the help; what follows is the diagnostic suffix ("| at=...") every failure note carries.
    expect(note, "the help is the last sentence").toMatch(
      /refresh the page, then check the slide\.( \| at=[^|]*)?\s*$/,
    );
  }, 60000);
});
