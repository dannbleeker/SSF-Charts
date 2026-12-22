// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A STOP THAT LANDS AFTER THE LAST BATCH KEEPS THE NOTE THE UPDATE POSTED.
 *
 * The chart was redrawn whole; the Stop was only noticed when the action ended. `guard` then posted the bare Stop note
 * over the Update's own, which said that the old chart's other 66 shapes were still on the slide.
 */

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
  faults.groupHidesChildren = false;
});

describe("a late Stop", () => {
  it("adds to the Update's note and does not replace it", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    faults.groupHidesChildren = true;
    hostSlideSize.cx = 12192000;
    hostSlideSize.cy = 6858000;
    const R = await import("../src/render/powerpoint");
    R._resetSlideSizeCache();
    const cfg = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
    cfg.title = "A";
    faults.refuseGroups = 100000;
    await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 20 });
    faults.refuseGroups = 0;
    await bootPane();
    for (const sh of slides[0].created as { tagStore?: Map<string, string> }[]) sh.tagStore?.delete("POWERCHART_PARTS");
    const found = (await R.listChartsInDeck()).charts[0];
    const next = JSON.parse(JSON.stringify(cfg));
    next.title = "B";
    next.width = (cfg.width ?? 480) - 20;
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    const { createGuard } = await import("../src/taskpane/action-guard");
    const guard = createGuard(document.createElement("button"));
    const R2 = await import("../src/render/powerpoint");
    const old = new Set(slides[0].created.filter((s) => !s.deleted).map((s) => s.id));
    const realPush = slides[0].created.push.bind(slides[0].created);
    let n = 0;
    (slides[0].created as unknown as { push: (...a: unknown[]) => number }).push = (...a) => {
      if (++n === 76) R2.requestStop(); // after the last of the new chart's 67 shapes: no batch is left to throw at
      return realPush(...(a as never[]));
    };
    await guard(() => updateChartOnSlide(next, found.target, { width: 480, height: 300 }))();
    await sleep(50);
    const note = $("host-note");
    const oldLeft = slides[0].created.filter((s) => !s.deleted && old.has(s.id)).length;
    const newOnes = slides[0].created.filter((s) => !s.deleted && !old.has(s.id) && s.type !== "group").length;
    expect(newOnes, "precondition: the whole new chart was drawn").toBeGreaterThan(60);
    expect(oldLeft, "precondition: the old chart's other shapes are still on the slide").toBeGreaterThan(60);
    expect(note.textContent).toContain(`The old chart's other ${oldLeft} shapes could not be identified`);
    expect(note.textContent).toMatch(/ Stopped — anything already drawn was kept\.$/);
    expect(note.className).toContain("status-err");
  }, 60000);

  it("still replaces a note that was only busy", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { createGuard } = await import("../src/taskpane/action-guard");
    const R = await import("../src/render/powerpoint");
    const { note } = await import("../src/taskpane/status");
    const guard = createGuard(document.createElement("button"));
    await guard(async () => {
      note("Working… half done", "busy");
      R.requestStop();
    })();
    expect($("host-note").textContent).toBe("Stopped — anything already drawn was kept.");
  });
});
