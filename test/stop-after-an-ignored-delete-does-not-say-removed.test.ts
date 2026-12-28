// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A host that IGNORES `delete()` throws nothing, so a Stop (or a stall) must not print "the chart was removed and not redrawn. Undo
 * restores it" over a slide that still holds the old chart. Update, Explode and Same Scale all reach the one redraw and the one note.
 *
 * The delete comes LAST, after the new chart is whole, so a Stop mid-redraw never follows a delete: the old chart is whole, the note
 * says the chart is as it was, and no sentence says "removed" or offers an Undo. What a host that ignores delete() does at the delete of
 * the old chart is run in `failed-redraw-unverified-delete-is-not-removed`.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseShapeDelete = false;
  faults.refuseGroups = 0;
  faults.groupHidesChildren = false;
});

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

async function host(picture: boolean) {
  const slides = [makeSlide("s1")];
  const ctx = installHost(slides, [], slides[0]) as { presentation: { setSelectedSlides(ids: string[]): void } };
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
  cfg.title = "A";
  if (picture) cfg.render = "image";
  const target = (await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 20,
    top: 20,
    ...(picture ? { pictureBase64: PNG } : {}),
  })) as { shapeId: string };
  return { slides, ctx, cfg, R, target };
}

/** Press Stop on the third shape the redraw creates, with the host ignoring every delete; return the pane's note. */
async function stopMidRedraw(picture: boolean) {
  const { slides, ctx, cfg, R, target } = await host(picture);
  const sl = slides[0];
  const { createGuard } = await import("../src/taskpane/action-guard");
  const guard = createGuard(document.createElement("button"));
  const oldAnchor = sl.created.find((s) => s.id === target.shapeId)!;
  faults.refuseShapeDelete = true;
  let pushes = 0;
  const realPush = sl.created.push.bind(sl.created);
  (sl.created as unknown as { push: (...a: unknown[]) => number }).push = (...a) => {
    if (++pushes === 3) R.requestStop();
    return realPush(...(a as never[]));
  };
  if (picture) {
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
  await sleep(30);
  return { text: $("host-note").textContent ?? "", oldAnchor };
}

describe("a Stop mid-redraw on a host that ignores delete()", () => {
  for (const [what, picture] of [
    ["Update of a grouped chart", false],
    ["Explode of a picture chart", true],
  ] as const)
    it(`${what} says the old chart is as it was, and what of the half-drawn chart the host kept`, async () => {
      const { text, oldAnchor } = await stopMidRedraw(picture);
      expect(oldAnchor.deleted, "the old chart's anchor shape is still on the slide").toBeFalsy();
      expect(text).toMatch(
        // CHANGED (patient delete reads, trace h2): the Stop ends the sweep's wait for a lagging listing, so the shapes the first read
        // still listed are "not confirmed removed" (may remain), not "could not be removed". Same shapes, weaker claim.
        /^Stopped — the chart on the slide is as it was\. Up to \d+ shapes? from the failed draw may remain on the slide \(PowerPoint did not confirm (it was|they were) removed\)\./,
      );
      expect(text).not.toMatch(/was removed and not redrawn/);
      expect(text).not.toMatch(/Undo \(Ctrl\+Z\) restores it\./);
    }, 60000);
});
