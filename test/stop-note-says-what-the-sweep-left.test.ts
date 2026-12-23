// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * A STOP MID-DRAW PRINTS WHAT THE SWEEP COULD NOT CLEAR.
 *
 * The sweep writes "remains on the slide (N could not be removed)" into the error's message, and a Stop prints
 * `stopNote`, not the message: with a host that ignores the cleanup delete, 30 half-drawn shapes stayed under a note
 * that said only "the chart was removed". Update, Explode and Same Scale all reach the Stop note through that error.
 *
 * The new chart is drawn BESIDE the old one now, so a Stop leaves the old chart whole and the note says nothing was changed; the shapes
 * of the half-drawn new chart that the host would not delete are still on the slide, and the note says they remain, with their count.
 */

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseShapeDelete = false;
  faults.refuseGroups = 0;
  faults.groupHidesChildren = false;
});

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
// CHANGED (patient delete reads, trace h2): the Stop is pressed BEFORE the sweep, so the sweep's wait for a lagging listing is ended by it
// and what the first read still listed is "not confirmed removed", not "could not be removed". The shapes are the same and are counted
// the same; the claim is weaker, because after a Stop nobody waited to see whether the host's listing was only late.
const REMAINS =
  /Up to \d+ shapes from the failed draw may remain on the slide \(PowerPoint did not confirm they were removed\)/;
const UNTOUCHED = /^Stopped — nothing was changed: the chart on the slide is as it was\. /;

/** Stop at the 30th new shape the host creates; from then on the host takes a delete and does nothing. */
function stopAtThirtiethShape(created: unknown[], requestStop: () => void, at = 30) {
  const realPush = created.push.bind(created);
  let n = 0;
  created.push = (...a: unknown[]) => {
    if (++n === at) {
      requestStop();
      faults.refuseShapeDelete = true;
    }
    return realPush(...a);
  };
}

async function hostWith(kind: "heatmap" | "clustered", opts: { ungrouped?: boolean; picture?: boolean } = {}) {
  const slides = [makeSlide("s1")];
  const ctx = installHost(slides, [], slides[0]) as { presentation: { setSelectedSlides(ids: string[]): void } };
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig(kind)));
  cfg.title = "A";
  if (opts.ungrouped) faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 20 });
  faults.refuseGroups = 0;
  await bootPane();
  if (opts.ungrouped)
    for (const sh of slides[0].created as { tagStore?: Map<string, string> }[]) sh.tagStore?.delete("POWERCHART_PARTS");
  // bootPane re-imports the modules: the stop flag lives in the copy the pane uses.
  return { slides, ctx, cfg, R: await import("../src/render/powerpoint") };
}

describe("the Stop note after a Stop mid-draw", () => {
  for (const ungrouped of [false, true])
    it(`Update (${ungrouped ? "ungrouped, no list" : "grouped"}) says the half-drawn chart remains`, async () => {
      const { slides, cfg, R } = await hostWith("heatmap", { ungrouped });
      const found = (await R.listChartsInDeck()).charts[0];
      const next = JSON.parse(JSON.stringify(cfg));
      next.title = "B";
      next.width = (cfg.width ?? 480) - 20;
      const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
      const { createGuard } = await import("../src/taskpane/action-guard");
      const guard = createGuard(document.createElement("button"));
      const before = new Set(slides[0].created.filter((s) => !s.deleted).map((s) => s.id));
      stopAtThirtiethShape(slides[0].created, R.requestStop);
      await guard(() => updateChartOnSlide(next, found.target, { width: 480, height: 300 }))();
      await sleep(50);
      faults.refuseShapeDelete = false;
      const text = $("host-note").textContent ?? "";
      const partial = slides[0].created.filter((s) => !s.deleted && s.type !== "group" && !before.has(s.id)).length;
      expect(text).toMatch(UNTOUCHED);
      expect(text, "no Undo is promised: nothing was removed").not.toMatch(/Undo/);
      expect(
        slides[0].created.filter((s) => !s.deleted && before.has(s.id)).length,
        "the old chart is on the slide, every shape of it",
      ).toBe(before.size);
      expect(partial, "precondition: part of the redrawn chart is still on the slide").toBeGreaterThan(0);
      expect(text).toMatch(REMAINS);
      expect(text).toContain(`Up to ${partial} shapes from the failed draw may remain on the slide`);
    }, 60000);

  it("Explode says the half-drawn shapes remain", async () => {
    const slides = [makeSlide("s1")];
    const ctx = installHost(slides, [], slides[0]) as { presentation: { setSelectedSlides(ids: string[]): void } };
    hostSlideSize.cx = 12192000;
    hostSlideSize.cy = 6858000;
    const R = await import("../src/render/powerpoint");
    R._resetSlideSizeCache();
    const cfg: any = { ...sampleConfig("heatmap"), render: "image" };
    const target: any = await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      pictureBase64: PNG,
    });
    await bootPane();
    const R2 = await import("../src/render/powerpoint");
    ctx.presentation.setSelectedSlides(["s1"]);
    (slides[0] as unknown as { setSelectedShapes(ids: string[]): void }).setSelectedShapes([target.shapeId]);
    void selectionListener?.();
    await sleep(100);
    stopAtThirtiethShape(slides[0].created, R2.requestStop);
    $("explode").click();
    for (let i = 0; i < 300; i++) {
      await sleep(20);
      if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
    }
    faults.refuseShapeDelete = false;
    const text = $("host-note").textContent ?? "";
    expect(text).toMatch(UNTOUCHED);
    expect(text).toMatch(REMAINS);
    const picture = (slides[0].created as { id: string; deleted?: boolean }[]).find((x) => x.id === target.shapeId);
    expect(picture?.deleted, "the picture is still on the slide").toBeFalsy();
  }, 60000);

  it("Same Scale says the half-drawn shapes remain", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides);
    hostSlideSize.cx = 12192000;
    hostSlideSize.cy = 6858000;
    const R = await import("../src/render/powerpoint");
    R._resetSlideSizeCache();
    for (const [i, scale] of [1, 10].entries()) {
      const values = [1, 2, 3, 1, 2, 3, 1, 2].map((v) => v * scale);
      const cfg = {
        kind: "stacked",
        title: `C${i}`,
        width: 400,
        height: 260,
        data: { categories: values.map((_, k) => `K${k}`), series: [{ name: "S", values }] },
      };
      await R.insertSceneIntoSlide(buildChart(cfg as never), {
        tagData: JSON.stringify(cfg),
        slideId: "s1",
        left: 20 + i * 450,
        top: 20,
      });
    }
    await bootPane();
    const R2 = await import("../src/render/powerpoint");
    stopAtThirtiethShape(slides[0].created, R2.requestStop, 12);
    $("same-scale").click();
    for (let i = 0; i < 400; i++) {
      await sleep(20);
      if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
    }
    faults.refuseShapeDelete = false;
    const text = $("host-note").textContent ?? "";
    expect(text).toMatch(UNTOUCHED);
    expect(text).toMatch(REMAINS);
    const charts = (slides[0].created as { deleted?: boolean; tagStore?: Map<string, string> }[])
      .filter((x) => !x.deleted && x.tagStore?.get("POWERCHART_CONFIG"))
      .map((x) => (JSON.parse(x.tagStore!.get("POWERCHART_CONFIG")!) as { title: string }).title);
    expect(charts.sort(), "both old charts are on the slide as they were").toEqual(["C0", "C1"]);
  }, 60000);
});
