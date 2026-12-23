// @vitest-environment jsdom
/**
 * A redraw that fails while the old chart is still whole must not replace the slide.
 *
 * Real PowerPoint for the web, 2026-12-23 (docs/evidence/live-2026-12-23.md, section s1): the new chart's shapes never landed, the
 * repair stalled, the old chart was still whole, and the pane still replaced the slide ("speaker notes, transition or animation on it
 * are gone") with the chart at the default position. The slide is replaced only when a fresh read (id and draw nonce) shows it holds
 * neither the old chart nor a whole new one; the chart a replacement builds keeps its left and top.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import JSZip from "jszip";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { buildDeckBase64 } from "../src/render/pptx-deck";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () => PNG,
}));
const hold = { failWithOldGone: undefined as undefined | (() => void) };
// Registered inside `run`, after `vi.resetModules`: a factory registered at the top is cached across tests, and its `real` module would keep
// the run-state of the first test.
function wrapUpdate(): void {
  vi.doMock("../src/render/powerpoint", async (importOriginal) => {
    const real = await importOriginal<typeof import("../src/render/powerpoint")>();
    return {
      ...real,
      updateChartInSlide: async (...a: unknown[]) => {
        if (hold.failWithOldGone) {
          hold.failWithOldGone();
          throw new Error("PowerPoint did not respond while drawing shapes 1-10 of 39");
        }
        return (real.updateChartInSlide as (...x: unknown[]) => unknown)(...a);
      },
    };
  });
}
afterEach(() => {
  vi.unstubAllGlobals();
  vi.resetModules();
  faults.refuseShapeAddsTimes = 0;
  hold.failWithOldGone = undefined;
});

async function run(failWith: "refused draw" | "old chart gone") {
  wrapUpdate();
  const slides = [makeSlide("s1")];
  const ctx = installHost(slides, [], slides[0]) as { presentation: { setSelectedSlides(ids: string[]): void } };
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const sl = slides[0];
  const cfg: any = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
  cfg.title = "A";
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 20 });
  const found = (await R.listChartsInDeck()).charts[0];
  const oldAnchor = sl.created.find((s) => s.id === found.target.shapeId)!;
  const UP = await import("../src/taskpane/update-chart");
  const { createGuard } = await import("../src/taskpane/action-guard");
  const { state } = await import("../src/taskpane/pane-state");
  state.editTarget = found.target;
  const guard = createGuard(document.createElement("button"));
  const next: any = JSON.parse(JSON.stringify(cfg));
  next.title = "B";
  next.width = (cfg.width ?? 480) - 20;
  ctx.presentation.setSelectedSlides(["s1"]);
  if (failWith === "refused draw") faults.refuseShapeAddsTimes = 1;
  else {
    // A chart inserted in an earlier session: this run has drawn nothing on the slide, so an empty read is believed.
    const { shapesDrawnOnSlide, slidesWithALostChart } = await import("../src/render/run-state");
    shapesDrawnOnSlide.clear();
    slidesWithALostChart.clear();
    hold.failWithOldGone = () => {
      for (const s of sl.created) s.deleted = true;
    };
  }
  await guard(() => UP.updateChartOnSlide(next, found.target, { width: next.width, height: 300 }))();
  await sleep(30);
  return {
    text: $("host-note").textContent ?? "",
    oldStays: !oldAnchor.deleted,
    slideStays: slides.includes(sl),
    targetKept: state.editTarget?.shapeId === found.target.shapeId,
  };
}

describe("a failed redraw does not replace a slide whose old chart is whole", () => {
  it("keeps the slide and the old chart, says nothing was changed and to try again", async () => {
    const r = await run("refused draw");
    expect(r.slideStays, "the slide was replaced").toBe(true);
    expect(r.oldStays, "the old chart is gone").toBe(true);
    expect(r.text).toMatch(/Nothing was changed: the chart on the slide is as it was\. Try again\./);
    expect(r.text).not.toMatch(/Rebuilt that slide|REPLACED/);
    expect(r.text).not.toMatch(/Drawn as a picture/);
    expect(r.targetKept, "the pane lost the chart it was editing").toBe(true);
  }, 60000);

  it("control: when the old chart is really gone and the slide holds nothing, the slide is still rebuilt", async () => {
    const r = await run("old chart gone");
    expect(r.slideStays, "precondition: the slide was replaced").toBe(false);
    expect(r.text).toMatch(/Rebuilt that slide/);
    expect(r.text).not.toMatch(/Nothing was changed/);
  }, 60000);
});

describe("a slide that is rebuilt keeps the chart where it was", () => {
  async function groupAt(at?: { left: number; top: number }): Promise<[number, number]> {
    const cfg: any = sampleConfig("clustered");
    const built = await buildDeckBase64(
      [{ scene: buildChart(cfg), title: "Chart", configJson: JSON.stringify(cfg), at }],
      { width: 960, height: 540 },
    );
    const zip = await JSZip.loadAsync(built.base64, { base64: true });
    const xml = await zip.file("ppt/slides/slide1.xml")!.async("string");
    const off = /<p:grpSp><p:nvGrpSpPr>.*?<p:grpSpPr><a:xfrm><a:off x="(-?\d+)" y="(-?\d+)"/.exec(xml)!;
    return [Number(off[1]) / 12700, Number(off[2]) / 12700];
  }

  it("puts the chart's frame at the given left and top", async () => {
    const centred = await groupAt();
    const placed = await groupAt({ left: 20, top: 30 });
    expect(placed[0]).toBeLessThan(centred[0]);
    expect(placed[0]).toBeGreaterThanOrEqual(20);
    expect(placed[0]).toBeLessThan(120);
    expect(placed[1]).toBeGreaterThanOrEqual(30);
    expect(placed[1]).toBeLessThan(130);
  });

  it("control: with no frame given the chart is centred", async () => {
    const [left, top] = await groupAt();
    expect(left).toBeGreaterThan(100);
    expect(top).toBeGreaterThan(40);
  });
});
