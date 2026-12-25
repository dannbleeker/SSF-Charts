// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * THE VIEW IS PUT BACK WHEN THE HOST KEPT THE OLD SELECTION BESIDE THE PARKED ONE.
 *
 * Real PowerPoint for the web, 2026-12-23: after an Explode the user was left on slide 1 with slides 1 AND 2 selected. The redraw looks
 * away from the chart's slide (selects another), and puts the user back only if the view is still on the slide it parked them on and
 * nothing else; a host that left the old slide selected beside it read as "the user moved", and nothing was put back.
 * `faults.firstSlideSelectKeepsTheOldSelection` is that host. Put back = exactly the slide they were on.
 */
afterEach(() => {
  faults.selectedSlidesLoadable = false;
  faults.selectedSlideIdsLackSuffix = false;
  faults.selectedSlideIdAs = null;
});

async function selectedIds(): Promise<string[]> {
  return PowerPoint.run(async (ctx) => {
    const sel = ctx.presentation.getSelectedSlides();
    sel.load("items/id");
    await ctx.sync();
    return sel.items.map((s) => s.id);
  });
}

async function setup(keeps: boolean) {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  installHost(slides, [], slides[1]);
  faults.selectedSlidesLoadable = true;
  faults.firstSlideSelectKeepsTheOldSelection = keeps;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  const cfg = JSON.parse(JSON.stringify(sampleConfig("stacked")));
  const target = (await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s2" }))!;
  return { R, cfg, target };
}

describe("the view after a redraw", () => {
  it("is exactly the slide the user was on, though the host kept it selected beside the parked one", async () => {
    const { R, cfg, target } = await setup(true);
    expect(await selectedIds()).toEqual(["s2"]);
    const next = JSON.parse(JSON.stringify(cfg));
    next.title = "After";
    await R.withSlideDeselected(["s2"], () =>
      R.updateChartInSlide(buildChart(next), target, { tagData: JSON.stringify(next) }),
    );
    expect(await selectedIds(), "the user was left on the slide the redraw parked them on").toEqual(["s2"]);
  }, 30000);

  it("is the user's slide where a selected slide's id lacks the deck id's suffix (office-js#2474)", async () => {
    const slides = [makeSlide("s1#1"), makeSlide("s2#2")];
    installHost(slides, [], slides[1]);
    faults.selectedSlidesLoadable = true;
    faults.selectedSlideIdsLackSuffix = true;
    await bootPane();
    const R = await import("../src/render/powerpoint");
    let during: string[] = [];
    await R.withSlideDeselected(["s2#2"], async () => (during = await selectedIds()));
    expect(during, "precondition: the view was moved away").toEqual(["s1"]);
    expect(await selectedIds()).toEqual(["s2"]);
  });

  it("dropping a shape selection names the slide as the deck does", async () => {
    const slides = [makeSlide("s1#1"), makeSlide("s2#2")];
    const ctx = installHost(slides, [], slides[1]) as { presentation: { setSelectedSlides(ids: string[]): void } };
    faults.selectedSlideIdAs = "s2";
    await bootPane();
    const R = await import("../src/render/powerpoint");
    const asked: string[][] = [];
    const real = ctx.presentation.setSelectedSlides;
    ctx.presentation.setSelectedSlides = (ids) => {
      asked.push(ids);
      real(ids);
    };
    expect(await R.dropShapeSelection()).toBe(true);
    expect(asked).toEqual([["s2#2"]]);
  });

  it("control: a host that replaces the selection ends on the same slide", async () => {
    const { R, cfg, target } = await setup(false);
    await R.withSlideDeselected(["s2"], () =>
      R.updateChartInSlide(buildChart(cfg), target, { tagData: JSON.stringify(cfg) }),
    );
    expect(await selectedIds()).toEqual(["s2"]);
  }, 30000);
});
