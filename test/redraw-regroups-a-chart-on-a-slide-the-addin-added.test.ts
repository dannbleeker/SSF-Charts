// @vitest-environment jsdom
/**
 * A chart on a slide this run added stays ONE group through a fault-free redraw.
 *
 * The fake read a redraw's re-read of the slide through a handle one sync old and
 * wrote that handle's expired window onto the SHARED shape, so the members the
 * grouping then re-resolved by id off a fresh handle were refused as orphans and
 * the chart was left loose. Insert never hit it (its slide handle is durable).
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

afterEach(() => {
  vi.resetModules();
  faults.groupHidesChildren = false;
});

type Ctx = { presentation: { slides: { add(): void } }; sync(): Promise<void> };
type Host = { PowerPoint: { run(f: (c: Ctx) => Promise<void>): Promise<void> } };

async function addSlides(n: number): Promise<void> {
  for (let i = 0; i < n; i++)
    await (globalThis as unknown as Host).PowerPoint.run(async (c) => {
      c.presentation.slides.add();
      await c.sync();
    });
}

async function boot() {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  installHost(slides, [], slides[0]);
  faults.groupHidesChildren = false;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  return { slides, R };
}

const groupsOn = (slide: ReturnType<typeof makeSlide>) =>
  slide.created.filter((x) => !x.deleted && x.type === "group").length;

describe("redraw of a chart on a slide the add-in added", () => {
  it("an Update keeps the chart one group and counts no loose shapes", async () => {
    const { slides, R } = await boot();
    await addSlides(1);
    const added = slides[slides.length - 1];
    const cfg = JSON.parse(JSON.stringify(sampleConfig("stacked")));
    await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: added.id,
      left: 20,
      top: 20,
    });
    expect(groupsOn(added), "precondition: Insert grouped it").toBe(1);
    const found = (await R.listChartsInDeck()).charts[0];
    const next = JSON.parse(JSON.stringify(cfg));
    next.title = "B";
    next.width = (cfg.width ?? 480) - 20;
    const out = await R.updateChartsInSlides([
      { scene: buildChart(next), target: found.target, opts: { tagData: JSON.stringify(next) } },
    ]);
    expect({ groups: groupsOn(added), loose: out[0].looseShapes ?? 0 }).toEqual({ groups: 1, loose: 0 });
  }, 60000);

  it("Same Scale over charts on added slides keeps both grouped", async () => {
    const { slides, R } = await boot();
    const SS = await import("../src/taskpane/same-scale");
    await addSlides(2);
    const added = slides.slice(2);
    for (const [i, sl] of added.entries()) {
      const cfg = JSON.parse(JSON.stringify(sampleConfig("stacked")));
      cfg.title = "T" + i;
      await R.insertSceneIntoSlide(buildChart(cfg), {
        tagData: JSON.stringify(cfg),
        slideId: sl.id,
        left: 20,
        top: 20,
      });
    }
    expect(added.map(groupsOn), "precondition").toEqual([1, 1]);
    await SS.doSameScale("deck");
    const note = document.getElementById("host-note")?.textContent ?? "";
    expect({ groups: added.map(groupsOn), loose: /could not be grouped/.test(note) }).toEqual({
      groups: [1, 1],
      loose: false,
    });
  }, 60000);
});
