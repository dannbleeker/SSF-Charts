// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A chart whose settings tag write was refused is on the slide and nothing can find it by its settings. An Update that
 * names its shape used to say "That chart is no longer on the slide — insert it again", and inserting it again made a
 * second chart beside the first. What is known is narrower: the shape is there, and holds no settings. Said as that, and
 * the sentence that the chart is gone stays for a shape or slide that is proven gone.
 */

vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () =>
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
}));

afterEach(() => {
  vi.resetModules();
  vi.unstubAllGlobals();
  faults.refuseTagWrites = 0;
  faults.refuseGroups = 0;
});

const GONE =
  "That chart is no longer on the slide. If you undid the last update, select the chart on the slide and press Edit it. Otherwise insert it again.";
const SETTINGS_GONE =
  /can't find that chart by its settings any more\. It may still be on the slide — check the slide before/;

/** A chart drawn while the host refused every tag write: on the slide, with no settings anywhere. */
async function chartWithoutSettings(group: boolean) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered")));
  cfg.title = "A";
  if (!group) faults.refuseGroups = 100000;
  faults.refuseTagWrites = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  faults.refuseTagWrites = 0;
  faults.refuseGroups = 0;
  const created = slides[0].created as FakeShape[];
  const live = created.filter((s) => !s.deleted);
  const anchor = group ? live.find((s) => s.type === "group")! : live[0];
  expect(
    live.some((s) => s.tagStore.has("POWERCHART_CONFIG")),
    "precondition: no shape holds the chart's settings",
  ).toBe(false);
  return {
    cfg,
    created,
    anchor,
    shapeCount: live.length,
    target: { slideId: "s1", shapeId: anchor.id, left: 30, top: 30 },
  };
}

async function updateNote(cfg: object, target: object): Promise<string> {
  const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
  const hostNote = document.getElementById("host-note");
  if (hostNote) hostNote.textContent = "";
  const { holdTarget } = await import("../src/taskpane/edit-target");
  holdTarget(target as never);
  await updateChartOnSlide({ ...cfg, title: "A2" } as never, target as never, { width: 480, height: 300 });
  await sleep(10);
  return $("host-note").textContent ?? "";
}

describe("an Update of a chart that is on the slide without its settings", () => {
  for (const group of [true, false])
    it(`${group ? "grouped" : "ungrouped"}: says the add-in cannot find it by its settings, and to check the slide`, async () => {
      const c = await chartWithoutSettings(group);
      const note = await updateNote(c.cfg, c.target);
      expect(note).toMatch(SETTINGS_GONE);
      expect(note).not.toBe(GONE);
      expect(
        c.created.filter((s) => !s.deleted),
        "nothing was drawn or deleted",
      ).toHaveLength(c.shapeCount);
    });

  it("the renderer's answer (what Explode reads) says settings gone, and not gone, for it", async () => {
    const c = await chartWithoutSettings(false);
    const R = await import("../src/render/powerpoint");
    const answer: { unconfirmed?: boolean; settingsGone?: boolean } = {};
    expect(await R.updateChartInSlide(buildChart(c.cfg), c.target, {}, answer)).toBeNull();
    expect(answer).toEqual({ settingsGone: true });
    const gone: { unconfirmed?: boolean; settingsGone?: boolean } = {};
    for (const s of c.created) s.deleted = true;
    expect(await R.updateChartInSlide(buildChart(c.cfg), c.target, {}, gone)).toBeNull();
    expect(gone, "a deleted shape is gone, not settings-less").toEqual({});
  });

  it("control: a chart whose shape the user deleted is still 'no longer on the slide'", async () => {
    const c = await chartWithoutSettings(false);
    for (const s of c.created) s.deleted = true;
    expect(await updateNote(c.cfg, c.target)).toBe(GONE);
  });

  it("control: a chart whose slide is gone is still 'no longer on the slide'", async () => {
    const c = await chartWithoutSettings(false);
    expect(await updateNote(c.cfg, { ...c.target, slideId: "s-gone" })).toBe(GONE);
  });
});
