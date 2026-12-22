// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeDatePlaceholder, makeShape, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * An Insert that draws a chart and cannot name it asks the slide whether the shapes it gained carry the config. It compared two
 * listings and took both to be whole: when the listing taken BEFORE the draw was short, an old shape it hid looked gained. An old
 * user shape has no config, so the verdict was "untagged" (the pane says the chart can't be reopened) over a chart that carried its
 * config; an old CHART among the hidden shapes would have answered "carries the config" for a chart the host never tagged. The
 * shapes read must be proven to be this draw's (the before listing whole, against a count queued in the same sync) and all of them
 * seen (the after listing whole): otherwise the answer is "unknown".
 */
afterEach(() => {
  vi.resetModules();
  Object.assign(faults, { readsMissing: 0, refuseIdLeftTopLoads: 0, refuseTagWrites: 0, refuseShapeDelete: false });
});

async function insertUnnamed(o: {
  userShapes: number;
  chartLast?: boolean;
  readsMissing: number;
  refuseTags?: boolean;
}) {
  const slides = [makeSlide("s1")];
  slides[0].created.push(makeDatePlaceholder());
  for (let u = 0; u < o.userShapes; u++)
    slides[0].created.push(makeShape("geometric", "rectangle", { left: 20 + u * 10, top: 60, width: 40, height: 30 }));
  installHost(slides, [], slides[0]);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("doughnut" as never)));
  cfg.title = "Doughnut";
  if (o.chartLast) {
    // Another chart, the newest thing on the slide, with its config: the shape a short listing hides.
    const other = JSON.parse(JSON.stringify(sampleConfig("clustered" as never)));
    other.title = "Another";
    await R.insertSceneIntoSlide(buildChart(other), {
      tagData: JSON.stringify(other),
      slideId: "s1",
      left: 400,
      top: 200,
    });
  }
  faults.readsMissing = o.readsMissing;
  faults.refuseIdLeftTopLoads = 2;
  faults.refuseShapeDelete = true;
  if (o.refuseTags) faults.refuseTagWrites = 100000;
  const back = await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 20,
    top: 20,
  });
  const verdict = R.takeUnnamedUntaggedInsert();
  return { back, verdict };
}

describe("an Insert the host would not name, behind a short listing", () => {
  it("a listing short BEFORE the draw hides an old user shape: that is unknown, not 'untagged'", async () => {
    const r = await insertUnnamed({ userShapes: 12, readsMissing: 4 });
    expect(r.back, "precondition: the insert has no target").toBeNull();
    expect(r.verdict).toBe("unknown");
  }, 60000);

  it("a hidden OLD chart does not answer 'carries the config' for a chart the host never tagged", async () => {
    const r = await insertUnnamed({ userShapes: 3, chartLast: true, readsMissing: 1, refuseTags: true });
    expect(r.back).toBeNull();
    expect(r.verdict, "another chart's config on a gained shape is not this chart's").toBe("unknown");
  }, 60000);

  it("control: whole listings and a refused tag write still say 'untagged'", async () => {
    const r = await insertUnnamed({ userShapes: 12, readsMissing: 0, refuseTags: true });
    expect(r.back).toBeNull();
    expect(r.verdict).toBe("untagged");
  }, 60000);

  it("control: whole listings and a config that landed say it is tagged", async () => {
    const r = await insertUnnamed({ userShapes: 12, readsMissing: 0 });
    expect(r.back).toBeNull();
    expect(r.verdict).toBe("tagged");
  }, 60000);
});
