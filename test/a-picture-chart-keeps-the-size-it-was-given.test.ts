// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { faults, hostSlideSize, installHost, makeSlide, trips, type FakeShape } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";
import { groupBoxFollowsMembers, userResizes } from "./helpers/group-resize";

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

// No canvas in jsdom: the picture is a stand-in, as a chart drawn as a picture always gets one.
vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...(await orig<typeof import("../src/taskpane/chart-picture")>()),
  chartPicture: (cfg: ChartConfig) => Promise.resolve(cfg.render === "image" ? { png: PNG } : {}),
  rasterizeScene: () => Promise.resolve(PNG),
}));

// A PowerPoint that cannot swap a slide, so a redraw that fails goes on to the picture.
const host = vi.hoisted(() => ({ canSwap: true }));
vi.mock("../src/render/host-support", async (orig) => {
  const real = await orig<typeof import("../src/render/host-support")>();
  return { ...real, canInsertSlidesFromBase64: () => host.canSwap && real.canInsertSlidesFromBase64() };
});

afterEach(() => {
  vi.unstubAllGlobals();
  host.canSwap = true;
});

async function chartOnASlide(render: ChartConfig["render"]) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg: ChartConfig = { ...sampleConfig("clustered"), width: 480, height: 300, render };
  const target = (await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 20,
    top: 20,
    ...(render === "image" ? { pictureBase64: PNG } : {}),
  }))!;
  const chart = () => slides[0].created.find((s: FakeShape) => !s.deleted && s.tagStore.has("POWERCHART_CONFIG"))!;
  return { cfg, target, chart, slides, R };
}

const resize = (s: FakeShape, width: number, height: number) => Object.assign(s, { width, height });

describe("a picture chart resized by hand", () => {
  it("is redrawn at that size by Update", async () => {
    const { cfg, target, chart } = await chartOnASlide("image");
    resize(chart(), 360, 240);
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    await updateChartOnSlide({ ...cfg, title: "New" }, target, { width: 480, height: 300 });
    expect([chart().width, chart().height]).toEqual([360, 240]);
    expect(JSON.parse(chart().tagStore.get("POWERCHART_CONFIG")!)).toMatchObject({ width: 360, height: 240 });
  });

  it("takes a size typed in the pane over the one on the slide", async () => {
    const { cfg, target, chart } = await chartOnASlide("image");
    resize(chart(), 360, 240);
    const { atSlideSize } = await import("../src/render/size-on-slide");
    expect(await atSlideSize({ ...cfg, width: 500 }, target)).toBeNull();
  });

  it("is left alone where it was not resized", async () => {
    const picture = await chartOnASlide("image");
    const { atSlideSize } = await import("../src/render/size-on-slide");
    expect(await atSlideSize(picture.cfg, picture.target)).toBeNull();
    const shapes = await chartOnASlide("shapes");
    const again = await import("../src/render/size-on-slide");
    expect(await again.atSlideSize(shapes.cfg, shapes.target)).toBeNull();
  });

  it("keeps the size of a chart of shapes that Update turns into a picture", async () => {
    const { cfg, target, chart } = await chartOnASlide("shapes");
    userResizes(chart(), 0.75, 0.8);
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    await updateChartOnSlide({ ...cfg, render: "image" }, target, { width: 480, height: 300 });
    // To a point or two: a group's box is its ink, which is not quite the chart's frame.
    const kept = JSON.parse(chart().tagStore.get("POWERCHART_CONFIG")!) as ChartConfig;
    expect(kept.width).toBeCloseTo(360, -1);
    expect(kept.height).toBeCloseTo(240, -1);
  });

  it("keeps the size of a chart of shapes that Update has to draw as a picture", async () => {
    const { cfg, target, chart } = await chartOnASlide("shapes");
    host.canSwap = false;
    userResizes(chart(), 0.75, 0.8);
    faults.failSyncOn = trips.syncs + 1;
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    await updateChartOnSlide({ ...cfg, title: "New" }, target, { width: 480, height: 300 });
    faults.failSyncOn = 0;
    const kept = JSON.parse(chart().tagStore.get("POWERCHART_CONFIG")!) as ChartConfig;
    expect(kept.title).toBe("New");
    expect(kept.width).toBeCloseTo(360, -1);
    expect(kept.height).toBeCloseTo(240, -1);
  });

  it("keeps its size on the slide when Same scale redraws it", async () => {
    const { chart, cfg, slides, R } = await chartOnASlide("image");
    slides.push(makeSlide("s2"));
    const other: ChartConfig = {
      ...cfg,
      data: { ...cfg.data, series: cfg.data.series.map((x) => ({ ...x, values: x.values.map((v) => v! * 3) })) },
    };
    await R.insertSceneIntoSlide(buildChart(other), {
      tagData: JSON.stringify(other),
      slideId: "s2",
      pictureBase64: PNG,
    });
    resize(chart(), 360, 240);
    const { doSameScale } = await import("../src/taskpane/same-scale");
    await doSameScale("deck");
    expect([chart().width, chart().height]).toEqual([360, 240]);
    expect(JSON.parse(chart().tagStore.get("POWERCHART_CONFIG")!)).toMatchObject({ width: 360, height: 240 });
  });
});

describe("the answer for a picture chart", () => {
  it("says the shape is no group, so the next update does not ask PowerPoint for one", async () => {
    const picture = await chartOnASlide("image");
    expect(picture.target.anchorIsNoGroup).toBe(true);
    const shapes = await chartOnASlide("shapes");
    expect(shapes.target.anchorIsNoGroup).toBeUndefined();
  });
});

describe("the size read off the slide reaches the pane and the next edit", () => {
  const held = async (target: unknown) => {
    const { state } = await import("../src/taskpane/pane-state");
    state.editTarget = target as never;
    return state;
  };
  const stored = (chart: () => FakeShape) => JSON.parse(chart().tagStore.get("POWERCHART_CONFIG")!) as ChartConfig;

  it("survives a second Update after Same scale", async () => {
    const { chart, cfg, target, slides, R } = await chartOnASlide("image");
    slides.push(makeSlide("s2"));
    await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s2", pictureBase64: PNG });
    resize(chart(), 360, 240);
    const state = await held(target);
    const { doSameScale } = await import("../src/taskpane/same-scale");
    await doSameScale("deck");
    expect([state.width, state.height]).toEqual([360, 240]);
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    await updateChartOnSlide(
      { ...stored(chart), title: "New", width: state.width, height: state.height },
      state.editTarget!,
      { width: state.width, height: state.height },
    );
    expect(stored(chart)).toMatchObject({ width: 360, height: 240 });
  });

  it("is put in the pane by the picture an Update falls back to", async () => {
    const { cfg, target, chart } = await chartOnASlide("shapes");
    host.canSwap = false;
    userResizes(chart(), 0.75, 0.8);
    const state = await held(target);
    faults.failSyncOn = trips.syncs + 1;
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    await updateChartOnSlide({ ...cfg, title: "New" }, target, { width: 480, height: 300 });
    faults.failSyncOn = 0;
    expect([state.width, state.height]).toEqual([stored(chart).width, stored(chart).height]);
    expect(state.width).toBeLessThan(400);
  });

  it("is not read off a label dragged out of the chart", async () => {
    const { cfg, target, chart } = await chartOnASlide("shapes");
    const kids = chart().grouped as FakeShape[];
    kids[kids.length - 1].left += 300;
    chart().width += 300;
    const { atSlideSize } = await import("../src/render/size-on-slide");
    expect(await atSlideSize(cfg, target)).toBeNull();
  });

  it("is read off a chart that was never grouped", async () => {
    faults.refuseGroups = 99;
    const { cfg, target, slides } = await chartOnASlide("shapes");
    faults.refuseGroups = 0;
    for (const s of slides[0].created) Object.assign(s, { width: s.width * 0.75, height: s.height * 0.8 });
    const { atSlideSize } = await import("../src/render/size-on-slide");
    expect((await atSlideSize(cfg, target))?.size).toEqual({ width: 360, height: 240 });
  });
});

describe("Same scale of a chart too dense for shapes", () => {
  it("keeps the hand size of the picture it makes", async () => {
    const { chart, cfg, slides, R } = await chartOnASlide("shapes");
    slides.push(makeSlide("s2"));
    await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s2" });
    userResizes(chart(), 0.75, 0.8);
    const picture = await import("../src/taskpane/chart-picture");
    vi.spyOn(picture, "chartPicture").mockImplementation(async () => ({ png: PNG }) as never);
    const { doSameScale } = await import("../src/taskpane/same-scale");
    await doSameScale("deck");
    const kept = JSON.parse(chart().tagStore.get("POWERCHART_CONFIG")!) as ChartConfig;
    expect(kept.width).toBeCloseTo(360, -1);
    expect(kept.height).toBeCloseTo(240, -1);
  });
});

describe("a picture drawn of a chart whose title was deleted by hand", () => {
  it("stands where the chart's frame stood, not lower", async () => {
    const { cfg, target, chart } = await chartOnASlide("shapes");
    const group = chart();
    const kids = group.grouped as FakeShape[];
    const title = kids.splice(
      kids.findIndex((s) => s.name === "title"),
      1,
    )[0];
    title.deleted = true;
    groupBoxFollowsMembers(group);
    expect(group.top).toBeGreaterThan(25);
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    await updateChartOnSlide({ ...cfg, render: "image" }, target, { width: 480, height: 300 });
    expect(chart().top).toBeCloseTo(target.origin!.top, 0);
  });
});

describe("reading a chart's size after PowerPoint refused a group read", () => {
  it("asks again", async () => {
    const { cfg, target, chart } = await chartOnASlide("shapes");
    const { _setGroupReadRefusedForTest } = await import("../src/render/host-run");
    _setGroupReadRefusedForTest();
    const { atSlideSize } = await import("../src/render/size-on-slide");
    // Read off the members: a label dragged out of the chart says no size, the group's own box would.
    const kids = chart().grouped as FakeShape[];
    groupBoxFollowsMembers(chart());
    kids[kids.length - 1].left += 300;
    expect(await atSlideSize(cfg, target)).toBeNull();
  });
});

describe("a Stop before Same scale reads the picture sizes", () => {
  it("reads none", async () => {
    const { chart, cfg, slides, R } = await chartOnASlide("image");
    slides.push(makeSlide("s2"));
    await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s2", pictureBase64: PNG });
    resize(chart(), 360, 240);
    const picture = await import("../src/taskpane/chart-picture");
    vi.spyOn(picture, "chartPicture").mockImplementation(async () => {
      R.requestStop();
      return { png: PNG } as never;
    });
    const size = await import("../src/render/size-on-slide");
    const asked = vi.spyOn(size, "atSlideSize");
    const { doSameScale } = await import("../src/taskpane/same-scale");
    await doSameScale("deck");
    expect(asked).not.toHaveBeenCalled();
    R.resetStop();
  });
});

describe("a picture drawn of a chart the skill made without a scene mark", () => {
  it("stands where the chart's frame stood", async () => {
    const { cfg, target, chart } = await chartOnASlide("shapes");
    const group = chart();
    group.tagStore.delete("POWERCHART_SCENE");
    const kids = group.grouped as FakeShape[];
    kids.splice(
      kids.findIndex((s) => s.name === "title"),
      1,
    )[0].deleted = true;
    groupBoxFollowsMembers(group);
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    await updateChartOnSlide({ ...cfg, render: "image" }, target, { width: 480, height: 300 });
    expect(chart().top).toBeCloseTo(target.origin!.top, 0);
  });
});

describe("a Stop while a chart's size is being read", () => {
  it("ends the wait on a host that does not answer", async () => {
    const { cfg, target, R } = await chartOnASlide("image");
    const parts = await import("../src/render/parts-list-kept");
    vi.spyOn(parts, "anchorIsPicture").mockReturnValue(new Promise(() => {}));
    const { atSlideSize } = await import("../src/render/size-on-slide");
    const read = atSlideSize(cfg, target);
    R.requestStop();
    await expect(read).resolves.toBeNull();
    R.resetStop();
  });
});
