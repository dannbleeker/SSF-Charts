// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

// No canvas in jsdom: the picture is a stand-in, as a chart drawn as a picture always gets one.
vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...(await orig<typeof import("../src/taskpane/chart-picture")>()),
  chartPicture: (cfg: ChartConfig) => Promise.resolve(cfg.render === "image" ? { png: PNG } : {}),
}));

afterEach(() => vi.unstubAllGlobals());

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
  return { cfg, target, chart };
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
    const { atPictureSize } = await import("../src/taskpane/picture-size");
    expect(await atPictureSize({ ...cfg, width: 500 }, target)).toBeNull();
  });

  it("is left alone where it was not resized, and where it is native shapes", async () => {
    const picture = await chartOnASlide("image");
    const { atPictureSize } = await import("../src/taskpane/picture-size");
    expect(await atPictureSize(picture.cfg, picture.target)).toBeNull();
    const shapes = await chartOnASlide("shapes");
    resize(shapes.chart(), 360, 240);
    const again = await import("../src/taskpane/picture-size");
    expect(await again.atPictureSize(shapes.cfg, shapes.target)).toBeNull();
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
