// @vitest-environment jsdom
/**
 * A picture-mode chart is a rectangle with an image fill: ONE shape, whose type is not "picture". The
 * count of "old shapes left behind" is an estimate from the stored config's scene, so it read a picture
 * chart as an ungrouped one with 23 other shapes and the pane said they were left after a clean Update.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { unlistedOldShapes } from "../src/render/parts-list-kept";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());
const live = (s: FakeShape) => !s.deleted;
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

const ask = (config: ChartConfig, fill = "Solid") =>
  unlistedOldShapes({
    target: { slideId: "s", shapeId: "a" } as never,
    old: { type: "GeometricShape", fill: { type: fill } } as never,
    config: { value: JSON.stringify(config) } as never,
  });

describe("unlistedOldShapes", () => {
  it("says nothing of a picture-mode chart, and still counts the shapes-mode one", () => {
    const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered"))) as ChartConfig;
    expect(ask({ ...cfg, render: "shapes" }), "control: shapes mode has other shapes").toBeGreaterThan(0);
    expect(ask({ ...cfg, render: "image" }, "PictureAndTexture")).toBeUndefined();
  });
});

describe("a clean Update of a picture chart", () => {
  for (const toPicture of [true, false])
    it(`does not report old shapes left (to ${toPicture ? "a picture" : "shapes"})`, async () => {
      const R = await import("../src/render/powerpoint");
      const slides = [makeSlide("s1")];
      installHost(slides, [], slides[0]);
      faults.groupHidesChildren = true;
      hostSlideSize.cx = 12192000;
      hostSlideSize.cy = 6858000;
      R._resetSlideSizeCache();
      const c1: any = JSON.parse(JSON.stringify(sampleConfig("clustered")));
      c1.title = "A";
      c1.render = "image";
      const t: any = await R.insertSceneIntoSlide(buildChart(c1), {
        tagData: JSON.stringify(c1),
        left: 20,
        top: 20,
        slideId: "s1",
        pictureBase64: PNG,
      });
      expect(slides[0].created.filter(live), "precondition: one picture").toHaveLength(1);
      const c2: any = JSON.parse(JSON.stringify(sampleConfig("clustered")));
      c2.title = "B";
      if (toPicture) c2.render = "image";
      const res: any = await R.updateChartInSlide(buildChart(c2), t, {
        tagData: JSON.stringify(c2),
        ...(toPicture ? { pictureBase64: PNG } : {}),
      });
      expect(slides[0].created.filter((x) => live(x) && x.id === (t.shapeId as string))).toHaveLength(0);
      expect(res.leftBehind, "the old chart was one picture and it was replaced").toBeUndefined();
    });
});
