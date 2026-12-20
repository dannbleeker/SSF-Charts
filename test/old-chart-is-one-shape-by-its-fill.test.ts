// @vitest-environment jsdom
/**
 * Whether the old chart was ONE shape is asked of the shape (its fill type), not of the stored config:
 * the web host's auto-picture path draws a PNG and leaves `render` unset, and a `render: "image"` chart whose
 * rasterising failed is native shapes. The stored flag stands in only when the fill read is unanswered.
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

const base = () => JSON.parse(JSON.stringify(sampleConfig("clustered"))) as ChartConfig;
const ask = (config: ChartConfig, fill?: string) =>
  unlistedOldShapes({
    target: { slideId: "s", shapeId: "a" } as never,
    old: { type: "GeometricShape", ...(fill ? { fill: { type: fill } } : {}) } as never,
    config: { value: JSON.stringify(config) } as never,
  });

describe("unlistedOldShapes asks the shape", () => {
  it("a picture fill is one shape whatever the stored render says", () => {
    expect(ask({ ...base(), render: "shapes" }, "PictureAndTexture")).toBeUndefined();
    expect(ask(base(), "PictureAndTexture")).toBeUndefined();
  });
  it("a solid anchor is native shapes even when the stored render says image", () => {
    expect(ask({ ...base(), render: "image" }, "Solid")).toBeGreaterThan(0);
  });
  it("an unanswered fill read falls back to the stored flag", () => {
    expect(ask({ ...base(), render: "image" })).toBeUndefined();
    expect(ask(base())).toBeGreaterThan(0);
  });
});

describe("an Update of an auto-picture chart (render unset, picture drawn)", () => {
  for (const unanswered of [false, true])
    it(`${unanswered ? "reads the fill unanswered and the stored flag says shapes: counts" : "reports no shapes left"}`, async () => {
      const R = await import("../src/render/powerpoint");
      const slides = [makeSlide("s1")];
      installHost(slides, [], slides[0]);
      faults.groupHidesChildren = true;
      hostSlideSize.cx = 12192000;
      hostSlideSize.cy = 6858000;
      R._resetSlideSizeCache();
      const c1: any = base();
      c1.title = "A";
      const t: any = await R.insertSceneIntoSlide(buildChart(c1), {
        tagData: JSON.stringify(c1),
        left: 20,
        top: 20,
        slideId: "s1",
        pictureBase64: PNG,
      });
      expect(slides[0].created.filter(live), "precondition: one picture").toHaveLength(1);
      faults.unansweredFillLoads = unanswered;
      const c2: any = JSON.parse(JSON.stringify(c1));
      c2.title = "B";
      const res: any = await R.updateChartInSlide(buildChart(c2), t, {
        tagData: JSON.stringify(c2),
        pictureBase64: PNG,
      });
      if (unanswered) expect(res.leftBehind, "no answer, no render flag: the config's count stands").toBeGreaterThan(0);
      else expect(res.leftBehind, "the old chart was one picture and it was replaced").toBeUndefined();
    });
});
