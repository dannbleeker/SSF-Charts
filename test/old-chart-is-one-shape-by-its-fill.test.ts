// @vitest-environment jsdom
/**
 * Whether the old chart was ONE shape is asked of the shape (its fill type), not of the stored config:
 * the web host's auto-picture path draws a PNG and leaves `render` unset, and a `render: "image"` chart whose
 * rasterising failed is native shapes. When the fill read is unanswered the stored flag cannot decide: unknown.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { sceneFingerprint } from "../src/core/scene-diff";
import { buildStoredScene } from "../src/render/scene-limit";
import type { ChartConfig } from "../src/core/types";
import { LEFT_BEHIND_UNKNOWN, unlistedOldShapes } from "../src/render/parts-list-kept";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());
const live = (s: FakeShape) => !s.deleted;
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

const base = () => JSON.parse(JSON.stringify(sampleConfig("clustered"))) as ChartConfig;
const ask = (config: ChartConfig, fill?: string, drawn?: string) =>
  unlistedOldShapes({
    ...(drawn ? { drawn: { isNullObject: false, value: drawn } as never } : {}),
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
  it("an unanswered fill read is unknown: the stored flag is wrong both ways", () => {
    expect(ask({ ...base(), render: "image" })).toBe(LEFT_BEHIND_UNKNOWN);
    expect(ask(base())).toBe(LEFT_BEHIND_UNKNOWN);
  });
});

describe("a chart an older build drew", () => {
  it("is not counted from today's drawing, which may hold other shapes", () => {
    expect(ask(base(), "Solid", sceneFingerprint(buildStoredScene(base())))).toBeGreaterThan(0);
    expect(ask(base(), "Solid", "another drawing")).toBe(LEFT_BEHIND_UNKNOWN);
    // Without a fingerprint a pie cannot be counted: one drawn before the underlays has fewer shapes.
    expect(ask(JSON.parse(JSON.stringify(sampleConfig("pie"))) as ChartConfig, "Solid")).toBe(LEFT_BEHIND_UNKNOWN);
    // Nor a sideways line or area, drawn before without the zero line.
    for (const kind of ["line", "area"] as const)
      for (const multiples of [undefined, {}]) {
        const cfg = { ...(sampleConfig(kind) as ChartConfig), horizontal: true, multiples };
        expect(ask(cfg, "Solid")).toBe(LEFT_BEHIND_UNKNOWN);
      }
  });
});

describe("an Update of an auto-picture chart (render unset, picture drawn)", () => {
  for (const unanswered of [false, true])
    it(`${unanswered ? "reads the fill unanswered: says it could not count, never a number" : "reports no shapes left"}`, async () => {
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
      if (unanswered) {
        expect(res.leftBehind, "no fill answer: no number the render flag could have made up").toBeUndefined();
        expect(res.leftBehindUnknown, "the count is said to be unknown").toBe(true);
      } else expect(res.leftBehind, "the old chart was one picture and it was replaced").toBeUndefined();
    });
});
