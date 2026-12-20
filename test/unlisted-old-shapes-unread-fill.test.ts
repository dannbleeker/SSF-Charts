// @vitest-environment jsdom
/**
 * An Update of an ungrouped chart with no parts list says what it could not count when the anchor's fill.type was not
 * answered, and never a made-up zero or number.
 *
 * `unlistedOldShapes` let the stored `render` flag decide then, which is wrong both ways: the web density guard leaves
 * `render` unset on a picture (23 shapes claimed over a slide holding one), and `render: "image"` is also what a chart
 * whose rasterising failed says over native shapes (nothing claimed over 23 that stay). The pane's wording for an
 * unknown count says shapes MAY remain, not that they do.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { LEFT_BEHIND_UNKNOWN, unlistedOldShapes } from "../src/render/parts-list-kept";
import { shapesLeftSentences } from "../src/taskpane/failed-draw";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());
const live = (s: FakeShape) => !s.deleted;
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

async function setup() {
  const R = await import("../src/render/powerpoint");
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  R._resetSlideSizeCache();
  return { R, slides };
}

const clone = (kind: Parameters<typeof sampleConfig>[0]): Record<string, unknown> =>
  JSON.parse(JSON.stringify(sampleConfig(kind)));

describe("an Update whose anchor's fill.type was not answered", () => {
  it("does not claim old shapes were left over a density-guard picture (render unset)", async () => {
    const { R, slides } = await setup();
    const cfg = clone("clustered");
    cfg.title = "A"; // render left unset, as the web host's density guard leaves it
    faults.refuseGroups = 100000;
    await R.insertSceneIntoSlide(buildChart(cfg as never), {
      tagData: JSON.stringify(cfg),
      left: 20,
      top: 20,
      slideId: "s1",
      pictureBase64: PNG,
    });
    faults.refuseGroups = 0;
    const found = (await R.listChartsInDeck()).charts[0];
    expect(slides[0].created.filter(live).length, "precondition: the chart is ONE picture").toBe(1);
    const cfg2 = { ...cfg, title: "B" };
    faults.unansweredFillLoads = true;
    const v = (await R.updateChartInSlide(buildChart(cfg2 as never), found.target, {
      tagData: JSON.stringify(cfg2),
      pictureBase64: PNG,
    })) as { leftBehind?: number };
    faults.unansweredFillLoads = false;
    expect(slides[0].created.filter(live).length, "precondition: the slide holds the one new picture").toBe(1);
    expect(v.leftBehind ?? 0, `the result says ${v.leftBehind} old shapes were left`).toBe(0);
  });

  it("does not stay silent over a render:image chart that was drawn as shapes and left", async () => {
    const { R, slides } = await setup();
    const cfg = clone("clustered");
    cfg.title = "A";
    cfg.render = "image"; // rasterising failed: drawn as shapes
    faults.refuseGroups = 100000;
    faults.refuseTagNames = ["POWERCHART_PARTS"];
    await R.insertSceneIntoSlide(buildChart(cfg as never), {
      tagData: JSON.stringify(cfg),
      left: 20,
      top: 20,
      slideId: "s1",
    });
    faults.refuseGroups = 0;
    faults.refuseTagNames = [];
    const found = (await R.listChartsInDeck()).charts[0];
    const oldIds = new Set(slides[0].created.filter(live).map((s) => s.id));
    const cfg2 = { ...cfg, title: "B" };
    faults.unansweredFillLoads = true;
    const v = (await R.updateChartInSlide(buildChart(cfg2 as never), found.target, {
      tagData: JSON.stringify(cfg2),
    })) as { leftBehind?: number; leftBehindUnknown?: true; partsUnlisted?: true };
    faults.unansweredFillLoads = false;
    const oldLeft = slides[0].created.filter((s) => live(s) && oldIds.has(s.id)).length;
    expect(oldLeft, "precondition: old shapes stay beside the redrawn chart").toBeGreaterThan(1);
    expect(
      v.leftBehind ?? v.leftBehindUnknown ?? v.partsUnlisted,
      `${oldLeft} stay: ${JSON.stringify(v)}`,
    ).toBeTruthy();
  });
});

describe("unlistedOldShapes, from proxies alone", () => {
  const target = { slideId: "s", shapeId: "1", left: 0, top: 0 } as never;
  const anchor = (fill?: string) => ({
    type: "GeometricShape",
    get fill(): { type: string } {
      if (fill === undefined) throw new Error("PropertyNotLoaded");
      return { type: fill };
    },
  });
  const config = (value: string | undefined, isNullObject?: boolean) => ({
    get value(): string {
      if (value === undefined) throw new Error("PropertyNotLoaded");
      return value;
    },
    get isNullObject(): boolean {
      if (isNullObject === undefined) throw new Error("PropertyNotLoaded");
      return isNullObject;
    },
  });
  const ask = (fill: string | undefined, cfg: unknown) =>
    unlistedOldShapes({ target, old: anchor(fill) as never, config: cfg as never });
  const clustered = JSON.stringify(sampleConfig("clustered"));

  it("an unanswered fill is unknown whatever the stored render flag says, and an answered one decides", () => {
    const image = JSON.stringify({ ...sampleConfig("clustered"), render: "image" });
    expect(ask(undefined, config(clustered, false))).toBe(LEFT_BEHIND_UNKNOWN);
    expect(ask(undefined, config(image, false))).toBe(LEFT_BEHIND_UNKNOWN);
    expect(ask("PictureAndTexture", config(clustered, false))).toBeUndefined();
    expect(ask("Solid", config(image, false))).toBeGreaterThan(1);
  });

  it("the pane says shapes MAY remain for the unknown, not that they do", () => {
    const said = shapesLeftSentences({ leftBehindUnknown: true }).join(" ");
    expect(said).toMatch(/\bmay\b/);
    expect(said).not.toMatch(/\bwere left\b/);
  });
});
