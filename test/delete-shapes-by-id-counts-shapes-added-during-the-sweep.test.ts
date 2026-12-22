// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeShape, makeSlide, type FakeShape } from "./helpers/office-host";

/**
 * `deleteShapesById` judges what stayed from the slide's shape count before and after its deletes. A co-author adding
 * shapes in between makes `before - after` smaller than the number removed, and the difference read as OUR shapes
 * staying: three added, every one of ours gone, "3 stayed" (so a failed Insert said shapes remained that did not). The
 * slide's listing taken with the first count says which listed shapes are new, and those cannot be ours.
 */
afterEach(() => vi.unstubAllGlobals());
const live = (s: FakeShape) => !s.deleted;

async function drawn(userShapes = 0) {
  const R = await import("../src/render/powerpoint");
  const U = await import("../src/render/update-chart");
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  R._resetSlideSizeCache();
  for (let i = 0; i < userShapes; i++)
    slides[0].created.push(
      makeShape("geometricShape", "rectangle", { left: 300 + i * 10, top: 5, width: 9, height: 9 }) as FakeShape,
    );
  const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered")));
  cfg.title = "D3";
  faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20, slideId: "s1" });
  faults.refuseGroups = 0;
  const user = slides[0].created.filter(live).filter((s) => s.left >= 300 && s.top === 5);
  const ids = slides[0].created
    .filter(live)
    .filter((s) => !user.includes(s))
    .map((s) => s.id);
  return { U, slides, ids };
}

/** A co-author adds `n` shapes at the moment our first delete is queued. */
function coauthorAddsOnFirstDelete(slides: { created: FakeShape[] }[], ids: string[], n: number): void {
  const first = slides[0].created.find((s) => ids.includes(s.id)) as FakeShape & { delete(): void };
  const orig = first.delete.bind(first);
  first.delete = () => {
    orig();
    for (let i = 0; i < n; i++)
      slides[0].created.push(
        makeShape("geometricShape", "rectangle", { left: 5 + i, top: 6, width: 9, height: 9 }) as FakeShape,
      );
  };
}

describe("a sweep while a co-author adds shapes to the slide", () => {
  it("counts every shape gone when all went and three were added", async () => {
    const { U, slides, ids } = await drawn();
    coauthorAddsOnFirstDelete(slides, ids, 3);
    const swept = await U.deleteShapesById("s1", ids);
    expect(slides[0].created.filter(live), "precondition: only the co-author's shapes are left").toHaveLength(3);
    expect(swept, `swept ${swept} of ${ids.length}: the added shapes were counted as ours staying`).toBe(ids.length);
  });

  it("counts every shape gone on a slide that holds other shapes too", async () => {
    const { U, slides, ids } = await drawn(4);
    coauthorAddsOnFirstDelete(slides, ids, 3);
    const swept = await U.deleteShapesById("s1", ids);
    expect(slides[0].created.filter(live), "precondition: 4 + 3 shapes are not ours").toHaveLength(7);
    expect(swept).toBe(ids.length);
  });

  it("still counts none gone when the host ignored every delete and shapes were added meanwhile", async () => {
    const { U, slides, ids } = await drawn();
    coauthorAddsOnFirstDelete(slides, ids, 3);
    faults.refuseShapeDelete = true;
    const swept = await U.deleteShapesById("s1", ids);
    faults.refuseShapeDelete = false;
    expect(
      slides[0].created.filter(live).filter((s) => ids.includes(s.id)),
      "precondition: all of ours stayed",
    ).toHaveLength(ids.length);
    expect(swept, `claims ${swept} gone`).toBe(0);
  });
});
