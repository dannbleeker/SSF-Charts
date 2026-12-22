// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeShape, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * The picture is one rectangle whose id is read in the sync that carries it. A host that refuses that sync may still have created
 * the rectangle; the cleanup delete was queued, its outcome ignored, and `[]` was returned as though nothing were left, so a
 * rectangle outside the chart's group sat on the slide and no answer counted it. After a delete, "it is gone" is concluded only from
 * a listing that answered and is proven whole: the cleanup's own sync now carries the slide's listing and count (a draw that works
 * pays nothing), and what is left is counted, or said to be possibly there when nothing could prove it gone.
 */
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const F = faults as Record<string, unknown>;
afterEach(() => {
  vi.resetModules();
});

async function setup() {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  F.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  return { R, slides };
}

async function update(arm: () => void) {
  const { R, slides } = await setup();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("combo")));
  cfg.title = "A";
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  for (const left of [5, 25]) {
    const u = makeShape("geometric", "rectangle", { left, top: 5, width: 9, height: 9 });
    u.name = `User ${left}`;
    slides[0].created.push(u);
  }
  const found = (await R.listChartsInDeck()).charts[0];
  const next = JSON.parse(found.configJson);
  next.title = "A2";
  next.width = 400;
  arm();
  return await R.updateChartInSlide(buildChart(next), found.target, {
    tagData: JSON.stringify(next),
    pictureBase64: PNG,
  });
}

async function insert(arm: () => void) {
  const { R } = await setup();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("combo")));
  arm();
  return await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 30,
    top: 30,
    pictureBase64: PNG,
  });
}

describe("an Update whose picture the host refused", () => {
  it("counts the rectangle its ignored cleanup delete left, besides the old chart", async () => {
    const back = await update(() => {
      F.refuseShapeIdLoads = 1;
      F.refuseShapeDelete = true;
      faults.refuseGroups = 0;
    });
    expect(back?.pictureLeft).toBe(1);
    expect(back?.oldNotRemoved, "the old chart is a separate fact and is still said").toBeGreaterThan(0);
    expect(back?.pictureLeftUnknown).toBeUndefined();
  }, 60000);

  it("says the rectangle MAY be there when no listing proven whole can say it is not", async () => {
    const back = await update(() => {
      F.refuseShapeIdLoads = 1;
      F.faultShapeGetCount = true;
    });
    F.faultShapeGetCount = false;
    expect(back?.pictureLeftUnknown).toBe(true);
    expect(back?.pictureLeft).toBeUndefined();
  }, 60000);

  it("CONTROL: the same refusal with a delete that works leaves nothing and says nothing", async () => {
    const back = await update(() => {
      F.refuseShapeIdLoads = 1;
      faults.refuseGroups = 0;
    });
    expect(back?.pictureLeft).toBeUndefined();
    expect(back?.pictureLeftUnknown).toBeUndefined();
    expect(back?.oldNotRemoved).toBeUndefined();
  }, 60000);

  it("CONTROL: a picture the host took says nothing", async () => {
    const back = await update(() => {});
    expect(back?.pictureLeft).toBeUndefined();
    expect(back?.pictureLeftUnknown).toBeUndefined();
  }, 60000);
});

describe("an Insert whose picture the host refused", () => {
  it("counts the rectangle its ignored cleanup delete left", async () => {
    const back = await insert(() => {
      F.refuseShapeIdLoads = 1;
      F.refuseShapeDelete = true;
    });
    expect(back?.pictureLeft).toBe(1);
  }, 60000);

  it("CONTROL: a delete that works, and a picture that is taken, say nothing", async () => {
    const refused = await insert(() => {
      F.refuseShapeIdLoads = 1;
    });
    expect(refused?.pictureLeft).toBeUndefined();
    expect(refused?.pictureLeftUnknown).toBeUndefined();
    vi.resetModules();
    const fine = await insert(() => {});
    expect(fine?.pictureLeft).toBeUndefined();
    expect(fine?.pictureLeftUnknown).toBeUndefined();
  }, 60000);
});

describe("what the pane says", () => {
  it("keeps 'left' and 'may be there' apart", async () => {
    await setup();
    const FD = await import("../src/taskpane/failed-draw");
    const left = FD.shapesLeftSentences({ pictureLeft: 2 }).join(" ");
    const unsure = FD.shapesLeftSentences({ pictureLeftUnknown: true }).join(" ");
    expect(left).toMatch(/left 2 shapes of it on the slide/);
    expect(left).not.toMatch(/may still be/);
    expect(unsure).toMatch(/did not confirm its shape was removed/);
    expect(unsure).not.toMatch(/left \d/);
    expect(FD.shapesLeftSentences({})).toEqual([]);
  }, 60000);
});
