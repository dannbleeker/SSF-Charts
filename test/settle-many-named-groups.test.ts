// @vitest-environment jsdom
/**
 * The look among several groups named `PowerChart` ran only up to 24 of them, so a slide of 25 charts, one of which
 * carried exactly the config being written, reported that chart lost. The look's cost is the geometry and key of each shape
 * (a few bytes), so it is allowed as many as the look among loose shapes (400); a config VALUE is loaded only for a
 * group in the chart's box, and a run's value loads are capped (`settle-values-loaded-once-per-run.test.ts`).
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { settleUntaggedCharts } from "../src/render/settle";
import { installHost, makeShape, makeSlide, trips } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const TAG = "POWERCHART_CONFIG";
const FRAME = { left: 100, top: 80, width: 400, height: 300 };
const OWN = JSON.stringify({ kind: "clustered", title: "new" });

function slideOfNamed(count: number, ownAt: number) {
  const slide = makeSlide("s1");
  for (let i = 0; i < count; i++) {
    const g = makeShape("group", undefined, FRAME);
    (g as unknown as { name: string }).name = "PowerChart";
    g.tagStore.set(TAG, i === ownAt ? OWN : JSON.stringify({ n: i }));
    slide.created.push(g);
  }
  return slide;
}

describe("many groups named PowerChart on one slide", () => {
  it("25 of them, one carrying the config: the chart is settled", async () => {
    const slide = slideOfNamed(25, 7);
    installHost([slide], [], slide);
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: OWN, box: FRAME }]);
    expect(settled.has("k")).toBe(true);
  });

  it("400 of them: still looked at, in a bounded number of syncs (not 400)", async () => {
    const slide = slideOfNamed(400, 399);
    installHost([slide], [], slide);
    const before = trips.syncs;
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: OWN, box: FRAME }]);
    // The own config is the last of 400 and the value loads are capped, so it is NOT found; what must hold is the bound.
    expect(settled.has("k")).toBe(false);
    expect(trips.syncs - before, "looked at: more syncs than the 401 case, which is not looked at").toBeGreaterThan(3);
    expect(trips.syncs - before).toBeLessThanOrEqual(16);
  });

  it("401 of them: not looked at", async () => {
    const slide = slideOfNamed(401, 0);
    installHost([slide], [], slide);
    const before = trips.syncs;
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: OWN, box: FRAME }]);
    expect(settled.has("k")).toBe(false);
    expect(trips.syncs - before).toBeLessThanOrEqual(3);
  });
});
