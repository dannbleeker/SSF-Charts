// @vitest-environment jsdom
/**
 * A failed Insert sweeps the shapes it drew. A host that ignores `Shape.delete()` does not throw, so the sweep
 * counted every queued delete as done and the error said nothing over a slide still holding the partly drawn
 * chart. The sweep now lists the slide after the delete and counts what is still there, and the error says so.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());
const live = (s: FakeShape) => !s.deleted;

describe("a failed Insert whose cleanup delete the host ignores", () => {
  for (const loads of [1, 2, 3])
    it(`says the partly drawn chart remains (refuseShapeIdLoads=${loads}, refuseShapeDelete)`, async () => {
      const R = await import("../src/render/powerpoint");
      const slides = [makeSlide("s1")];
      installHost(slides, [], slides[0]);
      faults.groupHidesChildren = true;
      hostSlideSize.cx = 12192000;
      hostSlideSize.cy = 6858000;
      R._resetSlideSizeCache();
      const cfg: any = JSON.parse(JSON.stringify(sampleConfig("clustered")));
      cfg.title = "R4";
      faults.refuseShapeIdLoads = loads;
      faults.refuseShapeDelete = true;
      let err: any = null;
      await R.insertSceneIntoSlide(buildChart(cfg), {
        tagData: JSON.stringify(cfg),
        left: 20,
        top: 20,
        slideId: "s1",
      }).catch((e: unknown) => (err = e));
      faults.refuseShapeIdLoads = 0;
      faults.refuseShapeDelete = false;
      const left = slides[0].created.filter(live).length;
      expect(err, "precondition: the Insert failed").toBeTruthy();
      expect(left, "precondition: part of the chart is on the slide").toBeGreaterThan(0);
      expect(
        String(err.message),
        `${left} shapes of the failed draw remain; the error the pane prints must say so`,
      ).toMatch(/remain|left on the slide|could not be removed/i);
    });
});
