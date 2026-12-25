// @vitest-environment jsdom
/**
 * An Update of an UNGROUPED chart whose redraw fails before the delete lands leaves the old chart's shapes on
 * the slide. They were counted twice: once by the estimate of an unlisted chart (`leftBehind`) and once by the
 * count of the listed shapes the redraw left (`leftKept`), and the pane sums the two ("46 shapes could not be
 * identified" over 23). They are the same shapes, so the answer carries one number, and it is what is there.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { shapesLeftSentences } from "../src/taskpane/failed-draw";
import {
  failSyncsOn,
  faults,
  hostSlideSize,
  installHost,
  makeSlide,
  trips,
  type FakeShape,
} from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());
const live = (s: FakeShape) => !s.deleted;

describe("the old shapes an ungrouped chart's failed Update leaves are said once", () => {
  for (const kind of ["clustered", "pie", "line", "mekko"] as const)
    it(`${kind}: failSync on the Update's 2nd sync`, async () => {
      const R = await import("../src/render/powerpoint");
      const slides = [makeSlide("s1")];
      installHost(slides, [], slides[0]);
      faults.groupHidesChildren = true;
      hostSlideSize.cx = 12192000;
      hostSlideSize.cy = 6858000;
      R._resetSlideSizeCache();
      const cfg: any = JSON.parse(JSON.stringify(sampleConfig(kind)));
      cfg.title = "A";
      faults.refuseGroups = 100000;
      await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20, slideId: "s1" });
      faults.refuseGroups = 0;
      const found = (await R.listChartsInDeck()).charts[0];
      expect(found, "precondition: the chart is findable").toBeTruthy();
      const oldShapes = slides[0].created.filter(live);
      const cfg2: any = JSON.parse(JSON.stringify(cfg));
      cfg2.title = "B";
      cfg2.width = (cfg.width ?? 480) - 20;
      failSyncsOn.add(trips.syncs + 2);
      const v: any = await R.updateChartInSlide(buildChart(cfg2), found.target, { tagData: JSON.stringify(cfg2) });
      failSyncsOn.clear();
      const oldLeft = oldShapes.filter(live).length;
      expect(oldLeft, "precondition: old shapes were left (only the anchor was deleted)").toBeGreaterThan(0);
      const said = shapesLeftSentences(v).join(" ");
      const n = Number(/(\d+) other old shapes/.exec(said)?.[1] ?? 0);
      expect(n, `the pane says ${n} shapes were left; ${oldLeft} are`).toBe(oldLeft);
    });
});
