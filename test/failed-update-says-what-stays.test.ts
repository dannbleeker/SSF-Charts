// @vitest-environment jsdom
/**
 * A failed pane Update of an UNGROUPED native chart that had no list of parts deletes only the chart's anchor, and
 * the redraw dies after it. "The chart was removed and not redrawn" is true of the anchor and false of the chart: every
 * other shape is still on the slide. The pane says how many stay, with the words an Update that redrew uses.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import {
  faults,
  failSyncsOn,
  hostSlideSize,
  installHost,
  makeSlide,
  trips,
  type FakeShape,
} from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

afterEach(() => vi.unstubAllGlobals());
const live = (s: FakeShape) => !s.deleted;

describe("a failed pane Update that deleted only an ungrouped chart's anchor", () => {
  for (const second of [7, 5])
    it(`failSync on the click's 4th and ${second}th syncs says how many shapes stay (the chart is still there)`, async () => {
      const slides = [makeSlide("s1")];
      const ctx: any = installHost(slides);
      faults.groupHidesChildren = true;
      hostSlideSize.cx = 12192000;
      hostSlideSize.cy = 6858000;
      const R = await import("../src/render/powerpoint");
      R._resetSlideSizeCache();
      const cfg: any = JSON.parse(JSON.stringify(sampleConfig("clustered")));
      cfg.title = "A";
      faults.refuseGroups = 100000;
      const target: any = await R.insertSceneIntoSlide(buildChart(cfg), {
        tagData: JSON.stringify(cfg),
        slideId: "s1",
        left: 20,
        top: 20,
      });
      faults.refuseGroups = 0;
      await bootPane();
      ctx.presentation.setSelectedSlides(["s1"]);
      slides[0].setSelectedShapes([target.shapeId]);
      void selectionListener?.();
      await sleep(60);
      $("load-selection").click();
      await sleep(250);
      expect($("insert").textContent, "precondition: bound to the chart").toBe("Update chart");
      const inp = [...document.querySelectorAll<HTMLInputElement>("#datasheet input, table input")].find((c) =>
        /^[0-9.]+$/.test(c.value),
      )!;
      inp.value = String(Number(inp.value) + 7);
      inp.dispatchEvent(new Event("input", { bubbles: true }));
      inp.dispatchEvent(new Event("change", { bubbles: true }));
      await sleep(120);
      const oldIds = new Set(slides[0].created.filter(live).map((s) => s.id));
      failSyncsOn.add(trips.syncs + 4);
      failSyncsOn.add(trips.syncs + second);
      $("insert").click();
      for (let i = 0; i < 3000; i++) {
        await sleep(15);
        if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
      }
      failSyncsOn.clear();
      await sleep(100);
      const note = $("host-note").textContent ?? "";
      const stillThere = slides[0].created.filter((s) => live(s) && oldIds.has(s.id)).length;
      expect(stillThere, "precondition: most of the old chart is still on the slide").toBeGreaterThan(10);
      expect(note, `${stillThere} of the old chart's shapes are still on the slide and the note must say so`).toMatch(
        new RegExp(`other ${stillThere} shapes`),
      );
    }, 60000);
});
