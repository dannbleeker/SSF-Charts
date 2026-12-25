// @vitest-environment jsdom
/**
 * A failed pane Update of an UNGROUPED native chart that had no list of parts. The chart used to lose its anchor first and the redraw
 * died after it, so "the chart was removed" was true of the anchor and false of the chart, and the pane said how many shapes stay.
 * The new chart is drawn BESIDE the old one now and the old one deleted last, so a redraw that dies deletes nothing: every shape of
 * the chart is still on the slide, and the note says nothing was changed, with no count of shapes that "stay" (nothing left them).
 * Two refused syncs can also land after the new chart is whole and grouped, or be survived: then the redraw FINISHES, the delete takes
 * the anchor only, and the note says how many of the old chart's other shapes stay. Which of the two a pair of syncs gives is a property
 * of how many syncs the redraw spends, so each case names what it has to end in.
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

describe("a failed pane Update of an ungrouped chart that had no list of parts", () => {
  for (const [second, ends] of [
    [7, "failed"],
    [5, "finished"],
  ] as const)
    it(`failSync on the click's 4th and ${second}th syncs: the redraw ${ends}, and the note says what the slide holds`, async () => {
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
      if (ends === "failed") {
        expect(stillThere, "every shape of the old chart is still on the slide").toBe(oldIds.size);
        expect(note).toMatch(/Nothing was changed: the chart on the slide is as it was\./);
        expect(note, "nothing was deleted, so no shape is said to stay").not.toMatch(/\d+ other old shapes/);
        expect($("insert").textContent, "the pane still holds the chart").toBe("Update chart");
      } else {
        expect(stillThere, "the delete took the anchor and nothing else").toBe(oldIds.size - 1);
        expect(note, `${stillThere} of the old chart's shapes are still on the slide and the note must say so`).toMatch(
          new RegExp(`${stillThere} other old shapes`),
        );
        expect(note).not.toMatch(/Nothing was changed/);
      }
    }, 60000);
});
