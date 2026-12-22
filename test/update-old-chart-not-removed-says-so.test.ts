// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { CHART_TAG, insertSceneIntoSlide, listChartsInDeck, updateChartInSlide } from "../src/render/powerpoint";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * AN UPDATE THAT CANNOT REMOVE THE OLD CHART SAYS SO.
 *
 * `Shape.delete()` on a host that ignores it does not throw, and `boundedSync "deleting the chart being replaced"`
 * trusted the sync. The slide ended with the old chart under the new one and the pane printed a green "Done.".
 * The redraw now asks the slide, in the sync that carries its first batch, whether the shapes it deleted are
 * still there; the target it answers with says how many (`oldNotRemoved`) and the pane's note is an error.
 * Nothing is deleted on that evidence: the shapes are the deck's, and a second delete would be the same ignored call.
 */
afterEach(() => {
  faults.refuseShapeDelete = false;
});

const cfg: ChartConfig = { ...sampleConfig("stacked"), title: "T" };
const chartsOn = (slide: ReturnType<typeof makeSlide>) =>
  slide.created.filter((s) => !s.deleted && s.tagStore.has(CHART_TAG)).length;

describe("the renderer", () => {
  it("answers with how many old shapes the host left when it ignores the delete", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1" });
    const found = (await listChartsInDeck()).charts[0];
    faults.refuseShapeDelete = true;
    const c2 = { ...cfg, title: "T2", width: 600 };
    const next = await updateChartInSlide(buildChart(c2), found.target, { tagData: JSON.stringify(c2) });
    expect(next?.oldNotRemoved, "old shapes still on the slide").toBeGreaterThan(0);
    expect(chartsOn(slide), "nothing extra was deleted: both charts are still there").toBe(2);
  });

  it("answers nothing when the old chart is gone", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1" });
    const found = (await listChartsInDeck()).charts[0];
    const c2 = { ...cfg, title: "T2", width: 600 };
    const next = await updateChartInSlide(buildChart(c2), found.target, { tagData: JSON.stringify(c2) });
    expect(next?.oldNotRemoved).toBeUndefined();
    expect(chartsOn(slide)).toBe(1);
  });
});

describe("the pane", () => {
  it("does not print a plain Done. over a slide that holds the old chart too", async () => {
    const slides = [makeSlide("s1")];
    const ctx = installHost(slides);
    const target = await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1" });
    await bootPane();
    ctx.presentation.setSelectedSlides(["s1"]);
    slides[0].setSelectedShapes([target!.shapeId]);
    void selectionListener?.();
    $("load-selection").click();
    for (let i = 0; i < 200 && $("insert").textContent !== "Update chart"; i++) await sleep(20);
    faults.refuseShapeDelete = true;
    const cell = document.querySelector<HTMLInputElement>('#datasheet input[data-row="1"][data-col="1"]')!;
    cell.value = "777";
    cell.dispatchEvent(new Event("input", { bubbles: true }));
    await sleep(200);
    $("insert").click();
    for (let i = 0; i < 400; i++) {
      await sleep(20);
      if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
    }
    expect($("host-note").textContent).toMatch(/Redrawn, but the old chart could not be removed \(\d+ shapes?\)/);
    expect($("host-note").className, "an error, not the green note").toMatch(/err/);
    expect(chartsOn(slides[0]), "nothing extra was deleted").toBe(2);
  }, 30000);
});
