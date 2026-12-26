// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { canTakeFocus } from "../src/taskpane/focus";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * "Edit it" with the Elements, Agenda or Automation tab open loaded the chart into the Chart tab's panel, which was hidden,
 * and focus went to an element inside it. The chart now opens its own tab, and `canTakeFocus` knows a panel that is not showing.
 */
describe("Edit it in the selection banner", () => {
  for (const tab of ["elements", "agenda", "automation"]) {
    it(`opens the Chart tab and focuses a control in it when the ${tab} tab was open`, async () => {
      const slides = [makeSlide("s1")];
      const ctx: any = installHost(slides);
      const renderer = await import("../src/render/powerpoint");
      const cfg: any = sampleConfig("clustered");
      const target: any = await renderer.insertSceneIntoSlide(buildChart(cfg), {
        tagData: JSON.stringify(cfg),
        slideId: "s1",
      });
      await bootPane();
      $(`tab-${tab}`).click();
      expect($(`panel-${tab}`).classList.contains("active")).toBe(true);
      ctx.presentation.setSelectedSlides(["s1"]);
      slides[0].setSelectedShapes([target.shapeId]);
      void selectionListener?.();
      await sleep(200);
      $("selection-banner-load").focus();
      $("selection-banner-load").click();
      await sleep(300);
      expect($("panel-chart").classList.contains("active"), "the Chart tab is showing").toBe(true);
      expect($(`panel-${tab}`).classList.contains("active")).toBe(false);
      expect($("tab-chart").getAttribute("aria-selected")).toBe("true");
      expect(document.activeElement?.id).toBe("chart-title");
      expect(canTakeFocus(document.activeElement)).toBe(true);
    }, 30_000);
  }

  it("is offered for a chart that was selected before the pane opened", async () => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    const cfg: any = sampleConfig("clustered");
    const target: any = await renderer.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
    });
    ctx.presentation.setSelectedSlides(["s1"]);
    slides[0].setSelectedShapes([target.shapeId]);
    await bootPane();
    await sleep(200);
    expect($("selection-banner").style.display).toBe("");
  }, 30_000);

  it("is told by canTakeFocus that a control in a tab panel that is not showing cannot take focus", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    expect(canTakeFocus($("chart-title"))).toBe(true);
    $("tab-elements").click();
    expect(canTakeFocus($("chart-title"))).toBe(false);
  });
});
