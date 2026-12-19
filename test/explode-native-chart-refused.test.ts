// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * EXPLODE ON A CHART THAT IS ALREADY NATIVE SHAPES SAYS SO AND DRAWS NOTHING.
 *
 * It used to redraw the chart in place and report "Exploded to native shapes", a success for a
 * conversion that never happened, at the cost of a full redraw (and its risk) for nothing.
 */
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

async function selectChart(render?: "image") {
  const slides = [makeSlide("s1")];
  const ctx: any = installHost(slides);
  const renderer = await import("../src/render/powerpoint");
  const cfg: any = { ...sampleConfig("stacked"), ...(render ? { render } : {}) };
  const target: any = await renderer.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    ...(render ? { pictureBase64: PNG } : {}),
  });
  await bootPane();
  ctx.presentation.setSelectedSlides(["s1"]);
  slides[0].setSelectedShapes([target.shapeId]);
  void selectionListener?.();
  await sleep(100);
  return { slides, target };
}

const settle = async () => {
  for (let i = 0; i < 300; i++) {
    await sleep(20);
    if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
  }
  await sleep(200);
};

describe("Explode", () => {
  it("on a native-shapes chart says it is already shapes, in the error colour, and leaves the slide alone", async () => {
    const { slides } = await selectChart();
    const before = slides[0].created.length;
    $("explode").click();
    await settle();
    expect($("host-note").textContent).toBe("That chart is already native shapes.");
    expect($("host-note").className).toContain("status-err");
    expect(slides[0].created.length, "the chart was redrawn").toBe(before);
  }, 60000);

  it("on a picture chart still explodes it", async () => {
    await selectChart("image");
    $("explode").click();
    await settle();
    expect($("host-note").textContent).toMatch(/^Exploded to native shapes/);
  }, 60000);
});
