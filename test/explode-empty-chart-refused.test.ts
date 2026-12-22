// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * EXPLODE ON A PICTURE CHART WITH NOTHING TO DRAW LEAVES THE PICTURE AND SAYS SO.
 *
 * A pie whose values are all zero builds a scene with no marks. Explode deleted the picture, drew
 * nothing, and then said "Exploded to native shapes, but PowerPoint would not save the chart's
 * settings onto them" — blaming PowerPoint while the slide was left empty.
 */
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

const settle = async () => {
  for (let i = 0; i < 300; i++) {
    await sleep(20);
    if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
  }
  await sleep(300);
};

async function pictureOf(values: (number | null)[]) {
  const slides = [makeSlide("s1")];
  const ctx: any = installHost(slides);
  const renderer = await import("../src/render/powerpoint");
  const cfg: any = {
    kind: "pie",
    render: "image",
    data: { categories: ["a", "b"], series: [{ name: "S", values }] },
  };
  const target: any = await renderer.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    pictureBase64: PNG,
  });
  await bootPane();
  ctx.presentation.setSelectedSlides(["s1"]);
  slides[0].setSelectedShapes([target.shapeId]);
  void selectionListener?.();
  await sleep(100);
  return slides[0];
}

const live = (slide: { created: { deleted?: boolean }[] }) => slide.created.filter((s) => !s.deleted).length;

describe("Explode of a chart that draws nothing", () => {
  for (const values of [
    [0, 0],
    [null, null],
  ] as (number | null)[][]) {
    it(`refuses ${JSON.stringify(values)}, keeps the picture and does not blame PowerPoint`, async () => {
      const slide = await pictureOf(values);
      expect(live(slide), "precondition: the picture is on the slide").toBe(1);
      $("explode").click();
      await settle();
      expect($("host-note").textContent).toBe("Nothing to explode — the chart has no values to draw.");
      expect($("host-note").className).toContain("status-err");
      expect(live(slide), "the picture was deleted").toBe(1);
    }, 60000);
  }
});

describe("Update of a chart whose values were all set to zero", () => {
  it("keeps the chart on the slide and does not blame PowerPoint", async () => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    const cfg: any = { kind: "pie", data: { categories: ["a", "b"], series: [{ name: "S", values: [1, 2] }] } };
    const target: any = await renderer.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
    });
    await bootPane();
    ctx.presentation.setSelectedSlides(["s1"]);
    slides[0].setSelectedShapes([target.shapeId]);
    void selectionListener?.();
    await sleep(100);
    $("load-selection").click();
    await sleep(400);
    const before = live(slides[0]);
    expect(before, "precondition: the chart is on the slide").toBeGreaterThan(1);
    for (const c of document.querySelectorAll<HTMLInputElement>("#datasheet input, table input")) {
      if (!/^[0-9.]+$/.test(c.value)) continue;
      c.value = "0";
      c.dispatchEvent(new Event("input", { bubbles: true }));
      c.dispatchEvent(new Event("change", { bubbles: true }));
    }
    await sleep(300);
    expect($("insert").textContent, "precondition: the pane is bound to the chart").toBe("Update chart");
    $("insert").click();
    await settle();
    expect($("host-note").textContent).toMatch(/^Nothing to update — the chart has no values to draw/);
    expect($("host-note").className).toContain("status-err");
    expect(live(slides[0]), "the chart was deleted").toBe(before);
  }, 60000);
});
