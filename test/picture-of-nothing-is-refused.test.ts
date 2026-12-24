// @vitest-environment jsdom
import { beforeEach, describe, expect, it, vi } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import { $, bootPane, importConfig, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * "INSERT AS PICTURE" REFUSES A CHART WITH NO MARKS, BEFORE THE PICTURE IS MADE.
 *
 * The refusal was waived whenever a picture was on hand ("no picture to put in their place"), but a picture of a title and
 * axes is as blank as the shapes would be: Insert put it on the slide with "Done." and Update replaced a good chart with it.
 */
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const made = vi.hoisted(() => ({ n: 0 }));
vi.mock("../src/taskpane/chart-picture", async (orig) => {
  const real = await orig<typeof import("../src/taskpane/chart-picture")>();
  return {
    ...real,
    chartPicture: async () => {
      made.n++;
      return { png: "data:image/png;base64," + PNG };
    },
  };
});
beforeEach(() => {
  made.n = 0;
});

const EMPTY_PIE = {
  kind: "pie",
  render: "image",
  data: { categories: ["a", "b"], series: [{ name: "S", values: [0, 0] }] },
};
const settle = async () => {
  for (let i = 0; i < 300; i++) {
    await sleep(20);
    if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
  }
  await sleep(300);
};
const live = (slide: { created: { deleted?: boolean }[] }) => slide.created.filter((s) => !s.deleted).length;

describe("a picture of a chart that draws nothing", () => {
  it("Insert refuses an all-zero pie and makes no picture", async () => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    await bootPane();
    ctx.presentation.setSelectedSlides(["s1"]);
    await importConfig(EMPTY_PIE);
    $("insert").click();
    await settle();
    expect(live(slides[0]), "a blank picture was put on the slide").toBe(0);
    expect($("host-note").textContent).toBe("Nothing was drawn — the chart has no values to draw.");
    expect($("host-note").className).toContain("status-err");
    expect(made.n, "the picture was made first").toBe(0);
  }, 60000);

  it("Insert batch counts it as drawing nothing and adds no slide", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides);
    await bootPane();
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([EMPTY_PIE]);
    $("json-insert-batch").click();
    await settle();
    expect(slides.length, "a slide was added for a chart that draws nothing").toBe(1);
    expect($("host-note").textContent).toContain("Nothing was drawn for 1 chart");
    expect(made.n, "the picture was made first").toBe(0);
  }, 60000);

  it("Update keeps the good chart on the slide instead of replacing it with a blank picture", async () => {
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
    for (const c of document.querySelectorAll<HTMLInputElement>("#datasheet input, table input")) {
      if (!/^[0-9.]+$/.test(c.value)) continue;
      c.value = "0";
      c.dispatchEvent(new Event("input", { bubbles: true }));
      c.dispatchEvent(new Event("change", { bubbles: true }));
    }
    const box = $("render-image") as HTMLInputElement;
    box.checked = true;
    box.dispatchEvent(new Event("change", { bubbles: true }));
    await sleep(300);
    made.n = 0;
    $("insert").click();
    await settle();
    expect($("host-note").textContent).toMatch(/^Nothing to update — the chart has no values to draw/);
    expect(live(slides[0]), "the chart was replaced").toBe(before);
    expect(made.n, "the picture was made first").toBe(0);
  }, 60000);
});
