// @vitest-environment jsdom
import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * A chart file made by the skill may have a series without values. "Edit selected chart" refused such a tag in a sentence; Explode
 * replaced the picture, and then said "Failed: Cannot read properties of undefined". Both read a tag through `chartOfTag` now.
 */
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const good = { name: "S", values: [1, 2] };
const tag = (series: unknown[]) =>
  JSON.stringify({ kind: "clustered", title: "Sales", render: "image", data: { categories: ["a", "b"], series } });

it.each([
  ["a series without values", tag([good, { name: "B" }]), "Sales"],
  ["an empty series", tag([null, good]), "Sales"],
  ["no JSON at all", "{", "an unreadable chart"],
])(
  "%s: refused by both, and the picture stays",
  async (_, tagData, name) => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    const scene = buildChart(JSON.parse(tag([good])));
    const target: any = await renderer.insertSceneIntoSlide(scene, { tagData, slideId: "s1", pictureBase64: PNG });
    await bootPane();
    ctx.presentation.setSelectedSlides(["s1"]);
    slides[0].setSelectedShapes([target.shapeId]);
    void selectionListener?.();
    await sleep(100);
    for (const button of ["load-selection", "explode"]) {
      $("host-note").textContent = "";
      $(button).click();
      for (let i = 0; i < 100 && !/pane can open/.test($("host-note").textContent ?? ""); i++) await sleep(20);
      expect($("host-note").textContent, button).toBe(
        `This shape's SSF tag is not a chart this pane can open (${name}).`,
      );
    }
    expect(slides[0].created.filter((s: { deleted?: boolean }) => !s.deleted)).toHaveLength(1);
  },
  60000,
);
