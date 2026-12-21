// @vitest-environment jsdom
/**
 * The repair pass's `retag` writes a config by slide index onto the shape named `PowerChart`. A name is not proof of identity, so
 * it writes only when the slide holds exactly ONE such shape: with two it could tag the wrong chart, so it writes nothing and the
 * repair counts the chart as refused (unidentified).
 */
import { describe, expect, it } from "vitest";
import { CHART_TAG } from "../src/render/powerpoint";
import { retagSlideChart } from "../src/render/settle";
import { installHost, makeSlide } from "./helpers/office-host";

function slideWithCharts(count: number) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  const shapes = Array.from({ length: count }, (_, i) => {
    const sh = slide.shapes.addGeometricShape("rectangle", { left: 10 * i, top: 0, width: 50, height: 50 });
    sh.name = "PowerChart";
    sh.fill.setImage("AAAA"); // a picture-mode chart: a rectangle with an image fill
    return sh;
  });
  return { slide, shapes };
}

describe("retagSlideChart", () => {
  it("writes the config onto the one shape named PowerChart", async () => {
    const { shapes } = slideWithCharts(1);
    expect(await retagSlideChart(0, "CFG")).toBe(true);
    expect(shapes[0].tagStore.get(CHART_TAG)).toBe("CFG");
  });

  it("writes nothing when two shapes are named PowerChart, and says it did not", async () => {
    const { shapes } = slideWithCharts(2);
    expect(await retagSlideChart(0, "CFG"), "refused, so the repair reports the chart unidentified").toBe(false);
    for (const sh of shapes)
      expect(sh.tagStore.has(CHART_TAG), "a config was written onto the first of two").toBe(false);
  });
});
