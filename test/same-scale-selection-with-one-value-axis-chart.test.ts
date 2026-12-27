// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { CHART_TAG } from "../src/render/powerpoint";
import { installHost, makeShape, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * SAME SCALE ON A SELECTION OF TWO CHARTS, ONE OF THEM WITHOUT A VALUE AXIS, SAYS WHAT IS MISSING.
 *
 * A column chart and a pie selected together were told "Select two or more charts (Ctrl-click)", though two were selected.
 */
function selected(kinds: string[]) {
  const slide = makeSlide("s1");
  const shapes = kinds.map((kind, i) => {
    const s = makeShape("geometricShape", "rectangle", { left: 10 + i * 60, top: 10, width: 50, height: 50 });
    s.tagStore.set(
      CHART_TAG,
      JSON.stringify({
        kind,
        width: 480,
        height: 300,
        data: { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
      }),
    );
    slide.created.push(s);
    return s;
  });
  installHost([slide], shapes, slide, (v) => v !== "1.8");
}

async function pressSameScaleOnSelection() {
  await bootPane();
  const button = $("same-scale-sel") as HTMLButtonElement;
  button.disabled = false;
  button.click();
  for (let i = 0; i < 300; i++) {
    await sleep(20);
    if (i > 3 && !$("host-note").className.includes("busy")) break;
  }
  return $("host-note").textContent;
}

describe("Same scale on a selection with fewer than two value-axis charts", () => {
  it("a column chart and a pie: says Same scale needs two charts with a value axis among the selected", async () => {
    selected(["stacked", "pie"]);
    const said = await pressSameScaleOnSelection();
    expect(said).toBe("Same scale needs at least two value-axis charts among the selected.");
    expect($("host-note").className).toContain("status-err");
  }, 60000);

  it("a column chart and a combo: says the combo keeps its own scale", async () => {
    selected(["stacked", "combo"]);
    expect(await pressSameScaleOnSelection()).toBe(
      "Same scale needs at least two value-axis charts among the selected. 1 chart keeps its own scale: a combo, Pareto, violin or candlestick chart takes no part in Same scale.",
    );
  }, 60000);

  it("two pies say the same", async () => {
    selected(["pie", "doughnut"]);
    expect(await pressSameScaleOnSelection()).toBe(
      "Same scale needs at least two value-axis charts among the selected.",
    );
  }, 60000);
});
