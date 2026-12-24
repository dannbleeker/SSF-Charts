// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * Insert as new lets the pane go of the chart it copied, and that chart is still on its slide. The undo entries kept the id
 * of it when they were cleared with it (as for a chart that is gone): after Insert as new, Ctrl+Z and Ctrl+Y the pane no
 * longer knew chart A and offered "Insert into slide".
 */
afterAll(async () => {
  await sleep(250);
});
const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));

describe("undo and redo after Insert as new", () => {
  it("bring the pane back to the chart that was copied, which is still on the slide", async () => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    const cfg: any = {
      kind: "clustered",
      title: "On the slide",
      width: 400,
      height: 260,
      data: { categories: ["A", "B"], series: [{ name: "Slide series", values: [1, 2] }] },
    };
    const target: any = await renderer.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
    });
    await bootPane();
    ctx.presentation.setSelectedSlides(["s1"]);
    slides[0].setSelectedShapes([target.shapeId]);
    void selectionListener?.();
    $("load-selection").click();
    for (let i = 0; i < 200 && $("insert").textContent !== "Update chart"; i++) await sleep(10);
    expect($("insert").textContent, "premise: the chart is open for editing").toBe("Update chart");

    $("insert-new").click();
    for (let i = 0; i < 200 && $("insert").textContent !== "Insert into slide"; i++) await sleep(10);
    expect($("insert").textContent, "premise: Insert as new let go of the chart").toBe("Insert into slide");
    await sleep(400);

    key("z");
    key("y");
    await sleep(200);
    const { state } = await import("../src/taskpane/pane-state");
    expect(state.editTarget?.shapeId, "the pane no longer knows chart A").toBe(target.shapeId);
    expect($("insert").textContent).toBe("Update chart");
  });
});
