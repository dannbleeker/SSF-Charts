// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * An undo entry that replaced the whole chart (Edit selected chart) kept the edit target of the moment it was recorded. Update
 * redraws the chart under a new shape id, so after Ctrl+Z twice past the load and Ctrl+Y twice the pane held the old id and
 * said "That chart is no longer on the slide" over a chart that was there. The entries follow the chart now.
 */
afterAll(async () => {
  await sleep(250);
});
const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));
const press = (label: string) =>
  [...document.querySelectorAll<HTMLButtonElement>("#datasheet .sheet-controls button")]
    .find((b) => b.textContent === label)!
    .click();
const noteText = () => document.getElementById("host-note")?.textContent ?? "";

async function loadChartFromSlide() {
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
  return { target, slides };
}
const pushUpdate = async () => {
  $("insert").click();
  await sleep(400);
};
const redrawn = async () => (await import("../src/taskpane/pane-state")).state.editTarget;

describe("undo and redo of a chart that Update redrew", () => {
  it("Ctrl+Z twice past the load and Ctrl+Y twice still name the chart that is on the slide", async () => {
    const { target } = await loadChartFromSlide();
    press("+ Column");
    await pushUpdate();
    const now = await redrawn();
    expect(now, "premise: Update redrew the chart under a new id").not.toBeNull();
    expect(now!.shapeId).not.toBe(target.shapeId);
    key("z");
    key("z");
    key("y");
    key("y");
    const back = await redrawn();
    expect(back?.shapeId, "the redo named the old shape id").toBe(now!.shapeId);
    await pushUpdate();
    expect(noteText()).not.toContain("no longer on the slide");
  });
});
