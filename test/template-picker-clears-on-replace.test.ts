// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * The template picker names the saved template a chart was opened from, and Delete acts on it. Any other
 * replacement of the chart (Ctrl+Z, a JSON import, Edit selected chart) leaves it naming a chart that is gone.
 */
const picker = () => $("template-list") as HTMLSelectElement;
const key = (k: string) =>
  document.body.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));

async function pick(value: string) {
  picker().value = value;
  picker().dispatchEvent(new Event("change", { bubbles: true }));
  await sleep(60);
}

/** Saves the current chart as the user template "Mine" and applies it, so the picker names it. */
async function applyMine() {
  $("template-save").click();
  await sleep(10);
  ($("template-name") as HTMLInputElement).value = "Mine";
  $("template-name-ok").click();
  await sleep(30);
  (document.querySelector('#gallery .thumb[data-kind="pie"]') as HTMLElement).click();
  await sleep(60);
  await pick("user:Mine");
}

describe("the template picker follows the chart", () => {
  it("keeps naming a saved template right after it is applied (Delete acts on it)", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await applyMine();
    expect(picker().value).toBe("user:Mine");
    $("template-delete").click();
    expect(picker().value).toBe("");
    expect(picker().querySelector("option[value='user:Mine']")).toBeNull();
  });

  it("clears when Ctrl+Z puts the previous chart back", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await applyMine();
    key("z");
    await sleep(80);
    expect(picker().value, "still names 'Mine' over the restored chart").toBe("");
  });

  it("clears when a JSON import replaces the chart", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await applyMine();
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(sampleConfig("line"));
    $("json-import").click();
    await sleep(150);
    expect(picker().value, "still names 'Mine' over an imported chart").toBe("");
  });

  it("clears when Edit selected chart loads a slide chart", async () => {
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
    await applyMine();
    ctx.presentation.setSelectedSlides(["s1"]);
    slides[0].setSelectedShapes([target.shapeId]);
    void selectionListener?.();
    $("load-selection").click();
    for (let i = 0; i < 200 && $("insert").textContent !== "Update chart"; i++) await sleep(10);
    expect(picker().value, "still names 'Mine' over the slide's chart").toBe("");
  }, 30000);
});
