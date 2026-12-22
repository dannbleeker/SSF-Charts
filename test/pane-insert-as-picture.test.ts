// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";
const PICTURE_PREF_KEY = "ssf-charts-render-image";

const box = () => $("render-image") as HTMLInputElement;
const tick = (on: boolean) => {
  box().checked = on;
  box().dispatchEvent(new Event("change", { bubbles: true }));
};
async function until(what: string, cond: () => boolean, ms = 8000) {
  const end = Date.now() + ms;
  while (!cond()) {
    if (Date.now() > end) throw new Error("timeout " + what);
    await sleep(5);
  }
}
async function loadedChart(autoUpdate: boolean) {
  const slides = [makeSlide("s1")];
  const ctx: any = installHost(slides);
  const renderer = await import("../src/render/powerpoint");
  const cfg: any = {
    kind: "stacked",
    title: "A",
    width: 400,
    height: 260,
    data: { categories: ["A", "B", "C"], series: [{ name: "S", values: [1, 2, 3] }] },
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
  await until("load", () => ($("chart-title") as HTMLInputElement).value === "A");
  await sleep(300);
  ($("auto-update") as HTMLInputElement).checked = autoUpdate;
  return slides[0];
}
afterEach(() => {
  const b = document.getElementById("auto-update") as HTMLInputElement | null;
  if (b) {
    b.checked = false;
    b.dispatchEvent(new Event("change"));
  }
});

describe("Insert as picture", () => {
  it("on a loaded chart does not rewrite the standing preference for new charts", async () => {
    await loadedChart(false);
    tick(true);
    expect(localStorage.getItem(PICTURE_PREF_KEY)).toBeNull();
    (document.querySelector('#gallery .thumb[data-kind="pie"]') as HTMLElement).click();
    await sleep(200);
    expect(box().checked, "a new chart must start from the standing preference, which was never changed").toBe(false);
  });

  it("with no chart loaded sets the preference that starts new charts", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    tick(true);
    expect(localStorage.getItem(PICTURE_PREF_KEY)).toBe("1");
    (document.querySelector('#gallery .thumb[data-kind="pie"]') as HTMLElement).click();
    await sleep(200);
    expect(box().checked).toBe(true);
  });

  // Last: the write it starts is a picture write that jsdom cannot rasterise, so it runs on
  // after the assertion and must not reach into a later test's pane.
  it("is pushed to a loaded chart by Auto-update like any other control", async () => {
    await loadedChart(true);
    const { writeInFlight } = await import("../src/taskpane/write-turn");
    expect(writeInFlight()).toBe(false);
    tick(true);
    await until("Auto-update starts the write", writeInFlight, 4000);
    expect(writeInFlight()).toBe(true);
  });
});
