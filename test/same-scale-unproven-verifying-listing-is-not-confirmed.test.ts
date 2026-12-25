// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * Same Scale redraws every chart of the deck. The listing behind each redraw's delete is what says the old chart went; one that
 * is not proven whole (the slide's count never answered, or it contradicts the list) says nothing, so the note says PowerPoint did not
 * confirm the removal instead of finishing in silence over old charts that may sit under the new ones.
 *
 * The fault is armed AFTER the pane's own scan and the update's resolve have run (a wrapper around `updateChartsInSlides` arms it
 * as the redraws begin): armed from the start, the scan sees no charts and the run never reaches a redraw.
 */
const F = faults as Record<string, unknown>;
let arm: () => void = () => {};
vi.mock("../src/render/powerpoint", async (orig) => {
  const real = (await orig()) as typeof import("../src/render/powerpoint");
  return {
    ...real,
    updateChartsInSlides: async (...a: Parameters<typeof real.updateChartsInSlides>) => {
      arm();
      return real.updateChartsInSlides(...a);
    },
  };
});
afterEach(() => {
  vi.unstubAllGlobals();
  vi.resetModules();
  arm = () => {};
});

async function twoCharts() {
  const slides = [makeSlide("s1")];
  installHost(slides);
  F.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  for (const [i, scale] of [1, 10].entries()) {
    const values = [1, 2, 3, 1, 2, 3, 1, 2].map((v) => v * scale);
    const cfg = {
      kind: "stacked",
      title: `C${i}`,
      width: 280,
      height: 260,
      data: { categories: values.map((_, k) => `K${k}`), series: [{ name: "S", values }] },
    };
    await R.insertSceneIntoSlide(buildChart(cfg as never), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20 + i * 300,
      top: 20,
    });
  }
  await bootPane();
}

async function runSameScale() {
  $("same-scale").click();
  for (let i = 0; i < 400; i++) {
    await sleep(20);
    if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
  }
  await sleep(50);
  return $("host-note").textContent ?? "";
}

describe("Same Scale under a listing that is not proven whole", () => {
  it("a count that never answers, over an ignored delete the listing still names: those shapes stayed, said as ever", async () => {
    await twoCharts();
    arm = () => {
      F.refuseShapeDelete = true;
      F.faultShapeGetCount = true;
    };
    const text = await runSameScale();
    // The listing NAMES every old shape the delete was queued for: each is there whether or not the listing is the whole slide, so
    // nothing is left unconfirmed and the count of what stayed stands.
    expect(text).toMatch(/could not be removed/);
    expect(text).not.toMatch(/did not confirm/);
  }, 90000);

  it("a list that went blind after the first reads: says the removal was not confirmed", async () => {
    await twoCharts();
    arm = () => {
      F.hollowReadsAfter = 1;
    };
    const text = await runSameScale();
    expect(text).toMatch(/PowerPoint did not confirm the old shapes were removed/);
  }, 90000);

  it("CONTROL: an ignored delete behind an honest listing still says it could not be removed", async () => {
    await twoCharts();
    arm = () => {
      F.refuseShapeDelete = true;
    };
    const text = await runSameScale();
    expect(text).toMatch(/could not be removed/);
    expect(text).not.toMatch(/did not confirm the old shapes were removed/);
  }, 90000);

  it("CONTROL: no fault says nothing about leftovers", async () => {
    await twoCharts();
    const text = await runSameScale();
    expect(text).not.toMatch(/did not confirm|could not be removed|may still be/);
  }, 90000);
});
