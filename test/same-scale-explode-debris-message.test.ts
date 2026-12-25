// @vitest-environment jsdom
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * EXPLODE SAYS WHAT ITS REDRAW LEFT ON THE SLIDE.
 *
 * Explode says that the new chart's list of parts was not saved (`partsUnlisted`: its next Update leaves these shapes behind).
 * It never says `leftBehind`: it replaces a picture, one shape, and the estimate counts the picture's scene.
 */
const host = {
  selected: null as unknown,
  explodeNext: undefined as unknown,
};
const target = { slideId: "s1", shapeId: "a1", left: 10, top: 10 };
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartInSlide: async () => host.explodeNext,
    canInsertSlidesFromBase64: () => false,
    loadChartFromSelection: async () => host.selected,
    // The selected chart is a picture (these tests are about what Explode says after its redraw). The slide here has no
    // such shape, so the real read would be unanswered, and Explode refuses a chart it cannot tell.
    anchorIsPicture: async () => true,
  };
});

afterAll(async () => {
  await sleep(250);
});
beforeEach(() => {
  host.explodeNext = undefined;
});

const cfg = (title: string, values: number[], extra: Partial<ChartConfig> = {}): ChartConfig => ({
  kind: "stacked",
  title,
  width: 400,
  height: 260,
  data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
  ...extra,
});
const noteText = () => $("host-note").textContent ?? "";
async function untilNote(re: RegExp) {
  for (let i = 0; i < 600 && !re.test(noteText()); i++) await sleep(10);
  await sleep(50);
}

describe("Explode", () => {
  const picture = () => ({
    configJson: JSON.stringify(cfg("P", [1, 2, 3], { render: "image" })),
    target,
  });

  it("says the new chart's list of parts could not be saved", async () => {
    host.selected = picture();
    host.explodeNext = { ...target, partsUnlisted: true };
    installHost([makeSlide("s1")]);
    await bootPane();
    $("explode").click();
    await untilNote(/Exploded/);
    expect(noteText()).toMatch(/Exploded to native shapes/);
    expect(noteText()).toMatch(/PowerPoint would not save the list of this chart's shapes/);
  });

  it("does not claim a picture's scene as shapes left behind", async () => {
    host.selected = picture();
    host.explodeNext = { ...target, leftBehind: 4 };
    installHost([makeSlide("s1")]);
    await bootPane();
    $("explode").click();
    await untilNote(/Exploded/);
    expect(noteText()).not.toMatch(/could not be identified/);
  });

  it("stays plain when nothing was left", async () => {
    host.selected = picture();
    host.explodeNext = { ...target };
    installHost([makeSlide("s1")]);
    await bootPane();
    $("explode").click();
    await untilNote(/Exploded/);
    expect(noteText()).not.toMatch(/could not be identified/);
  });
});
