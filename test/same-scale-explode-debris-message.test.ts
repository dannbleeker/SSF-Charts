// @vitest-environment jsdom
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { wreck } from "../src/render/run-state";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * SAME SCALE AND EXPLODE SAY WHAT A FAILED REDRAW LEFT ON THE SLIDE.
 *
 * Insert and Update print "Up to N shapes from the failed draw remain" when the sweep could not name
 * every shape; Same Scale only logged it (its sweep counted `strayIds` and never read `unidentified`), and
 * Same Scale did not say the old charts' shapes an update could not list (`leftBehind`), and Explode did not say
 * that the new chart's list of parts was not saved (`partsUnlisted`: its next Update leaves these shapes behind).
 * Explode never says `leftBehind`: it replaces a picture, one shape, and the estimate counts the picture's scene.
 */
const host = {
  swept: 0,
  scan: null as unknown,
  selected: null as unknown,
  explodeNext: undefined as unknown,
};
const target = { slideId: "s1", shapeId: "a1", left: 10, top: 10 };
const wrecked = (unidentified: number) =>
  wreck(new Error("GeneralException: the host refused"), true, target, { left: 10, top: 10 }, [], {
    ids: [],
    unidentified,
  });

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartInSlide: async () => host.explodeNext,
    updateChartsInSlides: async (items: { target: unknown }[], onFailed: (item: unknown, err: unknown) => void) => {
      let first: unknown;
      for (const item of items) {
        const err = wrecked(2);
        first ??= err;
        onFailed(item, err);
      }
      throw first;
    },
    deleteShapesById: async () => host.swept,
    canInsertSlidesFromBase64: () => false,
    loadChartFromSelection: async () => host.selected,
    // The selected chart is a picture (these tests are about what Explode says after its redraw). The slide here has no
    // such shape, so the real read would be unanswered, and Explode refuses a chart it cannot tell.
    anchorIsPicture: async () => true,
    listChartsInDeck: async () => host.scan,
  };
});

afterAll(async () => {
  await sleep(250);
});
beforeEach(() => {
  host.swept = 0;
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

describe("Same scale", () => {
  it("says how many shapes of the stalled redraws it could not identify, counted over all of them", async () => {
    const mk = (title: string, shapeId: string, values: number[]) => ({
      configJson: JSON.stringify(cfg(title, values)),
      target: { slideId: "s1", shapeId, left: 0, top: 0 },
    });
    host.scan = {
      charts: [mk("A", "a1", [1, 2, 3]), mk("B", "a2", [4, 5, 6]), mk("C", "a3", [7, 8, 9])],
      unread: 0,
      short: 0,
      tagsUnread: 0,
      slides: 1,
      nested: [],
    };
    installHost([makeSlide("s1")]);
    await bootPane();
    $("same-scale").click();
    await untilNote(/Failed/);
    expect(noteText()).toMatch(/Failed/);
    expect(noteText(), "three charts, two unidentified shapes each").toMatch(
      /Up to 6 shapes from the failed draw remain on the slide/,
    );
  });
});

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
