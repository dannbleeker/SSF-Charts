// @vitest-environment jsdom
/**
 * An Update whose delete was not verified says ONE thing about the old chart, and no pair of sentences about it contradicts.
 *
 * `leftoversOf` set a numeric `leftBehind` and `leftBehindUnknown` together when the listing behind the delete was short, so the
 * pane said "other 39 shapes ... were left" and "other shapes could not be counted, and some may still be on the slide": a
 * number that assumed the delete worked, beside a sentence that said it was not known. When the delete is unverified the OLD
 * CHART may still be on the slide, and no count that assumes it is gone is known to be right.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { CHART_TAG } from "../src/render/chart-tags";
import { shapesLeftIn, shapesLeftSentences } from "../src/taskpane/failed-draw";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.resetModules();
  faults.refuseGroups = 0;
  faults.slideReadsEmpty = null;
});

async function updateListless(shortListing: boolean) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("combo")));
  cfg.title = "A";
  faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  const anchor = slides[0].created.find((s) => !s.deleted && s.tagStore.has(CHART_TAG))!;
  anchor.tagStore.delete("POWERCHART_PARTS");
  const found = (await R.listChartsInDeck()).charts[0];
  const next = JSON.parse(found.configJson);
  next.title = "A2";
  next.width = 400;
  if (shortListing) faults.slideReadsEmpty = "now";
  const back = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) });
  faults.slideReadsEmpty = null;
  faults.refuseGroups = 0;
  return back;
}

describe("a delete the verifying listing could not confirm", () => {
  it("does not give a count that assumes the delete worked, and says the old chart may still be there", async () => {
    const back = await updateListless(true);
    expect(back?.leftBehindUnknown).toBe(true);
    expect(back?.oldUnconfirmed).toBe(true);
    expect(back?.leftBehind, "a number that assumes the delete worked is not known").toBeUndefined();
    const said = shapesLeftSentences({ ...(back ?? {}) });
    expect(
      said.filter((s) => /could not be identified|could not be counted/.test(s)),
      JSON.stringify(said),
    ).toHaveLength(0);
    expect(said.join(" ")).toMatch(/did not confirm the old shapes were removed, so they may still be on the slide/);
  }, 60000);

  it("CONTROL: a truthful listing keeps the count and says nothing about the old chart maybe being there", async () => {
    const back = await updateListless(false);
    expect(back?.leftBehind, "the estimate stands where the delete was verified").toBeGreaterThan(0);
    expect(back?.leftBehindUnknown).toBeUndefined();
    expect(back?.oldUnconfirmed).toBeUndefined();
    expect(shapesLeftSentences({ ...(back ?? {}) }).join(" ")).toMatch(/\d+ other old shapes could not be identified/);
  }, 60000);
});

describe("shapesLeftSentences over every combination of what a target can carry", () => {
  const flags = [
    "leftBehind",
    "leftKept",
    "leftBehindUnknown",
    "oldUnconfirmed",
    "oldNotRemoved",
    "partsUnlisted",
    "partsUnlistedUnknown",
    "looseShapes",
  ] as const;
  it("never says a count and 'could not be counted' together, repeats a sentence, or says the old chart both is and may be there", () => {
    for (let mask = 0; mask < 1 << flags.length; mask++) {
      const t: Record<string, unknown> = {};
      flags.forEach((f, i) => {
        if (!(mask & (1 << i))) return;
        t[f] = f === "leftBehindUnknown" || f === "oldUnconfirmed" || f.startsWith("partsUnlisted") ? true : 3;
      });
      // `partsUnlisted` and its unknown twin, and `oldNotRemoved` and `oldUnconfirmed`, are never set together by the renderer.
      if (t.partsUnlisted && t.partsUnlistedUnknown) continue;
      if (t.oldNotRemoved && t.oldUnconfirmed) continue;
      const said = shapesLeftSentences(t);
      const where = JSON.stringify({ t, said });
      expect(new Set(said).size, `a sentence repeated: ${where}`).toBe(said.length);
      const counted = said.some((s) =>
        /other old shapes could not be identified|other old shape could not be identified/.test(s),
      );
      const uncounted = said.some((s) => /could not be counted/.test(s));
      expect(counted && uncounted, `a count beside 'could not be counted': ${where}`).toBe(false);
      const aboutOldChart = said.filter((s) => /other old shapes|may still be on the slide/i.test(s));
      expect(aboutOldChart.length, `two sentences about the same leftovers: ${where}`).toBeLessThanOrEqual(
        t.oldUnconfirmed && (t.leftBehind || t.leftKept) ? 2 : 1,
      );
    }
  });
});

describe("shapesLeftIn over a deck-wide run", () => {
  it("one chart with a count and 'could not be counted' says it once", () => {
    const said = shapesLeftIn([{ leftKept: 2, leftBehindUnknown: true }]);
    expect(said).toMatch(/At least 2 other old shapes/);
    expect(said).not.toMatch(/could not be counted/);
  });
  it("one old shape with 'there may be more' is singular", () => {
    const said = shapesLeftIn([{ leftKept: 1, leftBehindUnknown: true }]);
    expect(said).toMatch(/At least 1 other old shape could not be identified and was left/);
    expect(said).not.toMatch(/1 other old shapes/);
  });
  it("CONTROL: two different charts keep a sentence each", () => {
    expect(shapesLeftIn([{ leftBehind: 3 }, { leftBehindUnknown: true }])).toMatch(
      /3 other old shapes.*Other old shapes could not be counted/,
    );
  });
});
