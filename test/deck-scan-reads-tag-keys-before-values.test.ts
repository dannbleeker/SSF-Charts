// @vitest-environment jsdom
/**
 * THE DECK SCAN ASKS FOR A TAG'S KEY FIRST AND ITS TEXT ONLY FOR A SHAPE THAT CARRIES A CONFIG, WHILE ITS BUDGET IS OPEN.
 *
 * The scan loaded the config, parts and origin values of EVERY shape of a page and charged `DECK_SCAN_CONFIG_BUDGET`
 * afterwards, and every later page loaded its tags after the budget had closed: a 32 MiB tag of repeated bytes is
 * about 32 KB in a .pptx, so a small deck made the pane receive gigabytes to say "too large". Counted by the value
 * loads the fake host saw (`tagValueLoads`), never by the clock.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { CHART_ORIGIN_TAG, CHART_PARTS_TAG, CHART_TAG, listChartsInDeck } from "../src/render/powerpoint";
import { TAG_VALUE_BATCH } from "../src/render/chart-tags";
import { scanIsComplete } from "../src/render/deck-scan";
import { installHost, makeShape, makeSlide, tagValueLoads } from "./helpers/office-host";

beforeEach(() => {
  tagValueLoads.length = 0;
});
afterEach(() => {
  vi.unstubAllGlobals();
});

const MIB = 1024 * 1024;
const SMALL = JSON.stringify({ kind: "clustered", title: "x" });
const BIG = JSON.stringify({ kind: "pie", pad: "a".repeat(30 * MIB) });
const loadsOf = (key: string) => tagValueLoads.filter((k) => k === key).length;

let liveSlides: ReturnType<typeof makeSlide>[] = [];

/** A deck of `slides` slides, `plain` plain shapes on each and one shape holding `config` where `chartOn` says. */
function deckOf(slides: number, plain: number, config: string, chartOn: (slide: number) => boolean) {
  const all = [];
  for (let n = 0; n < slides; n++) {
    const slide = makeSlide(`s${n + 1}`);
    for (let i = 0; i < plain; i++) {
      const s = makeShape("geometricShape", "rectangle", { left: 10 + i, top: 10, width: 50, height: 50 });
      // Decoys: a non-chart's parts and origin are not asked for either.
      s.tagStore.set(CHART_PARTS_TAG, JSON.stringify(["decoy"]));
      s.tagStore.set(CHART_ORIGIN_TAG, "decoy");
      slide.created.push(s);
    }
    if (chartOn(n)) {
      const c = makeShape("geometricShape", "rectangle", { left: 100, top: 100, width: 50, height: 50 });
      c.tagStore.set(CHART_TAG, config);
      slide.created.push(c);
    }
    all.push(slide);
  }
  liveSlides = all;
  installHost(all, [], all[0], (v) => v !== "1.8");
}

describe("the deck scan reads keys first", () => {
  it("transfers a value only for the shapes that carry a config", async () => {
    deckOf(3, 30, SMALL, () => true);
    const scan = await listChartsInDeck();
    expect(scan.charts).toHaveLength(3);
    expect(scanIsComplete(scan)).toBe(true);
    expect(loadsOf(CHART_TAG)).toBe(3);
    expect(loadsOf(CHART_PARTS_TAG)).toBe(3);
    expect(loadsOf(CHART_ORIGIN_TAG)).toBe(3);
  });

  it("counts a chart whose settings would not read as one it could not see", async () => {
    deckOf(2, 0, "a".repeat(32 * MIB + 1), (n) => n === 0);
    const scan = await listChartsInDeck();
    expect(scan.charts).toHaveLength(0);
    expect(scan.tagsUnread).toBe(1);
    expect(scanIsComplete(scan)).toBe(false);
  });

  it("asks for no value at all in a deck with no chart", async () => {
    deckOf(3, 30, SMALL, () => false);
    const scan = await listChartsInDeck();
    expect(scan.charts).toHaveLength(0);
    expect(tagValueLoads).toEqual([]);
  });

  it("stops asking once the budget has closed, on this page and on every later one", async () => {
    deckOf(25, 3, BIG, () => true);
    const scan = await listChartsInDeck();
    expect(scan.charts).toHaveLength(2);
    // Counted for what they are: every chart past the two that fit, none of them transferred.
    expect(scan.overBudget).toBe(23);
    expect(scanIsComplete(scan)).toBe(false);
    // The budget (64 MiB) plus the one batch that closed it, not twenty-five charts.
    expect(loadsOf(CHART_TAG)).toBe(TAG_VALUE_BATCH);
  });
});

describe("the charts inside a group the user made", () => {
  it("are read by key first, and their text only while the budget is open", async () => {
    const slide = makeSlide("s1");
    for (let i = 0; i < 12; i++) {
      const member = makeShape("geometricShape", "rectangle", { left: 10, top: 10, width: 50, height: 50 });
      member.tagStore.set(CHART_TAG, BIG);
      const plain = makeShape("geometricShape", "rectangle", { left: 10, top: 10, width: 50, height: 50 });
      const g = makeShape("group", undefined, { left: 10 + i, top: 10, width: 60, height: 60 });
      (g as unknown as { grouped: unknown[] }).grouped = [member, plain];
      slide.created.push(g);
    }
    installHost([slide], [], slide);
    const scan = await listChartsInDeck();
    expect(scan.nested).toHaveLength(12);
    // Three of 30 MiB close a 64 MiB budget, and the batch that held the third is the last one asked.
    expect(loadsOf(CHART_TAG)).toBeLessThan(12);
    expect(loadsOf(CHART_TAG)).toBeLessThanOrEqual(TAG_VALUE_BATCH);
  });
});

it("a slide put in while a long deck is read hides no chart and counts none twice", async () => {
  deckOf(45, 0, SMALL, () => true);
  const real = PowerPoint.run.bind(PowerPoint);
  let runs = 0;
  const slides = liveSlides;
  vi.spyOn(PowerPoint, "run").mockImplementation(((batch: never) => {
    if (++runs === 3) slides.unshift(makeSlide("new"));
    return real(batch);
  }) as never);
  const scan = await listChartsInDeck();
  expect(new Set(scan.charts.map((c) => c.target.slideId)).size).toBe(45);
  expect(scan.charts).toHaveLength(45);
  expect(scanIsComplete(scan)).toBe(true);
});

it("a slide moved to a page already read is found there, and one taken out leaves the count the deck has now", async () => {
  const scanWhile = async (change: (slides: typeof liveSlides) => void) => {
    vi.restoreAllMocks();
    deckOf(45, 0, SMALL, () => true);
    const real = PowerPoint.run.bind(PowerPoint);
    let runs = 0;
    const slides = liveSlides;
    vi.spyOn(PowerPoint, "run").mockImplementation(((batch: never) => {
      if (++runs === 3) change(slides);
      return real(batch);
    }) as never);
    return listChartsInDeck({ withInventory: true });
  };
  const moved = await scanWhile((s) => s.splice(5, 0, ...s.splice(25, 1)));
  expect(moved.charts).toHaveLength(45);
  expect(scanIsComplete(moved)).toBe(true);
  const taken = await scanWhile((s) => s.splice(5, 1));
  expect(taken.slides).toBe(44);
  expect(scanIsComplete(taken)).toBe(false);
  const put = await scanWhile((s) => s.unshift(makeSlide("new")));
  expect(put.inventory).toHaveLength(46);
  expect(new Set(put.inventory!.map((i) => i.slideId)).size).toBe(put.inventory!.length);
});

it("a slide taken out and another put in while a long deck is read hides no chart from a complete scan", async () => {
  vi.restoreAllMocks();
  deckOf(45, 0, SMALL, () => true);
  const real = PowerPoint.run.bind(PowerPoint);
  let runs = 0;
  const slides = liveSlides;
  vi.spyOn(PowerPoint, "run").mockImplementation(((batch: never) => {
    // The count stays 45, so only the slides' ids tell that one slide is another.
    if (++runs === 3) {
      slides.splice(5, 1);
      slides.push(slides.splice(30, 1)[0]);
      slides.push(makeSlide("new"));
    }
    return real(batch);
  }) as never);
  const scan = await listChartsInDeck();
  const seen = new Set(scan.charts.map((c) => c.target.slideId));
  const unseen = slides.filter((s) => s.id !== "new" && !seen.has(s.id));
  expect(unseen.length === 0 || !scanIsComplete(scan)).toBe(true);
});

it("a page that fails while the deck is gone over again hides no slide that was read before", async () => {
  vi.restoreAllMocks();
  deckOf(61, 0, SMALL, () => true);
  const real = PowerPoint.run.bind(PowerPoint);
  let runs = 0;
  const slides = liveSlides;
  vi.spyOn(PowerPoint, "run").mockImplementation(((batch: never) => {
    if (++runs === 3) slides.splice(0, 0, makeSlide("new"));
    // The count, four pages, the count: the third page of the second pass.
    if (runs === 9) return Promise.reject(new Error("no answer"));
    return real(batch);
  }) as never);
  const scan = await listChartsInDeck();
  expect(runs).toBeGreaterThan(9);
  expect(scan.charts).toHaveLength(61);
  expect(scan.unread).toBe(0);
});
