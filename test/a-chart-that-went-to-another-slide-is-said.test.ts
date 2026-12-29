// @vitest-environment jsdom
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { insertSceneIntoSlide, takeChartWentToTheSelectedSlide } from "../src/render/powerpoint";
import { batchClauses, insertChartBatch } from "../src/taskpane/batch-insert";
import { faults, installHost, makeSlide, type FakeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const deck: { slides: FakeSlide[]; loses: boolean } = { slides: [], loses: false };
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    addSlideForChartOutcome: async () => {
      const added = await real.addSlideForChartOutcome();
      if (deck.loses) deck.slides.splice(1);
      return added;
    },
  };
});

// As a real slide does: the group is listed, not what is in it.
beforeEach(() => void (faults.groupHidesChildren = true));
afterEach(() => void (faults.groupHidesChildren = false));

/** The single Insert said it; a batch counted the chart as one on its own slide. */
it("a batch says that a chart went on the selected slide, as its own was not in the deck", async () => {
  deck.slides = [makeSlide("s1")];
  installHost(deck.slides);
  await bootPane();
  deck.loses = true;
  const out = await insertChartBatch([sampleConfig("clustered")]);
  deck.loses = false;
  expect([out.landed, out.unfoundSlide]).toEqual([1, 1]);
  const said = batchClauses(out, 1);
  expect(said.setback).toContain("went on the current slide");
  expect(said.base).not.toContain("on its own slide");
  // And beside what stands there: its place was the empty slide's, exactly over a chart put in the same way before it.
  deck.loses = true;
  await insertChartBatch([sampleConfig("clustered")]);
  deck.loses = false;
  const [first, second] = deck.slides[0].shapes.items.map((s) => [s.box.left, s.box.top]);
  expect(second).toBeDefined();
  expect(second).not.toEqual(first);
}, 40000);

it("a slide that is gone while the chart is drawn is noted too", async () => {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  installHost(slides);
  takeChartWentToTheSelectedSlide();
  const cfg = sampleConfig("clustered");
  let gone = false;
  const at = await insertSceneIntoSlide(
    buildChart(cfg),
    {
      tagData: JSON.stringify(cfg),
      slideId: "s2",
      left: 60,
      top: 90,
      placeOnSelected: async () => ({ left: 300, top: 200 }),
    },
    (phase: string) => {
      if (phase !== "queue" || gone) return;
      gone = true;
      slides.splice(1);
    },
  );
  expect(at?.slideId).toBe("s1");
  expect(takeChartWentToTheSelectedSlide()).toBe("s2");
  expect(slides[0].shapes.items.map((s) => [s.box.left, s.box.top])).toEqual([[300, 200]]);
}, 40000);

it("a chart that finds its own slide gone says that it was placed over what is there", async () => {
  deck.slides = [makeSlide("s1")];
  installHost(deck.slides);
  for (let i = 0; i < 80; i++) {
    const [left, top] = [40 + (i % 10) * 88, 70 + Math.floor(i / 10) * 56];
    (deck.slides[0].shapes as any).addGeometricShape("Rectangle", { left, top, width: 84, height: 52 });
  }
  await bootPane();
  // Wider than the slide, so it was scaled to the slide of its own, and is said to have been on this one too.
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify({
    ...sampleConfig("clustered"),
    width: 1400,
    height: 500,
  });
  $("json-import").click();
  await sleep(50);
  $("insert").click();
  for (let i = 0; i < 100 && $("slow-offer").hidden; i++) await sleep(50);
  deck.loses = true;
  $("slow-offer-own").click();
  for (let i = 0; i < 200 && !/not in the deck/.test($("host-note").textContent ?? ""); i++) await sleep(50);
  deck.loses = false;
  expect($("host-note").textContent).toContain("the chart went on the slide you had selected");
  expect($("host-note").textContent).toContain("Scaled to stay on the slide, and placed over what is there");
  // And so does a batch.
  deck.loses = true;
  const full = await insertChartBatch([sampleConfig("clustered")]);
  deck.loses = false;
  expect(full.covering).toBe(1);
  expect(batchClauses(full, 1).setback).toContain("placed over what is there");
}, 60000);
