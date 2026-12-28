// @vitest-environment jsdom
import { expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { insertSceneIntoSlide, takeChartWentToTheSelectedSlide } from "../src/render/powerpoint";
import { batchClauses, insertChartBatch } from "../src/taskpane/batch-insert";
import { installHost, makeSlide, type FakeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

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
}, 40000);

it("a slide that is gone while the chart is drawn is noted too", async () => {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  installHost(slides);
  takeChartWentToTheSelectedSlide();
  const cfg = sampleConfig("clustered");
  let gone = false;
  const at = await insertSceneIntoSlide(
    buildChart(cfg),
    { tagData: JSON.stringify(cfg), slideId: "s2" },
    (phase: string) => {
      if (phase !== "queue" || gone) return;
      gone = true;
      slides.splice(1);
    },
  );
  expect(at?.slideId).toBe("s1");
  expect(takeChartWentToTheSelectedSlide()).toBe("s2");
}, 40000);
