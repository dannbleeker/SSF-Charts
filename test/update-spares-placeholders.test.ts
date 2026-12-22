import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeShape, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const config: ChartConfig = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: { categories: ["A", "B"], series: [{ name: "S1", values: [3, 4] }] },
};

/**
 * This add-in never draws or tags a placeholder, so a placeholder listed in a
 * chart's parts tag is the deck lying, whatever the placeholder is named. An
 * attacker can name one (`title`) like an engine shape; PowerPoint's own names
 * are "Title 1", but a name is the one thing a person can set.
 */
describe("Update never deletes a slide placeholder a parts list names", () => {
  it.each(["title", "footnote", "bar-3", "seg-0-0"])("a placeholder named %s", async (name) => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const ph = makeShape("Placeholder", undefined, { left: 36, top: 20, width: 800, height: 60 });
    ph.name = name;
    slide.created.push(ph);
    const scene = buildChart(config);
    await insertSceneIntoSlide(scene, { tagData: "cfgA" });
    const anchor = slide.created.find((s) => s.tagStore.get(CHART_TAG))!;
    anchor.tagStore.set(CHART_PARTS_TAG, JSON.stringify([ph.id]));
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
    await updateChartsInSlides([{ scene, target: found[0].target, opts: { tagData: "cfgA" } }]);
    expect(ph.deleted, `the slide's placeholder named ${name} was deleted`).toBeFalsy();
  });

  it("still deletes a real part of the chart (the guard is the type, not the update)", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const scene = buildChart(config);
    await insertSceneIntoSlide(scene, { tagData: "cfgA" });
    const anchor = slide.created.find((s) => s.tagStore.get(CHART_TAG))!;
    const before = slide.created.filter((s) => s !== anchor);
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
    await updateChartsInSlides([{ scene, target: found[0].target, opts: { tagData: "cfgA" } }]);
    expect(before.some((s) => s.deleted)).toBe(true);
  });
});
