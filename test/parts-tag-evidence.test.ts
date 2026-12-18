/**
 * A chart's POWERCHART_PARTS tag is read from a deck the user may not have
 * written. "Update chart" deletes the shapes the tag lists, so it may only do so
 * for shapes that show they are this chart's own (the names its nodes carry).
 */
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

const config: ChartConfig = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: {
    categories: ["A", "B"],
    series: [
      { name: "S1", values: [3, 4] },
      { name: "S2", values: [1, 2] },
    ],
  },
};
afterEach(() => vi.unstubAllGlobals());

async function drawUngrouped() {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  const scene = buildChart(config);
  await insertSceneIntoSlide(scene, { tagData: "cfg" });
  const tagged = slide.created.find((s) => s.tagStore.get(CHART_TAG))!;
  expect(tagged.tagStore.get(CHART_PARTS_TAG), "needs an ungrouped chart").toBeTruthy();
  return { slide, scene, tagged };
}

describe("parts tag naming a shape the chart did not draw", () => {
  it("does not delete an unrelated shape the tag names", async () => {
    const { slide, scene, tagged } = await drawUngrouped();
    const victim = makeShape("textBox", undefined, { left: 10, top: 500, width: 300, height: 20 });
    victim.name = "TextBox 7";
    slide.created.push(victim);
    const listed: string[] = JSON.parse(tagged.tagStore.get(CHART_PARTS_TAG)!);
    tagged.tagStore.set(CHART_PARTS_TAG, JSON.stringify([...listed, victim.id]));
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === tagged.id);
    expect(found[0].target.partIds).toContain(victim.id);
    await updateChartsInSlides([{ scene, target: found[0].target, opts: { tagData: "cfg" } }]);
    expect(victim.deleted, "an unrelated shape named in the tag was deleted").toBeFalsy();
  });

  it("still deletes every shape the chart drew when it is redrawn with a series fewer", async () => {
    const { slide, tagged } = await drawUngrouped();
    const before = slide.created.slice();
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === tagged.id);
    const fewer = buildChart({
      ...config,
      data: { ...config.data, series: [config.data.series[0]] },
    } as ChartConfig);
    await updateChartsInSlides([{ scene: fewer, target: found[0].target, opts: { tagData: "cfg" } }]);
    expect(
      before.every((s) => s.deleted),
      "every old shape of the chart is gone",
    ).toBe(true);
  });
});
