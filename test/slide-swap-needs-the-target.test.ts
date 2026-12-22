// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { insertSceneIntoSlide, listChartsInDeck, slideHoldsOnlyChart } from "../src/render/powerpoint";
import { installHost, makeSlide, type FakeShape } from "./helpers/office-host";

/**
 * THE SLIDE SWAP IS OFFERED FOR THE CHART BEING UPDATED, NOT FOR WHATEVER CHART IS LEFT.
 *
 * Picture charts A and B share a slide; a co-author deletes A; Update on A's stale target fails its first sync and the
 * ladder asks `slideHoldsOnlyChart`. A lone `PowerChart` on the slide was taken for the chart being updated, and the slide
 * was replaced by one holding only A: B destroyed, A resurrected. The gate now needs the lone shape to BE the target.
 */
afterEach(() => vi.unstubAllGlobals());
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const mk = (t: string) => ({ ...sampleConfig("clustered"), title: t, width: 260, height: 180 });

async function slideWithAAndB() {
  const slide = makeSlide("swap-target");
  installHost([slide], [], slide);
  for (const [t, left] of [
    ["A", 20],
    ["B", 400],
  ] as const) {
    const c = mk(t);
    await insertSceneIntoSlide(buildChart(c), {
      slideId: "swap-target",
      tagData: JSON.stringify(c),
      pictureBase64: PNG,
      left,
      top: 20,
    });
  }
  const charts = (await listChartsInDeck()).charts;
  const of = (t: string) => charts.find((c) => (JSON.parse(c.configJson) as { title: string }).title === t)!.target;
  const shape = (id: string) => slide.created.find((s) => s.id === id)!;
  return { a: of("A"), b: of("B"), shape };
}
const remove = (s: FakeShape) => ((s as unknown as { deleted: boolean }).deleted = true);

describe("the slide swap gate", () => {
  it("does not take the chart left on the slide for the deleted chart being updated", async () => {
    const { a, b, shape } = await slideWithAAndB();
    remove(shape(a.shapeId));
    expect(await slideHoldsOnlyChart("swap-target", a), "B was taken for A and the slide would be replaced").toBe(
      false,
    );
    expect(await slideHoldsOnlyChart("swap-target", b), "the lone chart IS the target here").toBe(true);
  });

  it("does not take another chart that took the deleted chart's id for it either", async () => {
    const { a, shape } = await slideWithAAndB();
    const { b } = { b: shape(a.shapeId) };
    expect(b).toBeDefined();
    const other = (await listChartsInDeck()).charts.find((c) => c.target.shapeId !== a.shapeId)!.target;
    remove(shape(a.shapeId));
    shape(other.shapeId).id = a.shapeId;
    expect(await slideHoldsOnlyChart("swap-target", a), "the chart that took A's id was taken for A").toBe(false);
  });
});
