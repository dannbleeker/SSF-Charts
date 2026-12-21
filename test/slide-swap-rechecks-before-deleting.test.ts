// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { buildDeckBase64 } from "../src/render/pptx-deck";
import { slideSize } from "../src/render/slide-size";
import { replaceSlideWithDeck, slideHoldsOnlyChart } from "../src/render/powerpoint";
import { installHost, makeShape, makeSlide, type FakeShape } from "./helpers/office-host";

/**
 * THE SLIDE SWAP LOOKS AGAIN RIGHT BEFORE IT DELETES THE OLD SLIDE.
 *
 * The gate (`slideHoldsOnlyChart`) is asked before the deck is built, inserted and settled, which takes seconds. A
 * co-author who refills the slide in that window lost the content, because the delete was unconditional. The swap now
 * re-asks the same gate; anything but the target chart (or nothing) keeps both slides and answers "duplicated".
 */
afterEach(() => vi.unstubAllGlobals());
const cfg = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  title: "A",
  data: { categories: ["A"], series: [{ name: "S", values: [1] }] },
} as ChartConfig;
const deckBase64 = async () =>
  (
    await buildDeckBase64(
      [{ scene: buildChart(cfg), title: "Chart", configJson: JSON.stringify(cfg) }],
      await slideSize(),
    )
  ).base64;
const rect = () => makeShape("geometricShape", "rectangle", { left: 5, top: 5, width: 50, height: 50 }) as FakeShape;

describe("the slide swap's recheck", () => {
  it("keeps both slides when a co-author refilled an emptied slide after the gate", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const target = { shapeId: "gone" };
    expect(await slideHoldsOnlyChart("s1", target)).toBe(true);
    slide.created.push(rect());
    expect(await replaceSlideWithDeck("s1", await deckBase64(), target)).toBe("duplicated");
    expect(slide.created.length, "the refilled content was deleted").toBe(1);
  }, 60000);

  it("still swaps an empty slide that stayed empty", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const target = { shapeId: "gone" };
    expect(await slideHoldsOnlyChart("s1", target)).toBe(true);
    expect(await replaceSlideWithDeck("s1", await deckBase64(), target)).toBe("swapped");
  }, 60000);
});
