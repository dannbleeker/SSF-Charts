// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { buildDeckBase64 } from "../src/render/pptx-deck";
import { slideSize } from "../src/render/slide-size";
import { replaceSlideWithDeck, requestStop, resetStop } from "../src/render/powerpoint";
import { installHost, makeShape, makeSlide, type FakeShape } from "./helpers/office-host";

/**
 * A STOP THAT KEEPS THE ORIGINAL SLIDE IS "stopped", NOT "duplicated".
 *
 * "duplicated" is worded for a refused delete, a host that did not answer, or a co-author's change. After a Stop none of
 * those happened: the swap simply does not delete once the user asked it to stop. A real change to the slide while Stop
 * is pressed is still "duplicated", because that cause is true whatever else was pressed.
 */
afterEach(() => {
  resetStop();
  vi.unstubAllGlobals();
});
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

describe("the slide swap after a Stop", () => {
  it("answers stopped, and keeps the original, when Stop is pressed before the delete", async () => {
    const slide = makeSlide("s1");
    // Pressed as the file is taken: a Stop before that keeps the file back.
    const deck = (installHost([slide], [], slide) as any).presentation;
    const take = deck.insertSlidesFromBase64;
    deck.insertSlidesFromBase64 = (...a: unknown[]) => {
      requestStop();
      return take.apply(deck, a);
    };
    expect(await replaceSlideWithDeck("s1", await deckBase64(), { shapeId: "gone" })).toBe("stopped");
  }, 60000);

  it("still answers duplicated when the slide really changed", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    slide.created.push(
      makeShape("geometricShape", "rectangle", { left: 5, top: 5, width: 50, height: 50 }) as FakeShape,
    );
    expect(await replaceSlideWithDeck("s1", await deckBase64(), { shapeId: "gone" })).toBe("duplicated");
  }, 60000);
});
