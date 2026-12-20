// @vitest-environment jsdom
/**
 * THE REPAIR PASS ASKS WHETHER A SLIDE HOLDS A CHART, NOT WHAT THE CHART SAYS.
 *
 * `markTaggedSlides` loaded the VALUE of every shape's config tag to test it for presence, so a deck from someone else
 * with a 32 MiB tag on every shape transferred all of it to answer yes or no, and parsed none of it. It loads the tag's
 * key now. Counted by the value loads the fake host saw (`tagValueLoads`), never by the clock.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { CHART_TAG, snapshotAddedSlides } from "../src/render/powerpoint";
import { installHost, makeShape, makeSlide, tagValueLoads } from "./helpers/office-host";

beforeEach(() => {
  tagValueLoads.length = 0;
});
afterEach(() => {
  vi.unstubAllGlobals();
});

function deck(configs: (string | undefined)[]) {
  const slides = configs.map((cfg, i) => {
    const slide = makeSlide(`s${i}`);
    const shape = makeShape("geometricShape", "rectangle", { left: 10, top: 10, width: 50, height: 50 });
    if (cfg !== undefined) shape.tagStore.set(CHART_TAG, cfg);
    slide.created.push(shape);
    return slide;
  });
  installHost(slides);
}

describe("the repair pass's tag read", () => {
  it("knows a slide holds a chart without asking for the tag's text", async () => {
    deck(["x".repeat(1000), undefined, "{}"]);
    const snaps = await snapshotAddedSlides(0, 3);
    expect(snaps.map((s) => s.tagged)).toEqual([true, false, true]);
    expect(tagValueLoads.filter((k) => k === CHART_TAG)).toEqual([]);
  });
});
