import { beforeEach, describe, expect, it } from "vitest";
import { installHost, makePlaceholder, makeSlide } from "./helpers/office-host";
import { _resetSlideSizeCache } from "../src/render/slide-size";
import { placeOnCurrentSlide } from "../src/taskpane/slide-placement";
import { MIN_HEIGHT } from "../src/core/placement";

const CHART = { width: 480, height: 300 };
const TITLE = { left: 66, top: 29, width: 828, height: 104 };
type Ph = ReturnType<typeof makePlaceholder>;
function onSlide(shapes: Ph[]) {
  const slide = makeSlide("s1");
  slide.created.push(...shapes);
  installHost([slide]);
}

describe("which empty placeholder a chart fills", () => {
  beforeEach(() => _resetSlideSizeCache());

  it("a Comparison layout: the content slot, not the 65pt key-message box above it", async () => {
    onSlide([
      makePlaceholder("Title", TITLE),
      makePlaceholder("Body", { left: 66, top: 140, width: 408, height: 65 }, "", "Text Placeholder 2"),
      makePlaceholder("Content", { left: 66, top: 205, width: 408, height: 290 }, "", "Content Placeholder 3"),
      makePlaceholder("Body", { left: 486, top: 140, width: 408, height: 65 }, "", "Text Placeholder 4"),
      makePlaceholder("Content", { left: 486, top: 205, width: 408, height: 290 }, "", "Content Placeholder 5"),
    ]);
    const { at } = await placeOnCurrentSlide(CHART);
    expect(at).toMatchObject({ left: 66, top: 205, width: 408, height: 290 });
  });

  it("a content slot beats a larger text body", async () => {
    onSlide([
      makePlaceholder("Body", { left: 66, top: 140, width: 828, height: 350 }, "", "Text Placeholder 2"),
      makePlaceholder("Content", { left: 66, top: 140, width: 300, height: 200 }, "", "Content Placeholder 3"),
    ]);
    // Overlapping fillables are both free; the content slot is chosen.
    const { at } = await placeOnCurrentSlide(CHART);
    expect(at).toMatchObject({ width: 300, height: 200 });
  });

  it("only a small body box: normal placement, never into the box", async () => {
    onSlide([
      makePlaceholder("Title", TITLE),
      makePlaceholder("Body", { left: 66, top: 363, width: 828, height: 65 }, "", "Text Placeholder 2"),
    ]);
    const { at } = await placeOnCurrentSlide(CHART);
    expect(at.height).toBeGreaterThanOrEqual(MIN_HEIGHT);
    expect(at).not.toMatchObject({ left: 66, top: 363, width: 828, height: 65 });
  });

  it.each([
    ["far off the slide", { left: 40000, top: 30000, width: 90000, height: 80000 }],
    ["above the slide", { left: 100, top: -5000, width: 800, height: 300 }],
  ])("a placeholder %s is not a place for a chart", async (_n, box) => {
    onSlide([makePlaceholder("Title", TITLE), makePlaceholder("Content", box)]);
    const { at } = await placeOnCurrentSlide(CHART);
    expect(at.left).toBeGreaterThanOrEqual(0);
    expect(at.top).toBeGreaterThanOrEqual(0);
    expect(at.left + at.width).toBeLessThanOrEqual(961);
    expect(at.top + at.height).toBeLessThanOrEqual(541);
  });
});
