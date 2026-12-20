// @vitest-environment jsdom
/**
 * READING THE SELECTED CHART ASKS THE HOST ABOUT A FEW SHAPES, NOT EVERY ONE.
 *
 * `loadChartFromSelection` returns the first chart it finds and parses only that one, but it queued all three tags of
 * every selected shape, so Ctrl+A on a big slide transferred every config on it to read one. Counted by the shapes
 * whose tags were asked for, never by the clock.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_TAG, loadChartFromSelection } from "../src/render/powerpoint";
import { MAX_SHAPES_ASKED } from "../src/render/selection-read";
import { installHost, makeShape, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
});

function selectionOf(n: number) {
  const slide = makeSlide("s1");
  const shapes = [];
  for (let i = 0; i < n; i++) {
    const s = makeShape("geometricShape", "rectangle", { left: 10 + i, top: 10, width: 50, height: 50 });
    s.tagStore.set(CHART_TAG, "{}");
    slide.created.push(s);
    shapes.push(s);
  }
  installHost([slide], shapes, slide, (v) => v !== "1.8");
  return shapes;
}

describe("loadChartFromSelection and a big selection", () => {
  it("queues the tags of at most MAX_SHAPES_ASKED shapes, however many are selected", async () => {
    const shapes = selectionOf(200);
    const asked = new Set<unknown>();
    for (const s of shapes) {
      const real = s.tags.getItemOrNullObject;
      s.tags.getItemOrNullObject = (k: string) => {
        asked.add(s);
        return real(k);
      };
    }
    for (const s of shapes) s.tagStore.delete(CHART_TAG);
    await loadChartFromSelection();
    expect(asked.size).toBe(MAX_SHAPES_ASKED);
  });

  it("still finds a chart among the first few", async () => {
    const shapes = selectionOf(30);
    for (const s of shapes.slice(0, 3)) s.tagStore.delete(CHART_TAG);
    const found = await loadChartFromSelection();
    expect(found?.target.shapeId).toBe(shapes[3].id);
  });
});
