// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";
import { resolveLabelCollisions } from "../src/core/collide";
import { BoxHash } from "../src/core/grid";
import type { SceneNode, TextNode } from "../src/core/scene";

/**
 * ONE VERY WIDE BOX DOES NOT PUT EVERY LABEL IN ONE BUCKET.
 *
 * The index sized its cells to the widest box, which is the title, so a 7000 px title made 40,000 labels share a
 * handful of cells and every overlap test walked all of them: 62 s, against 0.2 s with a cell the size of a label.
 * The cell only prunes (the exact test still decides), so sizing it by a typical box changes no answer. Work is
 * counted as the tests the index runs, not seconds.
 */
const label = (over: Partial<TextNode>): TextNode => ({
  kind: "text",
  x: 0,
  y: 0,
  w: 40,
  h: 12,
  text: "a",
  fontSize: 10,
  color: "#000",
  align: "center",
  valign: "middle",
  ...over,
});

/** `n` labels on a grid 60 apart across, 30 down, two to a spot in every tenth place so some must move, under a title `w` wide. */
const chart = (n: number, w: number): SceneNode[] => {
  const cols = 100;
  const title = label({ x: 0, y: 2, w, h: 14, text: "A title", name: "title", align: "left" });
  const rest = Array.from({ length: n }, (_, i) =>
    label({ x: 20 + (i % cols) * 60, y: 40 + Math.floor(i / cols) * 30, text: String(i), name: `total-${i}` }),
  );
  return [title, ...rest];
};

/** How many times the index runs a test on a box, over `run`. */
function tests(run: () => void): number {
  let count = 0;
  const some = BoxHash.prototype.some;
  const spy = vi.spyOn(BoxHash.prototype, "some").mockImplementation(function (this: BoxHash<unknown>, b, test) {
    return some.call(this, b, (item) => {
      count++;
      return test(item);
    });
  });
  try {
    run();
    return count;
  } finally {
    spy.mockRestore();
  }
}

describe("the index's work does not depend on the widest box", () => {
  it("2,000 labels under a title 7,000 wide cost a few tests each, not one per label", () => {
    const n = 2000;
    const c = tests(() => resolveLabelCollisions(chart(n, 7000), 7200));
    expect(c).toBeLessThan(n * 40);
  });

  it("the same labels cost about the same under a narrow title", () => {
    const n = 2000;
    const wide = tests(() => resolveLabelCollisions(chart(n, 7000), 7200));
    const narrow = tests(() => resolveLabelCollisions(chart(n, 100), 7200));
    expect(wide).toBeLessThan(narrow * 2 + 1000);
  });
});
