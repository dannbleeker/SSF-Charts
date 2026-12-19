// @vitest-environment jsdom
/**
 * An Update that redraws a chart keeps it where it sat in the slide's stack.
 *
 * A redraw deletes the old shapes and draws new ones, and a new shape lands on top, so a chart
 * a user had put behind their own callout came back in front of it. `z-order.ts` reads the
 * order before the delete and brings the shapes that were above the chart back to the front.
 * Needs PowerPointApi 1.8 (`Shape.setZOrder`); below that the chart lands on top, as it always did.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { insertSceneIntoSlide, listChartsInDeck, updateChartsInSlides } from "../src/render/powerpoint";
import { desiredOrder, movesFor } from "../src/render/z-order";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeShape, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

const cfg = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: {
    categories: ["A", "B", "C"],
    series: [
      { name: "S1", values: [3, 4, 5] },
      { name: "S2", values: [1, 2, 3] },
    ],
  },
} as ChartConfig;
const second = { ...cfg, kind: "clustered", title: "Edited" } as ChartConfig;

type Slide = ReturnType<typeof makeSlide>;
const user = (name: string) => {
  const s = makeShape("geometricShape", "rectangle", { left: 30, top: 30, width: 60, height: 30 });
  s.name = name;
  return s;
};
const stack = (slide: Slide) => slide.created.filter((s) => !s.deleted);
const topLevel = (slide: Slide) => {
  const members = new Set(stack(slide).flatMap((g) => (g.grouped ?? []) as unknown[]));
  return stack(slide).filter((s) => !members.has(s));
};
const names = (slide: Slide) =>
  topLevel(slide).map((s) => s.name ?? (s.tagStore.get("POWERCHART_CONFIG") ? "CHART" : "part"));

/** Chart at the bottom, USER_ABOVE over it; and USER_BELOW under it. Then one data edit and Update. */
async function updateBetween(grouped: boolean, supported = true) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => supported || v !== "1.8");
  faults.refuseGroups = grouped ? 0 : 100000;
  slide.created.push(user("USER_BELOW"));
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
  slide.created.push(user("USER_ABOVE"));
  const found = (await listChartsInDeck()).charts[0];
  await updateChartsInSlides([
    { scene: buildChart(second), target: found.target, opts: { tagData: JSON.stringify(second) } },
  ]);
  return slide;
}

describe("a redrawn chart keeps its place between a user's shapes", () => {
  for (const grouped of [true, false]) {
    it(`${grouped ? "grouped" : "ungrouped"}: stays above the shape below and below the shape above`, async () => {
      const slide = await updateBetween(grouped);
      const order = names(slide);
      const above = order.indexOf("USER_ABOVE");
      expect(order[0], `order after Update: ${order.join(",")}`).toBe("USER_BELOW");
      expect(above, `order after Update: ${order.join(",")}`).toBe(order.length - 1);
    });
  }
  it("below PowerPointApi 1.8 the chart lands on top and the update still succeeds", async () => {
    const slide = await updateBetween(true, false);
    const order = names(slide);
    expect(order.length, `order: ${order.join(",")}`).toBeGreaterThan(2);
    expect(order[order.length - 1], `order: ${order.join(",")}`).not.toBe("USER_ABOVE");
  });
});

describe("the order arithmetic", () => {
  it("puts a replaced chart's new shapes where its old ones were, and leaves strangers alone", () => {
    const original = ["u1", "a", "b", "u2", "u3"];
    const current = ["u1", "u2", "u3", "n1", "n2"];
    const d = desiredOrder(original, current, [{ oldIds: ["a", "b"], newIds: ["n1", "n2"] }]);
    expect(d).toEqual(["u1", "n1", "n2", "u2", "u3"]);
    expect(movesFor(current, d)).toEqual(["n1", "n2", "u2", "u3"]);
  });
  it("moves nothing when nothing was above the chart", () => {
    const d = desiredOrder(["u1", "a"], ["u1", "n"], [{ oldIds: ["a"], newIds: ["n"] }]);
    expect(movesFor(["u1", "n"], d)).toEqual([]);
  });
  it("keeps an old shape the host still lists where it was", () => {
    const d = desiredOrder(["a", "u"], ["a", "u", "n"], [{ oldIds: ["a"], newIds: ["n"] }]);
    expect(d).toEqual(["n", "a", "u"]);
  });
});
