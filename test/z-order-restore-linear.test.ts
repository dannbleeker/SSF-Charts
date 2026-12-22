/**
 * Restoring a redrawn chart's place in the stack costs work linear in the slide's shapes, and
 * is not attempted at all on a slide too big to be a real one.
 *
 * `desiredOrder` used to ask `out.includes(id)` of every shape and `r.oldIds.includes(id)` of
 * every shape per chart: a slide of 60,000 shapes (a deck we did not write can hold any number)
 * cost about 12 seconds of an Update, and the `MOST_MOVES` cap only applied after that work.
 * Counted in calls to the scanning array methods, not in milliseconds, so a slow machine cannot
 * fake a pass or a fast one hide a regression.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { desiredOrder, MOST_SHAPES, movesFor, ZOrderPlan } from "../src/render/z-order";

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

describe("desiredOrder does no per-shape scan", () => {
  it("makes a bounded number of includes/findIndex calls however many shapes the slide holds", () => {
    const n = 20_000;
    const original = Array.from({ length: n }, (_, i) => `s${i}`);
    const current = [...original.slice(0, n - 1), "new1", "new2"];
    const includes = vi.spyOn(Array.prototype, "includes");
    const findIndex = vi.spyOn(Array.prototype, "findIndex");
    const order = desiredOrder(original, current, [{ oldIds: [`s${n - 1}`], newIds: ["new1", "new2"] }]);
    const scans = includes.mock.calls.length + findIndex.mock.calls.length;
    includes.mockRestore();
    findIndex.mockRestore();
    expect(scans, "array scans made while ordering 20,000 shapes (one per shape is quadratic)").toBeLessThan(100);
    expect(order).toEqual(current);
  });

  it("still puts the new shapes where the old ones sat", () => {
    const original = ["a", "b", "OLD1", "c", "OLD2", "d"];
    const current = ["a", "b", "c", "d", "N1", "N2"];
    const order = desiredOrder(original, current, [{ oldIds: ["OLD1", "OLD2"], newIds: ["N1", "N2"] }]);
    expect(order).toEqual(["a", "b", "N1", "N2", "c", "d"]);
    expect(movesFor(current, order)).toEqual(["N1", "N2", "c", "d"]);
  });
});

/** A slide of `n` shapes whose order can be read and whose shapes record `setZOrder`. */
function fakeSlide(n: number) {
  const items = Array.from({ length: n }, (_, i) => ({ id: `s${i}`, setZOrder: vi.fn() }));
  return { items, slide: { shapes: { items, load: vi.fn() } } as unknown as PowerPoint.Slide };
}

async function redrawOn(n: number) {
  vi.stubGlobal("Office", { context: { requirements: { isSetSupported: () => true } } });
  const { items, slide } = fakeSlide(n);
  const sync = vi.fn(async () => {});
  const context = { sync } as unknown as PowerPoint.RequestContext;
  const plan = new ZOrderPlan();
  await plan.remember(context, "slide", () => slide);
  // The redraw: the anchor goes, a new shape lands on top.
  plan.replacedChart(0, "slide", ["s0"]);
  plan.nowStandsAs(0, ["s0"]);
  await plan.restore(context);
  return { syncs: sync.mock.calls.length, moved: items.filter((s) => s.setZOrder.mock.calls.length > 0).length };
}

describe("a slide past MOST_SHAPES is not restored", () => {
  it("reads the order once and does no second read on a slide over the cap", async () => {
    const big = await redrawOn(MOST_SHAPES + 1);
    expect(big, "one read before the delete, nothing after").toEqual({ syncs: 1, moved: 0 });
  });

  it("a slide at the cap still has its order read twice (the control)", async () => {
    const edge = await redrawOn(MOST_SHAPES);
    expect(edge.syncs, "the read after the redraw happens on a slide at the cap").toBe(2);
  });
});
