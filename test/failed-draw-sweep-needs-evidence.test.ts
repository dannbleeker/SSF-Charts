// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { insertSceneIntoSlide } from "../src/render/powerpoint";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { faults, failSyncsOn, installHost, makeShape, makeSlide, trips } from "./helpers/office-host";

/**
 * A FAILED DRAW DELETES A SHAPE ONLY ON POSITIVE EVIDENCE THAT IT MADE IT.
 *
 * The sweep took every id that was on the slide after the failure and not before, whenever there were no more
 * of them than the draw had queued: a count. A co-author's shape added while the draw ran is new too, and was
 * deleted. Evidence is now an id the draw read back, or an engine part name plus the exact box of a part the
 * draw queued (one box proves one shape; a second shape at the same box proves neither). Everything else
 * new on the slide is left and counted: "up to N shapes from the failed draw remain".
 */
afterEach(() => {
  delete (trips as { syncs?: number }).syncs;
  vi.unstubAllGlobals();
  faults.refuseShapeIdLoads = 0;
  failSyncsOn.clear();
});

const cfg: ChartConfig = { ...sampleConfig("clustered"), title: "t0" };
type Fake = ReturnType<typeof makeShape>;

/** Run `make` when the run's sync counter first reaches `base + at`, and push the shape it returns onto the slide. */
function injectAt(
  slide: ReturnType<typeof makeSlide>,
  at: number,
  make: () => Fake | Fake[],
): { shape: () => Fake | undefined } {
  let n = trips.syncs;
  const base = n;
  let injected: Fake | undefined;
  Object.defineProperty(trips, "syncs", {
    configurable: true,
    get: () => n,
    set: (v: number) => {
      n = v;
      if (v === base + at && !injected) {
        const made = make();
        const shapes = Array.isArray(made) ? made : [made];
        injected = shapes[0];
        slide.created.push(...shapes);
        // Loaded as the sweep will load it, so the strict read gate lets the listing read these shapes.
        (slide.shapes as { load(p: string): void }).load(
          "items/id,items/name,items/type,items/left,items/top,items/width,items/height",
        );
      }
    },
  });
  return { shape: () => injected };
}

async function failingInsert(extra: { shapesPerSync?: number } = {}) {
  return insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20, ...extra }).then(
    () => undefined,
    (e: unknown) => e,
  );
}
const coAuthor = (name: string, left = 5): Fake => {
  const s = makeShape("Rectangle", undefined, { left, top: 5, width: 50, height: 50 });
  s.name = name;
  return s;
};

describe("a failed draw's sweep needs evidence", () => {
  it("a shape another author adds mid-draw is not swept, and the error counts it", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const co = injectAt(slide, 3, () => coAuthor("CO-AUTHOR"));
    failSyncsOn.add(trips.syncs + 4);
    const err = await failingInsert();
    expect(err, "the draw was meant to fail").toBeTruthy();
    expect(co.shape(), "co-author shape injected").toBeTruthy();
    expect(co.shape()!.deleted, "the sweep deleted a shape the draw did not create").toBe(false);
    expect((err as Error).message).toMatch(/Up to 1 shape from the failed draw remains/);
  });

  it("with ids refused, a co-author's part-named shape elsewhere is left and the draw's own shapes are taken", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.refuseShapeIdLoads = 1;
    const co = injectAt(slide, 2, () => coAuthor("bar-1"));
    const err = await failingInsert();
    expect(err).toBeTruthy();
    expect(co.shape(), "co-author shape injected").toBeTruthy();
    const live = slide.created.filter((s) => !s.deleted);
    expect(co.shape()!.deleted, "a part-named shape at another box has no evidence").toBe(false);
    expect(live.length, "everything else was the draw's, proven by name and box, and swept").toBe(1);
    expect(live[0] === co.shape()).toBe(true);
    expect((err as Error).message).toMatch(/Up to 1 shape from the failed draw remains/);
  });

  it("a copy of each of the draw's parts at the same name and box is not swept, and proves nothing for the original", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.refuseShapeIdLoads = 1;
    const clones: Fake[] = [];
    injectAt(slide, 2, () => {
      for (const first of slide.created.slice()) {
        const clone = makeShape("Rectangle", undefined, {
          left: first.left,
          top: first.top,
          width: first.width,
          height: first.height,
        });
        clone.name = first.name;
        clones.push(clone);
      }
      return clones;
    });
    // Ten in the first sync, as it was before a draw started small (`batch-pace.ts`): the refused id read fails that first sync, and the
    // claim needs more than five of the draw's parts in it to copy; three would be too few to mean anything.
    const err = await failingInsert({ shapesPerSync: 10 });
    expect(err).toBeTruthy();
    expect(clones.length, "clones injected").toBeGreaterThan(5);
    expect(
      clones.filter((c) => c.deleted).length,
      "a copy at the same name and box is not proven the draw's, so none of them is swept",
    ).toBe(0);
    expect((err as Error).message).toMatch(/Up to \d+ shapes? from the failed draw remains?/);
  });
});
