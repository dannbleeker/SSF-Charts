// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { insertSceneIntoSlide } from "../src/render/powerpoint";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { faults, failSyncsOn, installHost, makeShape, makeSlide, trips } from "./helpers/office-host";

/**
 * ONLY A BATCH WHOSE SYNC RESOLVED CAN PROVE A SHAPE THE DRAW'S.
 *
 * A failed draw's sweep proves a new shape the draw's by an engine part name and exactly the box of a part the
 * draw queued. Every queued box counted, the refused batch's included, though a refused batch commits nothing:
 * a co-author's shape carrying a part's name at that part's box was then "proven" and deleted. Only the boxes
 * of batches whose own sync resolved count now.
 */
afterEach(() => {
  delete (trips as { syncs?: number }).syncs;
  vi.unstubAllGlobals();
  faults.noIdInCreatingSync = false;
  failSyncsOn.clear();
});

const cfg: ChartConfig = { ...sampleConfig("clustered"), title: "t0" };
type Fake = ReturnType<typeof makeShape>;
type Look = { name: string; left: number; top: number; width: number; height: number };

/** The failing sync, counted from the insert's first. */
const FAIL_AT = 4;

/** Insert a chart whose FAIL_AT-th sync is refused, with no id ever read back; `lookalike` is injected on the one before. */
async function failedDraw(lookalike?: (committed: Fake[]) => Look) {
  delete (trips as { syncs?: number }).syncs; // a counter property left by an earlier call in this test
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  faults.noIdInCreatingSync = true; // no id is ever read back: the box is the only evidence there is
  const base = trips.syncs;
  let injected: Fake | undefined;
  let n = base;
  Object.defineProperty(trips, "syncs", {
    configurable: true,
    get: () => n,
    set: (v: number) => {
      n = v;
      if (v === base + FAIL_AT - 1 && lookalike && !injected) {
        const look = lookalike(slide.created.slice());
        injected = makeShape("Rectangle", undefined, look);
        injected.name = look.name;
        slide.created.push(injected);
        (slide.shapes as { load(p: string): void }).load(
          "items/id,items/name,items/type,items/left,items/top,items/width,items/height",
        );
      }
    },
  });
  failSyncsOn.add(base + FAIL_AT);
  const err = await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 }).then(
    () => undefined,
    (e: unknown) => e,
  );
  return { slide, err, injected };
}

describe("a failed draw's sweep counts the boxes of resolved batches only", () => {
  it("a co-author's shape with a part's name at the box of the REFUSED batch is not swept", async () => {
    // Pass 1 finds what the refused batch queued: the first shape the draw never got onto the slide.
    const probe = await failedDraw();
    expect(probe.err, "the draw was meant to fail").toBeTruthy();
    const committed = probe.slide.created.length;
    expect(committed, "earlier batches did commit").toBeGreaterThan(0);
    // Pass 2 of an identical draw, succeeding, lists every shape in order: the refused batch's are past `committed`.
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
    const next = slide.created[committed];
    expect(next, "the draw has a shape in the refused batch").toBeTruthy();
    const look: Look = {
      name: next.name as string,
      left: next.left,
      top: next.top,
      width: next.width,
      height: next.height,
    };

    const run = await failedDraw(() => look);
    expect(run.err).toBeTruthy();
    expect(run.injected, "co-author shape injected").toBeTruthy();
    expect(
      run.injected!.deleted,
      "a box the refused batch queued is no evidence, because nothing there was created",
    ).toBe(false);
    expect((run.err as Error).message).toMatch(/Up to \d+ shapes? from the failed draw remains?/);
  });

  it("the draw's own committed shapes are still swept by name and box", async () => {
    const run = await failedDraw();
    expect(run.err).toBeTruthy();
    expect(
      run.slide.created.filter((s) => !s.deleted).map((s) => s.name),
      "the resolved batches' shapes were proven and taken",
    ).toHaveLength(0);
  });
});
