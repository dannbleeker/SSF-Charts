// @vitest-environment jsdom
/**
 * A chart whose draw finished and whose grouping stage then failed (or was refused) sits on the slide as loose shapes.
 * `groupAndTagAll` counted `looseShapes` only for a group that held a SUBSET, so Insert, Update, Same Scale and Explode
 * all said nothing of a chart no group held at all. Walks the stall point of the grouping sync for Insert and for the
 * batch update Same Scale runs, and wants every loose shape counted once.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { failSyncsOn, faults, hostSlideSize, installHost, makeSlide, trips } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

afterEach(() => {
  vi.resetModules();
  failSyncsOn.clear();
  faults.groupHidesChildren = false;
});

async function boot() {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg: any = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
  return { slides, R, cfg };
}

function looseOn(slide: ReturnType<typeof makeSlide>): number {
  const held = new Set<unknown>();
  for (const g of slide.created)
    if (!g.deleted && g.type === "group") for (const k of (g.grouped ?? []) as unknown[]) held.add(k);
  return slide.created.filter(
    (s) =>
      !s.deleted && s.type !== "group" && !held.has(s) && !s.tagStore.has("POWERCHART_CONFIG") && s.name !== "User",
  ).length;
}

describe("loose shapes of a chart no group holds", () => {
  it("Insert counts them at every stall point of the draw and the grouping", async () => {
    let said = 0;
    const wrong: string[] = [];
    for (let at = 1; at <= 14; at++) {
      const { slides, R, cfg } = await boot();
      failSyncsOn.add(trips.syncs + at);
      let landed: { looseShapes?: number } | null | undefined;
      try {
        landed = await R.insertSceneIntoSlide(buildChart(cfg), {
          tagData: JSON.stringify(cfg),
          slideId: "s1",
          left: 20,
          top: 20,
        });
      } catch {
        continue; // a draw that failed is the sweep's to say
      } finally {
        failSyncsOn.clear();
      }
      const loose = looseOn(slides[0]);
      if (loose) said++;
      if ((landed?.looseShapes ?? 0) !== loose)
        wrong.push(`failSync+${at}: ${loose} loose, said ${landed?.looseShapes}`);
      vi.resetModules();
    }
    expect(said, "precondition: some stall point leaves a finished draw ungrouped").toBeGreaterThan(0);
    expect(wrong).toEqual([]);
  }, 300000);

  it("the batch update (Same Scale's route) counts them too", async () => {
    let said = 0;
    const wrong: string[] = [];
    for (let at = 3; at <= 16; at++) {
      const { slides, R, cfg } = await boot();
      await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 20 });
      const found = (await R.listChartsInDeck()).charts[0];
      const next: any = JSON.parse(JSON.stringify(cfg));
      next.title = "B";
      next.width = (cfg.width ?? 480) - 20;
      failSyncsOn.add(trips.syncs + at);
      let out: { looseShapes?: number }[];
      try {
        out = await R.updateChartsInSlides([
          { scene: buildChart(next), target: found.target, opts: { tagData: JSON.stringify(next) } },
        ]);
      } catch {
        continue;
      } finally {
        failSyncsOn.clear();
      }
      const loose = looseOn(slides[0]);
      if (loose) said++;
      const n = out.reduce((s, t) => s + (t.looseShapes ?? 0), 0);
      if (n !== loose) wrong.push(`failSync+${at}: ${loose} loose, said ${n}`);
      vi.resetModules();
    }
    expect(said, "precondition: some stall point leaves a finished draw ungrouped").toBeGreaterThan(0);
    expect(wrong).toEqual([]);
  }, 300000);
});
