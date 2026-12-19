// @vitest-environment jsdom
/**
 * A host that refuses an owner write for one chart does not stop the owner tags of the charts after it.
 *
 * The writes of a batch of charts share syncs, and a refused sync cannot say which chart it
 * was about. They used to stop at the first refusal, so every later chart in the batch was
 * left on the legacy rules. Now each chart of a refused sync is asked again alone, and only
 * the chart whose own sync is refused keeps no owner proof.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_OWNER_TAG, CHART_PARTS_TAG, CHART_TAG, insertSceneIntoSlide } from "../src/render/powerpoint";
import { tagPartsWithTheirOwner } from "../src/render/owner-tags";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { ownerValueOf } from "./helpers/owner-value";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

type Slide = ReturnType<typeof makeSlide>;

async function drawLoose(slide: Slide, config: ChartConfig, at: { left: number; top: number }) {
  const before = slide.created.length;
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(config), { tagData: JSON.stringify(config), ...at });
  faults.refuseGroups = 0;
  const shapes = slide.created.slice(before);
  return { shapes, anchor: shapes.find((s) => s.tagStore.get(CHART_TAG))! };
}

describe("one chart's refused owner write", () => {
  it("leaves the charts around it in the same batch tagged", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    const charts: Awaited<ReturnType<typeof drawLoose>>[] = [];
    for (let i = 0; i < 3; i++)
      charts.push(await drawLoose(slide, sampleConfig("clustered"), { left: 20 + i * 300, top: 20 }));
    // Start from charts that carry no owner proof, as at the moment the writes are made.
    for (const c of charts)
      for (const s of c.shapes) {
        s.tagStore.delete(CHART_OWNER_TAG);
        s.tagStore.delete("POWERCHART_DRAW");
      }
    // The host will not tag one part of the MIDDLE chart, however many times it is asked.
    const poisoned = charts[1].shapes.find((s) => s !== charts[1].anchor)!;
    const set = poisoned.tagStore.set.bind(poisoned.tagStore);
    poisoned.tagStore.set = (k: string, v: string) => {
      if (k === CHART_OWNER_TAG) throw new Error("InvalidParam passed to GetItem(id) | code=5010");
      return set(k, v);
    };
    await PowerPoint.run(async (context) => {
      const getSlide = () => context.presentation.slides.getItem(slide.id);
      await tagPartsWithTheirOwner(
        context,
        charts.map(() => ({ getSlide })),
        charts.map((c) => c.anchor as unknown as PowerPoint.Shape),
        charts.map((c) => c.anchor.tagStore.get(CHART_PARTS_TAG)),
        new Set([0, 1, 2]),
      );
    });
    const owned = (c: (typeof charts)[number]) =>
      c.shapes.filter((s) => s !== c.anchor && s.tagStore.get(CHART_OWNER_TAG) === ownerValueOf(c.anchor)).length;
    const partsOf = (c: (typeof charts)[number]) => c.shapes.length - 1;
    expect(owned(charts[0]), "the chart before it").toBe(partsOf(charts[0]));
    expect(owned(charts[2]), "the chart after it").toBe(partsOf(charts[2]));
    expect(owned(charts[1]), "the chart the host refused is left on the legacy rules").toBeLessThan(partsOf(charts[1]));
  });
});
