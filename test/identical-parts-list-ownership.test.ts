import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

/**
 * Two ungrouped charts whose parts tags are IDENTICAL are a chart and its
 * Ctrl+D copy, or a hostile older anchor that copied a newer chart's list. A
 * tag cannot tell them apart, and neither can the lower id (the attacker adds
 * the older shape). The listed shapes can: only the chart they were drawn for
 * sits where its own scene puts them.
 */
const configA = { ...sampleConfig("clustered"), title: "A" };
const configB = { ...sampleConfig("clustered"), title: "B" };
/** A category more: every shape's place shifts, so the update redraws and deletes the parts it believes are its own. */
const bigger = (c: ReturnType<typeof sampleConfig>) => ({
  ...c,
  data: {
    categories: [...c.data.categories, "Q5"],
    series: c.data.series.map((s) => ({ ...s, values: [...s.values, 80] })),
  },
});

async function twoLooseCharts(aAt: { left: number; top: number }, bAt = { left: 20, top: 20 }) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(configA), { tagData: JSON.stringify(configA), ...aAt }); // hostile, lower ids
  const nA = slide.created.length;
  await insertSceneIntoSlide(buildChart(configB), { tagData: JSON.stringify(configB), ...bAt }); // the user's own
  faults.refuseGroups = 0;
  const A = slide.created.slice(0, nA).find((s) => s.tagStore.get(CHART_TAG))!;
  const Bshapes = slide.created.slice(nA);
  const B = Bshapes.find((s) => s.tagStore.get(CHART_TAG))!;
  // the attacker wrote A's list to be exactly B's
  A.tagStore.set(CHART_PARTS_TAG, B.tagStore.get(CHART_PARTS_TAG)!);
  return { slide, A, B, Bparts: Bshapes.filter((s) => s !== B) };
}

async function update(
  h: { A: { id: string; tagStore: Map<string, string> } },
  which: "A" | "B",
  cfg: object,
  B?: { id: string },
) {
  const id = which === "A" ? h.A.id : B!.id;
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === id);
  expect(found, "the chart was not found").toHaveLength(1);
  await updateChartsInSlides([
    { scene: buildChart(cfg as never), target: found[0].target, opts: { tagData: JSON.stringify(cfg) } },
  ]);
}

describe("an identical parts list is owned by the chart whose scene the shapes fit", () => {
  it("a hostile older anchor lying exactly over the victim proves nothing: nothing is deleted", async () => {
    const h = await twoLooseCharts({ left: 20, top: 20 });
    await update(h, "A", bigger(configA), h.B);
    expect(h.Bparts.filter((s) => s.deleted).length, "B's parts deleted by an update of A").toBe(0);
  });

  it("a hostile older anchor elsewhere on the slide never deletes the victim's parts", async () => {
    const h = await twoLooseCharts({ left: 300, top: 200 });
    await update(h, "A", bigger(configA), h.B);
    expect(h.Bparts.filter((s) => s.deleted).length, "B's parts deleted by an update of A").toBe(0);
  });

  it("a hostile older anchor whose config is another kind of chart never deletes the victim's parts", async () => {
    const h = await twoLooseCharts({ left: 20, top: 20 });
    const other = { ...sampleConfig("line"), title: "A" };
    h.A.tagStore.set(CHART_TAG, JSON.stringify(other));
    await update(h, "A", other, h.B);
    expect(h.Bparts.filter((s) => s.deleted).length, "B's parts deleted by an update of A").toBe(0);
  });

  it("the chart the shapes belong to still updates cleanly beside the hostile one", async () => {
    const h = await twoLooseCharts({ left: 300, top: 200 });
    await update(h, "B", bigger(configB), h.B);
    expect(h.B.deleted || h.Bparts.some((s) => s.deleted), "B was not updated at all").toBe(true);
    const live = h.slide.created.filter((s) => !s.deleted);
    expect(live.filter((s) => s.tagStore.get(CHART_TAG)).length).toBe(2);
  });
});
