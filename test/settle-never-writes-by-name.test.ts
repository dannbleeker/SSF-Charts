// @vitest-environment jsdom
/**
 * Identity is proven by shape id or by draw nonce, never by the name `PowerChart`: PowerPoint does not keep the name unique, and
 * three rounds of writes onto another chart's group came of trusting that the one group found by name was this chart's. A chart
 * whose group can be found only by name (config write refused, id read-back refused, grouping refused) is reported unidentified
 * ("blind": the pane says to click it and press Edit it), and no config lands on any group.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_TAG } from "../src/render/powerpoint";
import { faults, installHost, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  for (const k of ["refuseTagWrites", "refuseIdLeftTopLoads", "refuseGroups"] as const) faults[k] = 0;
});

const cfg = {
  kind: "stacked",
  title: "ONE",
  width: 387,
  height: 270,
  data: {
    categories: ["A", "B", "C", "D"],
    series: [
      { name: "S", values: [3, 5, 2, 6] },
      { name: "T", values: [1, 2, 3, 4] },
    ],
  },
};

describe("a chart whose group is found only by name", () => {
  async function updateWithOnlyTheNameLeft(tagWrites: number) {
    const R = await import("../src/render/powerpoint");
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    await R.insertSceneIntoSlide(buildChart(cfg as never), {
      tagData: JSON.stringify(cfg),
      left: 40,
      top: 60,
      slideId: "s1",
    });
    const found = (await R.listChartsInDeck()).charts[0];
    const next = { ...cfg, title: "ONE-b", width: cfg.width + 11, height: cfg.height + 9 };
    faults.refuseTagWrites = tagWrites;
    faults.refuseIdLeftTopLoads = 2;
    faults.refuseGroups = 0;
    const done = await R.updateChartsInSlides([
      { scene: buildChart(next as never), target: found.target, opts: { tagData: JSON.stringify(next) } },
    ]);
    const out = done.perItem[0];
    const groups = slide.created.filter((s) => !s.deleted && s.type === "group");
    return { out, groups };
  }

  it("takes no config onto its group, and the Update does not call it re-editable", async () => {
    const { out, groups } = await updateWithOnlyTheNameLeft(1);
    expect(groups.length, "precondition: the redraw left one group").toBe(1);
    expect(groups[0].tagStore.has(CHART_TAG), "a config was written by name").toBe(false);
    // The config write was refused, so no config is on any shape: `no-config` stays true (afterSettle keeps it), whatever the look found.
    expect(out?.lost, "reported re-editable over a config that is nowhere").toBe("no-config");
  }, 60000);

  it("is reported unidentified (blind) by the settle, not settled and not lost", async () => {
    const R = await import("../src/render/powerpoint");
    const { drawnChartBox, settleUntaggedCharts } = await import("../src/render/settle");
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const scene = buildChart(cfg as never);
    await R.insertSceneIntoSlide(scene, { slideId: "s1", left: 60, top: 90 });
    const group = slide.created.find((s) => !s.deleted && s.type === "group")!;
    const blind = new Set<string>();
    const settled = await settleUntaggedCharts(
      [{ key: "k", slideId: "s1", tagData: "CFG", box: drawnChartBox({ left: 60, top: 90 }, scene) }],
      blind,
    );
    expect([...settled]).toEqual([]);
    expect([...blind]).toEqual(["k"]);
    expect(group.tagStore.has(CHART_TAG)).toBe(false);
  }, 60000);

  it("is still settled by id when the id can be read back", async () => {
    const R = await import("../src/render/powerpoint");
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    await R.insertSceneIntoSlide(buildChart(cfg as never), { tagData: JSON.stringify(cfg), slideId: "s1" });
    const found = (await R.listChartsInDeck()).charts[0];
    const next = { ...cfg, title: "ONE-b" };
    faults.refuseTagWrites = 1;
    const out = await R.updateChartInSlide(buildChart(next as never), found.target, { tagData: JSON.stringify(next) });
    const group = slide.created.find((s) => !s.deleted && s.type === "group")!;
    expect(out?.lost, "an id-proven settle is unchanged").toBeUndefined();
    expect(group.tagStore.get(CHART_TAG)).toContain("ONE-b");
  }, 60000);
});
