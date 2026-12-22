// @vitest-environment jsdom
/**
 * I1: never put our config on a shape that is not ours. Same Scale redraws two overlapping tagged charts in one batch, with ids
 * unreadable and chart 1's addGroup refused: chart 1 is left ungrouped and chart 2 is the ONE group named PowerChart. Chart 1's
 * settle finds that group by name, inside its frame, and it is not in the slide listing taken at chart 1's own delete because chart 2's
 * redraw made it later in the same batch. A group found by name is therefore this chart's only if no other chart redrawn in the
 * batch on that slide could have made it. That rule is gone: a group found by name is never written onto at all (identity is proven
 * by id or draw nonce), so the rival is not asked about and the chart is reported unidentified. This file keeps the end-to-end
 * case that motivated it, and the settle's answer for a group that is the one named PowerChart on the slide.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { CHART_TAG } from "../src/render/powerpoint";
import { settleUntaggedCharts } from "../src/render/settle";
import { faults, installHost, makeSlide, failSyncsOn, type FakeShape } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseTagWrites = 0;
  faults.refuseIdLeftTopLoads = 0;
  faults.refuseGroups = 0;
  failSyncsOn.clear();
});

const mk = (kind: string, title: string, width: number, height: number) => {
  const c = JSON.parse(JSON.stringify(sampleConfig(kind as never)));
  return { ...c, title, width, height };
};
const titleOf = (g: FakeShape) =>
  ((g.grouped ?? []) as FakeShape[]).find((k) => !k.deleted && k.name === "title")?.text ?? "";

async function twoOverlappingCharts() {
  const R = await import("../src/render/powerpoint");
  const boot = [makeSlide("boot")];
  installHost(boot, [], boot[0]);
  await bootPane();
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  faults.groupHidesChildren = false;
  const one = mk("stacked", "S_ONE", 338, 265);
  const two = mk("clustered", "S_TWO", 321, 252);
  await R.insertSceneIntoSlide(buildChart(one), { tagData: JSON.stringify(one), left: 40, top: 60, slideId: "s1" });
  await R.insertSceneIntoSlide(buildChart(two), { tagData: JSON.stringify(two), left: 69, top: 83, slideId: "s1" });
  const live = () => slide.created.filter((s) => !s.deleted);
  expect(live().filter((s) => s.type === "group").length, "precondition: two grouped charts").toBe(2);
  return { live };
}

describe("a group found by name that another chart redrawn in the same batch made", () => {
  it("Same Scale: never writes chart 1's config onto chart 2's group", async () => {
    const { live } = await twoOverlappingCharts();
    const SS = await import("../src/taskpane/same-scale");
    faults.refuseTagWrites = 3;
    faults.refuseIdLeftTopLoads = 2;
    faults.refuseGroups = 1;
    await SS.doSameScale("deck");
    for (const g of live().filter((s) => s.type === "group")) {
      const cfg = String(g.tagStore.get(CHART_TAG) ?? "");
      const own = titleOf(g);
      if (cfg) expect(cfg, `the group drawn for ${own} carries ${cfg.slice(0, 40)}`).toContain(`"${own}"`);
    }
  }, 60000);

  it("the settle writes onto no group it found only by name, and calls the chart unidentified (blind)", async () => {
    const { live } = await twoOverlappingCharts();
    const [group, other] = live().filter((s) => s.type === "group");
    other.deleted = true; // the slide holds one group named PowerChart, as it did once chart 1's addGroup was refused
    group.tagStore.delete(CHART_TAG);
    const box = { left: group.left, top: group.top, width: group.width, height: group.height };
    const tag = JSON.stringify(mk("stacked", "ANOTHER", 338, 265));
    const blind = new Set<string>();
    const settled = await settleUntaggedCharts([{ key: "0", slideId: "s1", tagData: tag, box }], blind);
    expect(settled.size, "a group that may be a rival's").toBe(0);
    expect([...blind], "not shown to be this chart's, so unidentified").toEqual(["0"]);
    expect(group.tagStore.has(CHART_TAG)).toBe(false);
  }, 60000);
});
