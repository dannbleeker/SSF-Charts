// @vitest-environment jsdom
/**
 * An Update that cannot read back its new shapes has no id to settle its config tag by, and falls to the
 * name search. A table is also a group named `PowerChart` with no config, and with the redrawn chart
 * ungrouped it was the only candidate: the chart's config was written onto the table. With no id, a name
 * match is ours only if its box is the frame the chart was just drawn in.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { buildTableScene } from "../src/core/elements";
import { sampleConfig } from "../src/core/samples";
import { boxMatchesFrame, mayTakeConfig, settleUntaggedCharts } from "../src/render/settle";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { groupBoxFollowsMembers } from "./helpers/group-resize";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseIdLeftTopLoads = 0;
  faults.refuseGroups = 0;
  faults.groupHidesChildren = false;
});

describe("boxMatchesFrame", () => {
  const frame = { left: 20, top: 30, width: 480, height: 300 };
  it("accepts the box the scene was drawn in, and a pie's shorter one", () => {
    expect(boxMatchesFrame({ left: 20, top: 30, width: 480, height: 299 }, frame)).toBe(true);
    expect(boxMatchesFrame({ left: 20, top: 30, width: 480, height: 278 }, frame)).toBe(true);
  });
  it("refuses a box elsewhere, a box of another size, and a host that gave no number", () => {
    expect(boxMatchesFrame({ left: 265, top: 259, width: 400, height: 120 }, frame)).toBe(false);
    expect(boxMatchesFrame({ left: 20, top: 30, width: 200, height: 100 }, frame)).toBe(false);
    expect(boxMatchesFrame({ left: 20, top: 30, width: 480 }, frame)).toBe(false);
  });
});

describe("mayTakeConfig with a frame", () => {
  it("refuses a name match whose box is not the frame, and is otherwise unchanged", () => {
    expect(mayTakeConfig({ foundById: false, hasConfig: false, frameMatches: false })).toBe(false);
    expect(mayTakeConfig({ foundById: false, hasConfig: false, frameMatches: true })).toBe(true);
    expect(mayTakeConfig({ foundById: true, frameMatches: false })).toBe(true);
  });
});

describe("the settle with no id", () => {
  async function slideWithTable() {
    const R = await import("../src/render/powerpoint");
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    faults.groupHidesChildren = true;
    hostSlideSize.cx = 12192000;
    hostSlideSize.cy = 6858000;
    R._resetSlideSizeCache();
    await R.insertSceneIntoSlide(
      buildTableScene(
        [
          ["A", "B"],
          ["1", "2"],
          ["3", "4"],
        ],
        400,
      ),
      {
        left: 265,
        top: 259,
        slideId: "s1",
      },
    );
    const table = slides[0].created.find((s) => !s.deleted && s.type === "group")!;
    expect(table, "precondition: the table is one untagged group").toBeTruthy();
    return { R, slides, table };
  }

  it("leaves a table beside the chart alone, and reports the chart lost", async () => {
    const { table } = await slideWithTable();
    const box = { left: 20, top: 20, width: 480, height: 300 };
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: "CFG", box }]);
    expect([...settled]).toEqual([]);
    expect(table.tagStore.has("POWERCHART_CONFIG")).toBe(false);
  });

  it("refuses a name match when the caller cannot say where it drew", async () => {
    const { table } = await slideWithTable();
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: "CFG" }]);
    expect([...settled]).toEqual([]);
    expect(table.tagStore.has("POWERCHART_CONFIG")).toBe(false);
  });

  it("finds the chart's own untagged group in the frame, and still writes nothing onto it", async () => {
    const R = await import("../src/render/powerpoint");
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    const scene = buildChart(JSON.parse(JSON.stringify(sampleConfig("clustered"))));
    await R.insertSceneIntoSlide(scene, { slideId: "s1", left: 20, top: 20 });
    const ours = slides[0].created.find((s) => !s.deleted && s.type === "group")!;
    expect(ours.tagStore.has("POWERCHART_CONFIG"), "precondition: an untagged group").toBe(false);
    const box = { left: 20, top: 20, width: scene.width, height: scene.height };
    const blind = new Set<string>();
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: "CFG", box }], blind);
    expect([...settled]).toEqual([]);
    // Unidentified (blind), where the table beside it is lost: the frame is what tells the two apart.
    expect([...blind]).toEqual(["k"]);
    expect(ours.tagStore.has("POWERCHART_CONFIG")).toBe(false);
  });

  it("does not stamp an Update's config onto a table when its new shapes cannot be read back", async () => {
    const { R, slides, table } = await slideWithTable();
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig("butterfly")));
    cfg.title = "T";
    await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 20 });
    const found = (await R.listChartsInDeck()).charts.find((c) => (JSON.parse(c.configJson) as any).title === "T")!;
    expect(found, "precondition: the chart is listed").toBeTruthy();
    const grp = slides[0].created.find((s) => !s.deleted && s.type === "group" && s.tagStore.has("POWERCHART_CONFIG"))!;
    const gk = (grp.grouped ?? []) as any[];
    const x0 = Math.min(...gk.map((s) => s.left));
    const y0 = Math.min(...gk.map((s) => s.top));
    for (const s of gk) {
      s.left = x0 + (s.left - x0) * 1.15;
      s.top = y0 + (s.top - y0) * 1.46;
      s.width = s.width * 1.15;
      s.box.height = s.box.height * 1.46;
    }
    groupBoxFollowsMembers(grp);
    const next: any = { ...cfg, title: "Tu", width: 554.4 };
    faults.refuseIdLeftTopLoads = 2;
    faults.refuseGroups = 3;
    await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) }).catch(() => null);
    expect(table.tagStore.has("POWERCHART_CONFIG"), "the table carries the chart's config").toBe(false);
  }, 60000);
});
