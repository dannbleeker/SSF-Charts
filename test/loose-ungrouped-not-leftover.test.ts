// @vitest-environment jsdom
/**
 * `looseShapes` on a chart's target is two different numbers. For a chart grouped from a SUBSET it is the shapes the
 * group does not hold, on no parts list and taken by no delete: a later Update leaves them and says so. For a chart
 * that ended up UNGROUPED it is every shape but the anchor, and those are on the parts list the Update deletes from.
 * Read as the first, the next Update said "other 23 shapes could not be identified and were left" after deleting all
 * 23. `looseUngrouped` marks the second; the note for the operation that drew the chart is unchanged.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { unlistedLoose } from "../src/render/parts-list-kept";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

const clustered = () => JSON.parse(JSON.stringify(sampleConfig("clustered"))) as ChartConfig;
const target = { slideId: "s1", shapeId: "x", left: 0, top: 0 };

describe("unlistedLoose", () => {
  it("counts a subset group's loose shapes and not an ungrouped chart's", () => {
    expect(unlistedLoose({ ...target, looseShapes: 4 })).toBe(4);
    expect(unlistedLoose({ ...target, looseShapes: 4, looseUngrouped: true })).toBe(0);
    expect(unlistedLoose(target)).toBe(0);
  });
});

describe("an Update of a chart that was inserted ungrouped", () => {
  async function ungrouped() {
    const R = await import("../src/render/powerpoint");
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    const cfg = clustered();
    faults.refuseGroups = 1;
    const ins = await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 20,
    });
    faults.refuseGroups = 0;
    if (!ins) throw new Error("the insert returned no target");
    return { R, slides, cfg, ins };
  }

  it("still reports the shapes the grouping could not take, for the operation that drew them", async () => {
    const { ins } = await ungrouped();
    expect(ins.looseShapes, "the insert's own note").toBeGreaterThan(0);
    expect(ins.looseUngrouped).toBe(true);
  });

  it("does not call its own listed, deleted shapes left behind", async () => {
    const { R, slides, cfg, ins } = await ungrouped();
    const before = slides[0].created.filter((s) => !s.deleted).length;
    expect(before).toBeGreaterThan(1);
    const next = { ...cfg, width: 470 };
    const out = await R.updateChartsInSlides([
      { scene: buildChart(next), target: ins, opts: { tagData: JSON.stringify(next) } },
    ]);
    const old = slides[0].created.slice(0, before);
    expect(
      old.every((s) => s.deleted),
      "precondition: every old shape was deleted",
    ).toBe(true);
    expect(out[0]?.leftKept).toBeFalsy();
    expect(out[0]?.leftBehind).toBeFalsy();
  });

  it("says its own new loose shapes when the redraw is ungrouped again", async () => {
    const { R, cfg, ins } = await ungrouped();
    const next = { ...cfg, width: 470 };
    faults.refuseGroups = 1;
    const out = await R.updateChartsInSlides([
      { scene: buildChart(next), target: ins, opts: { tagData: JSON.stringify(next) } },
    ]);
    expect(out[0]?.looseShapes).toBeGreaterThan(0);
    expect(out[0]?.looseUngrouped).toBe(true);
    expect(out[0]?.leftKept).toBeFalsy();
  });
});
