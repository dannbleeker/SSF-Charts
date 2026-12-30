// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_TAG, listChartsInSelection, loadChartFromSelection } from "../src/render/powerpoint";
import { installHost, makeShape, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const config = JSON.stringify({
  kind: "pie",
  data: { categories: ["A"], series: [{ name: "S", values: [1] }] },
});

/** A slide with a chart of its own and a group the person made around a second one, both selected. */
function select(loose: boolean) {
  const slide = makeSlide("s1");
  const member = makeShape("geometricShape", "rectangle", { left: 10, top: 10, width: 50, height: 50 });
  member.tagStore.set(CHART_TAG, config);
  const group = makeShape("group", undefined, { left: 100, top: 10, width: 60, height: 60 });
  (group as unknown as { grouped: unknown[] }).grouped = [member];
  slide.created.push(group);
  const picked = [group];
  if (loose) {
    const chart = makeShape("geometricShape", "rectangle", { left: 200, top: 10, width: 50, height: 50 });
    chart.tagStore.set(CHART_TAG, config);
    slide.created.push(chart);
    picked.push(chart);
  }
  installHost([slide], picked, slide);
}

describe("a selected group the person made around a chart", () => {
  it("is counted by the read for Same Scale, not passed over", async () => {
    select(true);
    const read = await listChartsInSelection();
    expect(read.charts).toHaveLength(1);
    expect(read.nested).toBe(1);
  });
  it("is said to need ungrouping by the read for Edit and Explode", async () => {
    select(false);
    await expect(loadChartFromSelection()).rejects.toThrow(/ungroup it/);
  });
  it("counts beside a loose chart as a second chart", async () => {
    select(true);
    await expect(loadChartFromSelection()).rejects.toThrow(/2 charts are selected/);
  });
});
