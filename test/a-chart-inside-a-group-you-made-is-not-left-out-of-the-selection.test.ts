// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_TAG,
  listChartsInSelection,
  heldChartInUserGroup,
  loadChartFromSelection,
  readInsertSelection,
} from "../src/render/powerpoint";
import { faults, installHost, makeShape, makeSlide } from "./helpers/office-host";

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
  return member.id;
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

/** A group of the person's own, `depth` groups deep, around a shape that is a chart only where `tagged`; selected. */
function selectNested(depth: number, tagged: boolean) {
  const slide = makeSlide("s1");
  let inner = makeShape("geometricShape", "rectangle", { left: 10, top: 10, width: 50, height: 50 });
  if (tagged) inner.tagStore.set(CHART_TAG, config);
  for (let i = 0; i < depth; i++) {
    const group = makeShape("group", undefined, { left: 10, top: 10, width: 60, height: 60 });
    (group as unknown as { grouped: unknown[] }).grouped = [inner];
    inner = group;
  }
  slide.created.push(inner);
  installHost([slide], [inner], slide);
}

describe("groups of the person's own", () => {
  it.each([4, 6])("with no chart, %s deep, are not read as PowerPoint not answering", async (depth) => {
    selectNested(depth, false);
    await expect(loadChartFromSelection()).resolves.toBeNull();
    await expect(listChartsInSelection()).resolves.toMatchObject({ charts: [], nested: 0 });
  });
  it("that will not open say so in words, not as a host error", async () => {
    selectNested(1, true);
    faults.refuseGroupRead = true;
    try {
      await expect(loadChartFromSelection()).rejects.toThrow(/did not answer for 1 selected shape/);
    } finally {
      faults.refuseGroupRead = false;
    }
  });
  it("around a chart are not filled by Insert", async () => {
    selectNested(1, true);
    await expect(readInsertSelection()).resolves.toEqual({ bounds: null, empty: false });
  });
  it("around no chart are filled, as any shape is", async () => {
    selectNested(1, false);
    expect((await readInsertSelection()).bounds).toMatchObject({ width: 60 });
  });
});

it("finds the chart the pane holds inside a group you made, and only that one", async () => {
  select(true);
  const { charts } = await listChartsInSelection();
  const loose = charts[0].target!;
  await expect(heldChartInUserGroup(loose)).resolves.toBe("not");
  const slide = select(false);
  await expect(heldChartInUserGroup({ slideId: "s1", shapeId: slide, left: 0, top: 0 })).resolves.toBe("held");
  faults.refuseGroupRead = true;
  await expect(heldChartInUserGroup({ slideId: "s1", shapeId: slide, left: 0, top: 0 })).resolves.toBe("unknown");
  faults.refuseGroupRead = false;
});
