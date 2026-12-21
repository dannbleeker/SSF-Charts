// @vitest-environment jsdom
/**
 * I1: never put our config on a shape that is not ours. Two charts overlap on a slide and chart 1's config write was refused at
 * insert, so its group is an orphan: a group named PowerChart carrying no config. A redraw of chart 2 whose new shapes the host
 * will not name or group leaves the settle only its name search, which found that ONE group, and its box lay inside the frame chart 2
 * was drawn in, so chart 2's config landed on chart 1 (and a later Update of "chart 2" deleted chart 1's children). Geometry cannot
 * tell the two; the slide's listing from before the redraw can: a group that was already there is not this redraw's.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_TAG } from "../src/render/powerpoint";
import { drawnChartBox, settleUntaggedCharts } from "../src/render/settle";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

afterEach(() => {
  vi.unstubAllGlobals();
  for (const k of ["refuseTagWrites", "refuseIdLeftTopLoads", "refuseGroups"] as const) faults[k] = 0;
});

const cfg1 = {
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
const cfg2 = {
  kind: "doughnut",
  title: "TWO",
  width: 435,
  height: 300,
  data: { categories: ["EMEA", "Americas", "APAC", "Other"], series: [{ name: "Revenue", values: [84, 110, 70, 22] }] },
};

/** Chart 1 is an orphan group (its config write refused), chart 2 a tagged picture chart over the same area. */
async function overlappingSlide() {
  const R = await import("../src/render/powerpoint");
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  faults.refuseTagWrites = 5;
  await R.insertSceneIntoSlide(buildChart(cfg1 as never), { tagData: JSON.stringify(cfg1), slideId: "s1" });
  faults.refuseTagWrites = 0;
  const orphan = slide.created.find((s) => !s.deleted && s.type === "group")!;
  expect(orphan, "precondition: chart 1 is one group").toBeTruthy();
  expect(orphan.tagStore.has(CHART_TAG), "precondition: chart 1 carries no config").toBe(false);
  await R.insertSceneIntoSlide(buildChart(cfg2 as never), {
    tagData: JSON.stringify(cfg2),
    pictureBase64: PNG,
    slideId: "s1",
  });
  const pic = slide.created.find((s) => !s.deleted && s.tagStore.get(CHART_TAG)?.includes('"TWO"'))!;
  expect(pic, "precondition: chart 2 is tagged").toBeTruthy();
  return { R, slide, orphan, pic };
}

describe("a group named PowerChart that was on the slide before the redraw", () => {
  it("Explode: never takes the exploded chart's config", async () => {
    const { slide, orphan, pic } = await overlappingSlide();
    await bootPane();
    slide.setSelectedShapes([orphan.id, pic.id]);
    faults.refuseIdLeftTopLoads = 2;
    faults.refuseGroups = 100000;
    $("explode").click();
    await sleep(50);
    for (let i = 0; i < 1500 && $<HTMLButtonElement>("explode").disabled; i++) await sleep(10);
    await sleep(100);
    expect(orphan.tagStore.get(CHART_TAG) ?? "", "chart 1's group carries chart 2's config").not.toContain('"TWO"');
  }, 60000);

  it("Update: never takes the updated chart's config, and does not call it re-editable", async () => {
    const { R, orphan } = await overlappingSlide();
    const found = (await R.listChartsInDeck()).charts.find((c) => (JSON.parse(c.configJson) as any).title === "TWO")!;
    expect(found, "precondition: chart 2 is listed").toBeTruthy();
    const next = { ...cfg2, title: "TWO-b" };
    faults.refuseIdLeftTopLoads = 2;
    faults.refuseGroups = 100000;
    const out = (await R.updateChartInSlide(buildChart(next as never), found.target, {
      tagData: JSON.stringify(next),
    }).catch(() => null)) as { lost?: string } | null;
    faults.refuseIdLeftTopLoads = 0;
    faults.refuseGroups = 0;
    expect(orphan.tagStore.get(CHART_TAG) ?? "", "chart 1's group carries chart 2's config").not.toContain("TWO");
    expect(out?.lost, "the chart was reported re-editable over a config that is nowhere").toBeTruthy();
  }, 60000);
});

describe("the settle by name with the slide's listing from before the draw", () => {
  const FRAME = { left: 60, top: 90 };
  async function oneGroup() {
    const R = await import("../src/render/powerpoint");
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const scene = buildChart(cfg1 as never);
    await R.insertSceneIntoSlide(scene, { slideId: "s1", ...FRAME });
    const group = slide.created.find((s) => !s.deleted && s.type === "group")!;
    return { group, box: drawnChartBox(FRAME, scene) };
  }
  const pend = (box: ReturnType<typeof drawnChartBox>, priorIds?: Set<string>) => [
    { key: "k", slideId: "s1", tagData: "CFG", box, priorIds },
  ];

  it("refuses a group the listing held before the draw, and says the chart is lost", async () => {
    const { group, box } = await oneGroup();
    const blind = new Set<string>();
    const settled = await settleUntaggedCharts(pend(box, new Set([group.id])), blind);
    expect([...settled]).toEqual([]);
    expect([...blind], "a group shown to be another chart's is not blind").toEqual([]);
    expect(group.tagStore.has(CHART_TAG)).toBe(false);
  });

  it("refuses, as unproven, when the listing from before the draw was not read", async () => {
    const { group, box } = await oneGroup();
    const blind = new Set<string>();
    const settled = await settleUntaggedCharts(pend(box, undefined), blind);
    expect([...settled]).toEqual([]);
    expect([...blind]).toEqual(["k"]);
    expect(group.tagStore.has(CHART_TAG)).toBe(false);
  });

  it("takes a group the listing did not hold", async () => {
    const { group, box } = await oneGroup();
    const settled = await settleUntaggedCharts(pend(box, new Set(["not-this-one"])));
    expect([...settled]).toEqual(["k"]);
    expect(group.tagStore.get(CHART_TAG)).toBe("CFG");
  });
});
