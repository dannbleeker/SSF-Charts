// @vitest-environment jsdom
/**
 * I1: never put our config on a shape that is not ours. The settle by name takes a group only when its id is NOT in the slide's
 * listing from before the redraw. That listing is evidence only when it counts every shape: a host that lists a slide short
 * (the real one did, 2026-08-11) leaves another chart's orphan group out of it, and the group then reads as made by this draw.
 * The redraw keeps the listing only when its size equals the slide's shape count read in the same sync; otherwise the settle is
 * blind and writes nothing.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_TAG } from "../src/render/powerpoint";
import { faults, installHost, makeSlide } from "./helpers/office-host";

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

afterEach(() => {
  vi.unstubAllGlobals();
  for (const k of ["refuseTagWrites", "refuseIdLeftTopLoads", "refuseGroups", "readsMissing"] as const) faults[k] = 0;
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

async function overlappingSlide() {
  const R = await import("../src/render/powerpoint");
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  faults.refuseTagWrites = 5;
  await R.insertSceneIntoSlide(buildChart(cfg1 as never), { tagData: JSON.stringify(cfg1), slideId: "s1" });
  faults.refuseTagWrites = 0;
  const orphan = slide.created.find((s) => !s.deleted && s.type === "group")!;
  expect(orphan.tagStore.has(CHART_TAG), "precondition: chart 1 carries no config").toBe(false);
  await R.insertSceneIntoSlide(buildChart(cfg2 as never), {
    tagData: JSON.stringify(cfg2),
    pictureBase64: PNG,
    slideId: "s1",
  });
  return { R, orphan };
}

describe("the slide's listing from before a redraw, short", () => {
  for (const missing of [1, 2, 3, 6]) {
    it(`Update with the listing short by ${missing}: chart 1's orphan group takes no config`, async () => {
      const { R, orphan } = await overlappingSlide();
      const found = (await R.listChartsInDeck()).charts.find((c) => (JSON.parse(c.configJson) as any).title === "TWO")!;
      expect(found, "precondition: chart 2 is listed").toBeTruthy();
      const next = { ...cfg2, title: "TWO-b" };
      faults.refuseIdLeftTopLoads = 2;
      faults.refuseGroups = 100000;
      faults.readsMissing = missing;
      const out = (await R.updateChartInSlide(buildChart(next as never), found.target, {
        tagData: JSON.stringify(next),
      }).catch(() => null)) as { lost?: string } | null;
      faults.readsMissing = 0;
      expect(orphan.tagStore.get(CHART_TAG) ?? "", "chart 1's group carries chart 2's config").not.toContain("TWO");
      expect(out?.lost, "reported re-editable over a config that is nowhere").toBeTruthy();
    }, 60000);
  }
});
