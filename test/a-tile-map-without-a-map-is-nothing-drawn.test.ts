// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { drawsNothing, noMarksReason } from "../src/core/named-rows";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/** Country names in place of codes: the map says so in its own place, and that sentence went onto the slide as if it were the chart. */
afterAll(async () => {
  await sleep(250);
});
const map = (categories: string[]) =>
  ({
    kind: "tilemap",
    width: 480,
    height: 300,
    data: { categories, series: [{ name: "S", values: categories.map((_, i) => 10 + i) }] },
  }) as ChartConfig;
const NAMES = map(["Denmark", "Germany", "France"]);

describe("a tile map none of whose categories is a code", () => {
  it("draws nothing, for a reason of its own", () => {
    expect(drawsNothing(buildChart(NAMES), NAMES)).toBe(true);
    expect(noMarksReason(NAMES)).toBe("needs-tile-codes");
    expect(noMarksReason(map([101, null, 151] as unknown as string[]))).toBe("needs-tile-codes");
    const codes = map(["DK", "DE", "FR"]);
    expect(drawsNothing(buildChart(codes), codes)).toBe(false);
    expect(noMarksReason(codes)).toBeNull();
  });

  it("is not put on the slide, and the pane says why", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    await bootPane();
    await importConfig(NAMES);
    $("insert").click();
    await sleep(300);
    expect($("host-note").textContent).toContain("Nothing was drawn — too few of the categories are codes of one map");
    expect(slide.shapes.items).toHaveLength(0);
  });
});
