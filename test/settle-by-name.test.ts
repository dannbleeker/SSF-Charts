// @vitest-environment jsdom
/**
 * With no shape id the settle finds the chart by its name, which needs the name loaded
 * (`items/name`; `items/id,name` loaded nothing on the items, so it never matched).
 */
import { describe, expect, it } from "vitest";
import { insertSceneIntoSlide } from "../src/render/powerpoint";
import { settleUntaggedCharts } from "../src/render/settle";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";

const cfg = {
  kind: "stacked",
  title: "T",
  width: 400,
  height: 260,
  data: { categories: ["a", "b"], series: [{ name: "S", values: [1, 2] }] },
} as ChartConfig;

describe("settle by name", () => {
  it("tags the single untagged chart group it finds by name when no shape id is known", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    await insertSceneIntoSlide(buildChart(cfg), { slideId: "s1" });
    const group = slide.created.find((s) => !s.deleted && s.name === "PowerChart");
    expect(group, "fixture: an untagged PowerChart group").toBeTruthy();
    expect(group!.tagStore.get("POWERCHART_CONFIG")).toBeUndefined();
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: "CFG" }]);
    expect([...settled]).toEqual(["k"]);
    expect(group!.tagStore.get("POWERCHART_CONFIG")).toBe("CFG");
  });
});
