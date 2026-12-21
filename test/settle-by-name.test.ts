// @vitest-environment jsdom
/**
 * With no shape id the settle finds the chart's group by its name, which needs the name loaded
 * (`items/name`; `items/id,name` loaded nothing on the items, so it never matched), and the frame it
 * was drawn in to tell it from a bystander (see settle-name-needs-frame.test.ts). A name is not proof of identity, so
 * what it finds is never written onto: the chart is reported unidentified (blind) (see settle-never-writes-by-name.test.ts).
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
  it("finds the single untagged chart group by name when no shape id is known, and writes nothing onto it", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    const scene = buildChart(cfg);
    await insertSceneIntoSlide(scene, { slideId: "s1" });
    const group = slide.created.find((s) => !s.deleted && s.name === "PowerChart");
    expect(group, "fixture: an untagged PowerChart group").toBeTruthy();
    expect(group!.tagStore.get("POWERCHART_CONFIG")).toBeUndefined();
    const blind = new Set<string>();
    const settled = await settleUntaggedCharts(
      [
        {
          key: "k",
          slideId: "s1",
          tagData: "CFG",
          box: { left: 60, top: 90, width: scene.width, height: scene.height },
        },
      ],
      blind,
    );
    expect([...settled], "settled by name").toEqual([]);
    expect([...blind], "reported unidentified, not lost").toEqual(["k"]);
    expect(group!.tagStore.get("POWERCHART_CONFIG")).toBeUndefined();
  });
});
