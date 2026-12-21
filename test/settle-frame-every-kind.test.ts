// @vitest-environment jsdom
/**
 * A chart's group box is its INK, not its frame, so the name-search guard must accept the chart's OWN group for
 * every kind, titled or not. Round 24 compared the group's corner to the frame's and refused every chart whose ink
 * does not start at the frame (an untitled clustered chart starts ~42pt in, a pie ~112pt), so a normal Update on a
 * host that refuses the id read-back reported the chart lost. A table elsewhere on the slide is still refused.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { boxMatchesFrame, drawnChartBox, mayTakeConfig, settleUntaggedCharts } from "../src/render/settle";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseIdLeftTopLoads = 0;
  faults.refuseGroups = 0;
  faults.refuseTagWrites = 0;
});

const FRAME = { left: 20, top: 20 };
const variants = CHART_KINDS.flatMap(({ kind }) => [
  { kind, titled: true },
  { kind, titled: false },
]);

function config(kind: (typeof CHART_KINDS)[number]["kind"], titled: boolean): ChartConfig {
  const cfg = JSON.parse(JSON.stringify(sampleConfig(kind))) as ChartConfig;
  if (!titled) delete (cfg as { title?: string }).title;
  return cfg;
}

describe("a chart's own group matches the box it was drawn at, for every kind, and is still not written onto", () => {
  for (const { kind, titled } of variants) {
    it(`${titled ? "titled" : "untitled"} ${kind}`, async () => {
      const R = await import("../src/render/powerpoint");
      const slides = [makeSlide("s1")];
      installHost(slides, [], slides[0]);
      const scene = buildChart(config(kind, titled));
      await R.insertSceneIntoSlide(scene, { slideId: "s1", ...FRAME });
      const group = slides[0].created.find((s) => !s.deleted && s.type === "group");
      expect(group, "the chart was grouped").toBeDefined();
      const live = { left: group!.left, top: group!.top, width: group!.width, height: group!.height };
      const plain = { ...FRAME, width: scene.width, height: scene.height };
      expect(boxMatchesFrame(live, plain), "with the frame only").toBe(true);
      expect(boxMatchesFrame(live, drawnChartBox(FRAME, scene)), "with the scene's ink box").toBe(true);
      // The settle finds it by name and fits it to the frame, and writes nothing: it is reported unidentified (blind).
      const blind = new Set<string>();
      const settled = await settleUntaggedCharts(
        [{ key: "k", slideId: "s1", tagData: "CFG", box: drawnChartBox(FRAME, scene) }],
        blind,
      );
      expect([...settled]).toEqual([]);
      expect([...blind]).toEqual(["k"]);
      expect(group!.tagStore.has("POWERCHART_CONFIG")).toBe(false);
    });
  }
});

describe("a table or group elsewhere is still refused", () => {
  it("whether or not the ink is known", async () => {
    const scene = buildChart(config("clustered", false));
    const elsewhere = { left: 265, top: 259, width: 400, height: 120 };
    expect(boxMatchesFrame(elsewhere, { ...FRAME, width: scene.width, height: scene.height })).toBe(false);
    expect(boxMatchesFrame(elsewhere, drawnChartBox(FRAME, scene))).toBe(false);
    const sameCornerAsFrame = { left: FRAME.left, top: FRAME.top, width: 60, height: 40 };
    expect(boxMatchesFrame(sameCornerAsFrame, drawnChartBox(FRAME, scene)), "a small box at the frame's corner").toBe(
      false,
    );
  });
});

describe("mayTakeConfig fails closed on a name match", () => {
  it("takes it only when the frame match is a definite yes", () => {
    expect(mayTakeConfig({ foundById: false, hasConfig: false, frameMatches: undefined })).toBe(false);
    expect(mayTakeConfig({ foundById: false, hasConfig: false })).toBe(false);
    expect(mayTakeConfig({ foundById: false, hasConfig: false, frameMatches: true })).toBe(true);
  });
});
