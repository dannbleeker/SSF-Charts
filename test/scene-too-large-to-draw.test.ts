// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { insertSceneIntoSlide, listChartsInDeck, updateChartsInSlides } from "../src/render/powerpoint";
import { MAX_PART_IDS } from "../src/render/chart-tags";
import { SCENE_TOO_LARGE, assertDrawable } from "../src/render/scene-limit";
import { errorText } from "../src/render/office-error-text";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { Scene } from "../src/core/scene";
import { EN, errorLine, localizePane, registerLanguage, type StringKey } from "../src/taskpane/i18n";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const small: ChartConfig = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: { categories: ["A", "B"], series: [{ name: "S1", values: [3, 4] }] },
};

/** A scene past the bound without paying to lay one out: the check counts what it is handed. */
function hugeScene(): Scene {
  const base = buildChart(small);
  const node = base.nodes[0];
  return { ...base, nodes: Array.from({ length: MAX_PART_IDS + 1 }, () => node) };
}

describe("a scene past what a slide can hold is refused before anything is drawn or deleted", () => {
  it("assertDrawable passes the bound and refuses one past it", () => {
    expect(() => assertDrawable(buildChart(small))).not.toThrow();
    expect(() => assertDrawable(hugeScene())).toThrow(SCENE_TOO_LARGE);
  });

  it("an insert draws nothing", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    await expect(insertSceneIntoSlide(hugeScene(), { tagData: "x" })).rejects.toThrow(SCENE_TOO_LARGE);
    expect(slide.created).toHaveLength(0);
  });

  it("an update leaves the chart that is there exactly as it was", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    await insertSceneIntoSlide(buildChart(small), { tagData: JSON.stringify(small) });
    const before = slide.created.length;
    const found = (await listChartsInDeck()).charts[0];
    await expect(
      updateChartsInSlides([{ scene: hugeScene(), target: found.target, opts: { tagData: JSON.stringify(small) } }]),
    ).rejects.toThrow(SCENE_TOO_LARGE);
    expect(slide.created).toHaveLength(before);
    expect(slide.created.some((s) => s.deleted)).toBe(false);
  });

  it("says so in the pane's language", () => {
    expect(errorText(new Error(SCENE_TOO_LARGE))).toBe(SCENE_TOO_LARGE);
    expect(Object.keys(EN)).toContain(SCENE_TOO_LARGE);
    const dict = Object.fromEntries((Object.keys(EN) as StringKey[]).map((k) => [k, `DE<${k}>`])) as Record<
      StringKey,
      string
    >;
    registerLanguage("de", dict);
    localizePane("de-DE");
    expect(errorLine(new Error(SCENE_TOO_LARGE))).toBe(`DE<${SCENE_TOO_LARGE}>`);
    localizePane("en-US");
  });
});
