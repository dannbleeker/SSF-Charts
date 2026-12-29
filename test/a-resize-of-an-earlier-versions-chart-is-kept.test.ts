// @vitest-environment jsdom
import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { titleScaleOfScene } from "../src/core/scene-diff";
import type { Scene } from "../src/core/scene";
import type { ChartKind } from "../src/core/types";
import { insertSceneIntoSlide, updateChartInSlide } from "../src/render/powerpoint";
import { installHost, makeSlide, type FakeShape } from "./helpers/office-host";

/** The chart as a version drew it that kept a 40-point strip on the left for something this one does not draw. */
function asAnEarlierVersion(scene: Scene): Scene {
  const by = (scene.width - 40) / scene.width;
  return {
    ...scene,
    nodes: scene.nodes.map((n) =>
      (n.kind === "rect" || n.kind === "text") && n.name !== "title" ? { ...n, x: 40 + n.x * by, w: n.w * by } : n,
    ),
  };
}

async function resizedAndUpdated(kind: ChartKind, fx: number, fy: number, only?: string) {
  const cfg = { ...sampleConfig(kind), title: "Sales by region" };
  const slide = makeSlide("s1");
  installHost([slide], [], slide, () => true);
  const at = await insertSceneIntoSlide(asAnEarlierVersion(buildChart(cfg)), {
    tagData: JSON.stringify(cfg),
    left: 60,
    top: 90,
  });
  const group = slide.created.find((s) => s.type === "group" && !s.deleted)!;
  for (const m of group.grouped as FakeShape[]) {
    if (only && m.name !== only) continue;
    m.left = group.left + (m.left - group.left) * fx;
    m.top = group.top + (m.top - group.top) * fy;
    m.width *= fx;
    m.height *= fy;
  }
  if (!only) {
    group.width *= fx;
    group.height *= fy;
  }
  const next = { ...cfg, title: "Sales by country" };
  const done = await updateChartInSlide(buildChart(next), at!, { tagData: JSON.stringify(next) });
  return {
    cfg,
    size: done && "size" in done ? (done as { size?: { width: number; height: number } }).size : undefined,
  };
}

for (const kind of ["mekko", "clustered", "stacked", "waterfall", "heatmap"] as const) {
  it(`keeps the size a person gave a ${kind} chart that was laid out another way`, async () => {
    const { cfg, size } = await resizedAndUpdated(kind, 1.5, 1.5);
    expect(size?.width).toBeCloseTo(cfg.width * 1.5, -1);
    expect(size?.height).toBeCloseTo(cfg.height * 1.5, -1);
  }, 40000);
}

it("keeps one that was made wider only", async () => {
  const { cfg, size } = await resizedAndUpdated("mekko", 1.4, 1);
  expect(size?.width).toBeCloseTo(cfg.width * 1.4, -1);
  expect(size?.height).toBeCloseTo(cfg.height, -1);
}, 40000);

it("takes neither another layout nor a dragged title for a resize", async () => {
  expect((await resizedAndUpdated("mekko", 1, 1)).size).toBeUndefined();
  expect((await resizedAndUpdated("mekko", 1.5, 1, "title")).size).toBeUndefined();
}, 40000);

it("reads both factors off a title in every kind of chart", () => {
  for (const { kind } of CHART_KINDS) {
    const prev = buildChart({ ...sampleConfig(kind), title: "Sales by region" });
    const live = asAnEarlierVersion(prev).nodes.map((n) =>
      n.kind === "rect" || n.kind === "text"
        ? { name: n.name, width: n.w * 1.5, height: Math.max(n.kind === "text" ? 4 : 0, n.h) * 0.8 }
        : {},
    );
    const got = titleScaleOfScene(prev, live);
    expect(got && [got.x, got.y].map((v) => Number(v.toFixed(3))), kind).toEqual([1.5, 0.8]);
  }
});
