// @vitest-environment jsdom
/**
 * PowerPoint's add-in interface cannot fill a free shape, so a polygon is drawn there as its outline. One with a fill and no outline is
 * nothing on that host: its edges were drawn as lines of the chart, and counted towards the size above which a chart goes in as a picture.
 */
import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { estimateOfficeShapes } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { insertSceneIntoSlide } from "../src/render/powerpoint";
import { installHost, makeSlide } from "./helpers/office-host";

const radar = (over: Partial<ChartConfig>): ChartConfig => ({
  ...sampleConfig("radar"),
  width: 480,
  height: 320,
  ...over,
});
const CASES: [string, ChartConfig][] = [
  ["stacked radar", radar({ radar: { stacked: true } })],
  ["radar band", radar({ decorations: { ...sampleConfig("radar").decorations, radarBand: true } })],
  ["radar", radar({})],
  ["violin", sampleConfig("violin")],
];

for (const [what, cfg] of CASES)
  it(`${what}: every line in PowerPoint is an outline of the chart, and as many are drawn as were counted`, async () => {
    const scene = buildChart(cfg);
    const slide = makeSlide("s1");
    installHost([slide]);
    await insertSceneIntoSlide(scene, { tagData: JSON.stringify(cfg), slideId: "s1" });
    const drawn = slide.created.filter((x) => !x.deleted && x.type !== "group");
    expect(drawn).toHaveLength(estimateOfficeShapes(scene));
    const outlined = scene.nodes.flatMap((n) => (n.kind === "polygon" && n.stroke ? [n.name] : []));
    const edges = drawn.flatMap((x) => /^(.*)-e\d+$/.exec(x.name ?? "")?.[1] ?? []);
    expect(edges.length).toBeGreaterThan(0);
    for (const e of new Set(edges)) expect(outlined).toContain(e);
  });
