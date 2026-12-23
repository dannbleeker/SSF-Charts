// @vitest-environment jsdom
/**
 * Every part an ungrouped chart draws says which chart drew it.
 *
 * The parts list is the one tag a hostile deck can forge, because it sits on the
 * forger's own shape and names any ids it likes. `POWERCHART_OWNER` sits on the
 * VICTIM's shapes, which a forger cannot write, and carries the id of the anchor
 * that drew them (`owner-tags.ts`). This pins the WRITING half on every path that
 * draws parts: an insert, an update that redraws (which is also what Same Scale,
 * an explode and a kind change are), and the in-place update that keeps them. The
 * reading half is `owner-tag-decides-update.test.ts`.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_OWNER_TAG,
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeSlide, trips } from "./helpers/office-host";
import { ownerValueOf } from "./helpers/owner-value";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
  faults.failSyncOn = 0;
});

type Slide = ReturnType<typeof makeSlide>;

/** A chart drawn loose (the host refuses to group, as the web does) onto a slide. */
async function drawLoose(slide: Slide, config: ChartConfig, at = { left: 20, top: 20 }) {
  const before = slide.created.length;
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(config), { tagData: JSON.stringify(config), ...at });
  faults.refuseGroups = 0;
  const shapes = slide.created.slice(before);
  return { shapes, anchor: shapes.find((s) => s.tagStore.get(CHART_TAG))! };
}

const ownerOf = (s: { tagStore: Map<string, string> }) => s.tagStore.get(CHART_OWNER_TAG);

describe("a chart drawn loose tags each of its parts with its anchor's id", () => {
  it.each(CHART_KINDS.map((k) => k.kind))("%s", async (kind) => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const { shapes, anchor } = await drawLoose(slide, sampleConfig(kind));
    const parts = shapes.filter((s) => s !== anchor);
    expect(parts.length, "the chart should have parts").toBeGreaterThan(1);
    expect(
      parts.filter((s) => ownerOf(s) !== ownerValueOf(anchor)).map((s) => `${s.name}=${ownerOf(s)}`),
      `parts that do not name the anchor ${ownerValueOf(anchor)}`,
    ).toEqual([]);
    // The list and the owner tags say the same shapes.
    const listed = JSON.parse(anchor.tagStore.get(CHART_PARTS_TAG)!) as string[];
    expect(new Set(listed)).toEqual(new Set(parts.map((s) => s.id)));
    expect(ownerOf(anchor), "the anchor is not a part of itself").toBeUndefined();
  });

  it("a grouped chart writes none: its shapes live in the group and no list names them", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    await insertSceneIntoSlide(buildChart(sampleConfig("clustered")), { tagData: "cfg" });
    expect(slide.created.filter((s) => ownerOf(s) !== undefined)).toEqual([]);
  });
});

describe("a redraw writes the owner of the NEW anchor on the new parts", () => {
  it("a changed chart: the old anchor's id is gone and the new parts name the new anchor", async () => {
    const cfg = sampleConfig("stacked");
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const { anchor } = await drawLoose(slide, cfg);
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
    // A category more: the shapes no longer line up one for one, so this is a redraw (a changed kind or title alone is written in place now).
    const next = {
      ...cfg,
      title: "A different title",
      data: {
        ...cfg.data,
        categories: [...cfg.data.categories, "One more"],
        series: cfg.data.series.map((x) => ({ ...x, values: [...x.values, 5] })),
      },
    } as ChartConfig;
    faults.refuseGroups = 1000;
    await updateChartsInSlides([
      { scene: buildChart(next), target: found[0].target, opts: { tagData: JSON.stringify(next) } },
    ]);
    faults.refuseGroups = 0;
    const live = slide.created.filter((s) => !s.deleted);
    const now = live.find((s) => s.tagStore.get(CHART_TAG))!;
    expect(now.id).not.toBe(anchor.id);
    expect(anchor.deleted, "the old anchor is deleted once the new chart is whole").toBe(true);
    expect(live.filter((s) => s.tagStore.get(CHART_TAG))).toHaveLength(1);
    const parts = live.filter((s) => s !== now);
    expect(parts.length).toBeGreaterThan(1);
    expect(parts.filter((s) => ownerOf(s) !== ownerValueOf(now)).map((s) => `${s.name}=${ownerOf(s)}`)).toEqual([]);
  });

  it("an in-place update keeps the anchor, so the parts' owner stays true", async () => {
    const cfg = { ...sampleConfig("clustered"), title: "Title" };
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const { anchor } = await drawLoose(slide, cfg);
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
    const next = { ...cfg, title: "Another title" };
    faults.refuseGroups = 1000;
    await updateChartsInSlides([
      { scene: buildChart(next), target: found[0].target, opts: { tagData: JSON.stringify(next) } },
    ]);
    faults.refuseGroups = 0;
    const live = slide.created.filter((s) => !s.deleted);
    const now = live.find((s) => s.tagStore.get(CHART_TAG))!;
    expect(
      live.filter((s) => s !== now && ownerOf(s) !== ownerValueOf(now)).map((s) => `${s.name}=${ownerOf(s)}`),
    ).toEqual([]);
  });
});

describe("a host that refuses the owner writes", () => {
  it("costs the chart its owner proof and nothing else: it is drawn, tagged and listed", async () => {
    const cfg = sampleConfig("clustered");
    const probe = makeSlide("p");
    installHost([probe], [], probe);
    await drawLoose(probe, cfg);
    const syncs = trips.syncs;
    // Refuse each sync of the insert in turn. The one that carries the owner writes is the one where the
    // chart is still drawn, configured and listed and no part has an owner.
    const without: number[] = [];
    for (let n = 1; n <= syncs; n++) {
      const slide = makeSlide("s" + n);
      installHost([slide], [], slide);
      faults.failSyncOn = n;
      let shapes: Slide["created"];
      try {
        shapes = (await drawLoose(slide, cfg)).shapes;
      } catch {
        continue;
      }
      const anchor = shapes.find((s) => s.tagStore.get(CHART_TAG));
      const owners = shapes.filter((s) => ownerOf(s) !== undefined).length;
      if (anchor?.tagStore.get(CHART_PARTS_TAG) && owners === 0) without.push(n);
    }
    expect(without.length, "a refused owner sync leaves the chart whole and unowned").toBeGreaterThan(0);
  });
});
