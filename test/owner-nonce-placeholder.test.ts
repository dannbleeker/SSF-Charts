// @vitest-environment jsdom
/**
 * A placeholder that holds an updating chart's draw nonce counts as another holder.
 *
 * `readSlideClaims` skipped every placeholder (office-js#6237: the web's date placeholder
 * rejects any call addressed to it, and the whole sync with it), so its draw tag was never read.
 * A deck we did not write can put a chart's nonce on a placeholder, and the guard in
 * `sharedNonces` never saw it: the chart's nonce-owned parts were deleted as if it were the only
 * holder. The draw tags of placeholders are now read in syncs apart from the sweep, and a
 * placeholder the host will not let us read holds no nonce we can see (a known residual).
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_DRAW_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeDatePlaceholder, makePlaceholder, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

const cfg = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: {
    categories: ["A", "B", "C"],
    series: [
      { name: "S1", values: [3, 4, 5] },
      { name: "S2", values: [1, 2, 3] },
    ],
  },
} as ChartConfig;
const second = { ...cfg, kind: "clustered", title: "Edited" } as ChartConfig;

type Slide = ReturnType<typeof makeSlide>;
type Extra = (slide: Slide, nonce: string) => void;

/** An ungrouped chart on a slide with `extra` added; one Update; the drawing shapes of the OLD chart still alive. */
async function updateWith(extra: Extra) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, (v) => v !== "1.8");
  faults.refuseGroups = 1000;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
  const shapes = slide.created.slice();
  const anchor = shapes.find((s) => s.tagStore.get(CHART_TAG))!;
  extra(slide, anchor.tagStore.get(CHART_DRAW_TAG)!);
  const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
  expect(found, "set-up: the chart was not found").toHaveLength(1);
  await updateChartsInSlides([
    { scene: buildChart(second), target: found[0].target, opts: { tagData: JSON.stringify(second) } },
  ]);
  return { anchor, old: shapes.filter((s) => s !== anchor && !s.deleted).length, parts: shapes.length - 1 };
}

describe("a placeholder holding the updating chart's nonce", () => {
  it("control: no other holder, the old parts go", async () => {
    const r = await updateWith(() => {});
    expect(r.anchor.deleted, "the update redrew").toBe(true);
    expect(r.old, "old parts left alive with a sole holder").toBe(0);
  });

  it("a readable placeholder holding the nonce leaves the parts alone", async () => {
    const r = await updateWith((slide, nonce) => {
      const ph = makePlaceholder("Body", { left: 40, top: 300, width: 300, height: 100 });
      ph.tagStore.set(CHART_DRAW_TAG, nonce);
      slide.created.push(ph);
    });
    expect(r.anchor.deleted, "the update redrew").toBe(true);
    expect(r.old, "old parts alive after the update (0 = the shared-nonce guard was bypassed)").toBe(r.parts);
  });

  it("a placeholder holding some other nonce changes nothing", async () => {
    const r = await updateWith((slide) => {
      const ph = makePlaceholder("Body", { left: 40, top: 300, width: 300, height: 100 });
      ph.tagStore.set(CHART_DRAW_TAG, "someone-else");
      slide.created.push(ph);
    });
    expect(r.old, "a placeholder with another nonce blocked the parts' deletion").toBe(0);
  });

  it("a date placeholder that rejects the read holds no nonce: a clean update, placeholder untouched", async () => {
    const ph = makeDatePlaceholder();
    const r = await updateWith((slide) => slide.created.push(ph));
    expect(r.anchor.deleted, "the date placeholder took the update down with it").toBe(true);
    expect(r.old, "an unreadable placeholder must not leave strays on every update").toBe(0);
    expect(ph.deleted, "the placeholder is not the chart's").toBe(false);
  });
});
